using System.Text;
using System.Text.Json;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Extensions.AI;
using OfficeAgent.Abstractions;
using OfficeAgent.AgentFramework;
using Xunit;

namespace OfficeAgent.Tests;

/// <summary>render_document and render_preview, against a renderer that makes one page per paragraph.</summary>
public sealed class RenderToolTests
{
    [Fact]
    public async Task Without_a_renderer_there_are_no_render_tools()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var names = new OfficeAgentTools(workspace.Client).AsAIFunctions(new OfficeAgentToolsOptions()).Select(f => f.Name);

        Assert.DoesNotContain("render_document", names);
        Assert.DoesNotContain("render_preview", names);
    }

    [Fact]
    public async Task The_full_and_edit_profiles_publish_both_tools_and_copilot_none()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);
        var renderer = new ParagraphPages();

        var full = tools.AsAIFunctions(new OfficeAgentToolsOptions { Renderer = renderer }).Select(f => f.Name).ToList();
        var edit = tools.AsAIFunctions(new OfficeAgentToolsOptions { Profile = OfficeAgentToolProfile.Edit, AllowRegistration = true, Renderer = renderer }).Select(f => f.Name).ToList();
        var copilot = tools.AsAIFunctions(new OfficeAgentToolsOptions { Profile = OfficeAgentToolProfile.Copilot, AllowRegistration = true, Renderer = renderer }).Select(f => f.Name).ToList();

        Assert.Contains("render_document", full);
        Assert.Contains("render_preview", full);
        Assert.Equal(OfficeAgentTools.EditTools.Concat(new[] { "render_document", "render_preview" }), edit);
        Assert.DoesNotContain("render_document", copilot);
    }

    [Fact]
    public async Task Render_document_returns_the_pages_asked_for_up_to_the_limit()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");
        var render = Function(workspace, "render_document", maximumPages: 2);

        var contents = await Invoke(render, new() { ["connectionId"] = "workspace", ["documentId"] = added.ItemId, ["pages"] = "1-4" });

        var summary = Summary(contents);
        Assert.Equal(new[] { 1, 2 }, summary.GetProperty("pages").EnumerateArray().Select(p => p.GetInt32()));
        Assert.Equal(4, summary.GetProperty("documentPageCount").GetInt32());
        Assert.Contains("3-4", summary.GetProperty("notShown").GetString());
        var images = contents.OfType<DataContent>().ToList();
        Assert.Equal(2, images.Count);
        Assert.All(images, image => Assert.Equal("image/png", image.MediaType));
        Assert.Equal(DocxFactory.HeadingText, Encoding.UTF8.GetString(images[0].Data.ToArray()));
    }

    [Fact]
    public async Task Render_preview_shows_only_the_pages_an_edit_changes_and_saves_nothing()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var original = DocxFactory.Contract();
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, original, "contract.docx");
        var preview = Function(workspace, "render_preview");
        using var inspected = JsonDocument.Parse(await new OfficeAgentTools(workspace.Client).InspectDocument("workspace", added.ItemId));
        var dateParagraph = inspected.RootElement.GetProperty("paragraphs")[3].GetProperty("paraId").GetString();
        var plan = JsonSerializer.Serialize(new
        {
            operations = new object[]
            {
                new { op = "changeText", target = new { paraId = dateParagraph, expect = DocxFactory.DateText }, with = "Signed in December.", mode = "Direct" }
            }
        });

        var contents = await Invoke(preview, new() { ["connectionId"] = "workspace", ["documentId"] = added.ItemId, ["planJson"] = plan });

        var summary = Summary(contents);
        Assert.False(summary.GetProperty("saved").GetBoolean());
        Assert.Equal(new[] { 4 }, summary.GetProperty("changedPages").EnumerateArray().Select(p => p.GetInt32()));
        Assert.Equal("Signed in December.", Encoding.UTF8.GetString(contents.OfType<DataContent>().Single().Data.ToArray()));
        using var stored = await workspace.Client.OpenReadAsync("workspace", added.ItemId);
        using var bytes = new MemoryStream();
        await stored.Stream.CopyToAsync(bytes);
        Assert.Equal(original, bytes.ToArray());
    }

    [Fact]
    public async Task Render_preview_returns_the_plan_errors_when_the_plan_is_invalid()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");

        var contents = await Invoke(Function(workspace, "render_preview"),
            new() { ["connectionId"] = "workspace", ["documentId"] = added.ItemId, ["planJson"] = "{ not json" });

        Assert.Equal("invalid-json", Summary(contents).GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.Empty(contents.OfType<DataContent>());
    }

    [Fact]
    public async Task A_render_failure_comes_back_as_an_error_with_its_code()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");
        var tools = new OfficeAgentTools(workspace.Client);
        var render = tools.AsAIFunctions(new OfficeAgentToolsOptions { Renderer = new Unavailable() }).Single(f => f.Name == "render_document");

        var contents = await Invoke(render, new() { ["connectionId"] = "workspace", ["documentId"] = added.ItemId });

        Assert.Equal("renderer-unavailable", Summary(contents).GetProperty("errors")[0].GetProperty("code").GetString());
    }

    [Theory]
    [InlineData("3", true, 3, 3)]
    [InlineData(" 2 - 4 ", true, 2, 4)]
    [InlineData("changed", true, 0, 0)]
    [InlineData("", true, 0, 0)]
    [InlineData("0", false, 0, 0)]
    [InlineData("4-2", false, 0, 0)]
    [InlineData("all", false, 0, 0)]
    public void Pages_are_one_page_a_range_or_changed(string pages, bool valid, int first, int last)
    {
        Assert.Equal(valid, OfficeAgentTools.TryParsePages(pages, allowChanged: true, out var f, out var l, out var problem));
        Assert.Equal((first, last), (f, l));
        Assert.Equal(valid, problem.Length == 0);
    }

    private static AIFunction Function(AiToolsTests.ToolsWorkspace workspace, string name, int maximumPages = 3) =>
        new OfficeAgentTools(workspace.Client)
            .AsAIFunctions(new OfficeAgentToolsOptions { Renderer = new ParagraphPages(), MaximumRenderedPages = maximumPages })
            .Single(f => f.Name == name);

    private static async Task<IList<AIContent>> Invoke(AIFunction function, Dictionary<string, object?> arguments) =>
        Assert.IsAssignableFrom<IList<AIContent>>(await function.InvokeAsync(new AIFunctionArguments(arguments)));

    private static JsonElement Summary(IList<AIContent> contents) =>
        JsonDocument.Parse(Assert.IsType<TextContent>(contents[0]).Text).RootElement;

    /// <summary>One "page" per body paragraph; the page image is the paragraph's text.</summary>
    private sealed class ParagraphPages : IDocumentRenderer
    {
        public Task<RenderResult> RenderAsync(Stream document, RenderOptions options, CancellationToken cancellationToken = default)
        {
            using var copy = new MemoryStream();
            document.CopyTo(copy);
            copy.Position = 0;
            using var word = WordprocessingDocument.Open(copy, false);
            var texts = word.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().Select(p => p.InnerText).ToList();
            var last = Math.Min(options.LastPage ?? texts.Count, texts.Count);
            var pages = Enumerable.Range(options.FirstPage, last - options.FirstPage + 1)
                .Select(number => new RenderedPage { PageNumber = number, Content = Encoding.UTF8.GetBytes(texts[number - 1]) })
                .ToList();
            return Task.FromResult(RenderResult.Success(pages, texts.Count));
        }
    }

    private sealed class Unavailable : IDocumentRenderer
    {
        public Task<RenderResult> RenderAsync(Stream document, RenderOptions options, CancellationToken cancellationToken = default) =>
            Task.FromResult(RenderResult.Failure(RenderFailureCodes.RendererUnavailable, "No LibreOffice here."));
    }
}
