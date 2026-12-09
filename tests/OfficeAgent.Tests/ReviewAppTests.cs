using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeAgent.AgentFramework;
using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

/// <summary>
/// Review before it is written: every edit result carries a Markdown summary, the review view
/// shows a preview with Apply and Discard, and Apply saves only the document that was previewed.
/// </summary>
public sealed class ReviewAppTests
{
    private const string SetSubject =
        "{ \"operations\": [ { \"op\": \"setProperty\", " +
        "\"target\": { \"$anchor\": \"node\", \"kind\": \"docProperty\", \"path\": \"core/subject\" }, " +
        "\"value\": \"Adapted for Globex\" } ] }";

    private const string SetTitle =
        "{ \"operations\": [ { \"op\": \"setProperty\", " +
        "\"target\": { \"$anchor\": \"node\", \"kind\": \"docProperty\", \"path\": \"core/title\" }, " +
        "\"value\": \"Changed meanwhile\" } ] }";

    [Fact]
    public async Task A_previewed_plan_is_applied_while_the_document_is_unchanged()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");

        using var preview = JsonDocument.Parse(await tools.PreviewPlan("workspace", added.ItemId, SetSubject));
        var inputSha256 = preview.RootElement.GetProperty("receipt").GetProperty("inputSha256").GetString()!;
        Assert.StartsWith("**Preview, nothing saved yet**: 1 change.", preview.RootElement.GetProperty("summary").GetString());

        using var applied = JsonDocument.Parse(await tools.ApplyReviewedPlan("workspace", added.ItemId, SetSubject, inputSha256));

        Assert.True(applied.RootElement.GetProperty("committed").GetBoolean(), applied.RootElement.ToString());
        Assert.Equal(inputSha256, applied.RootElement.GetProperty("receipt").GetProperty("inputSha256").GetString());
        Assert.StartsWith("**Saved contract.docx**: 1 change.", applied.RootElement.GetProperty("summary").GetString());
    }

    [Fact]
    public async Task A_document_changed_since_the_preview_is_not_written()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");

        using var preview = JsonDocument.Parse(await tools.PreviewPlan("workspace", added.ItemId, SetSubject));
        var inputSha256 = preview.RootElement.GetProperty("receipt").GetProperty("inputSha256").GetString()!;
        using (var meanwhile = JsonDocument.Parse(await tools.ApplyPlan("workspace", added.ItemId, SetTitle)))
            Assert.True(meanwhile.RootElement.GetProperty("committed").GetBoolean());
        var before = await BytesAsync(workspace, added.ItemId);

        using var refused = JsonDocument.Parse(await tools.ApplyReviewedPlan("workspace", added.ItemId, SetSubject, inputSha256));

        Assert.False(refused.RootElement.GetProperty("committed").GetBoolean());
        Assert.Equal("stale-snapshot", refused.RootElement.GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.Equal("notWritten", refused.RootElement.GetProperty("writeOutcome").GetString());
        Assert.StartsWith("**Nothing was saved**: 1 problem.\n- `stale-snapshot`", refused.RootElement.GetProperty("summary").GetString());
        Assert.Equal(before, await BytesAsync(workspace, added.ItemId));
    }

    [Fact]
    public async Task Applying_a_reviewed_plan_needs_the_preview_hash()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);

        using var refused = JsonDocument.Parse(await tools.ApplyReviewedPlan("workspace", "any", SetSubject, " "));

        Assert.Equal("invalid-argument", refused.RootElement.GetProperty("errors")[0].GetProperty("code").GetString());
    }

    [Fact]
    public async Task The_server_links_preview_plan_to_the_view_and_hides_the_apply_tool_from_the_model()
    {
        await using var server = await Server.StartAsync(new OfficeAgentMcpOptions { EphemeralConnectionId = "session" });

        var tools = await server.Client.ListToolsAsync();
        var preview = Assert.Single(tools, t => t.Name == "preview_plan");
        Assert.Equal(ReviewApp.ResourceUri, (string?)preview.ProtocolTool.Meta?["ui"]?["resourceUri"]);
        var apply = Assert.Single(tools, t => t.Name == "apply_reviewed_plan");
        Assert.Equal("app", (string?)apply.ProtocolTool.Meta?["ui"]?["visibility"]?[0]);
        Assert.True(apply.ProtocolTool.Annotations?.DestructiveHint);

        var resources = await server.Client.ListResourcesAsync();
        Assert.Contains(resources, r => r.Uri == ReviewApp.ResourceUri);
        var read = await server.Client.ReadResourceAsync(ReviewApp.ResourceUri);
        var page = Assert.IsType<TextResourceContents>(Assert.Single(read.Contents));
        Assert.Equal("text/html;profile=mcp-app", page.MimeType);
        Assert.StartsWith("<!DOCTYPE html>", page.Text);
        Assert.True((bool?)page.Meta?["ui"]?["prefersBorder"]);
    }

    [Fact]
    public async Task The_view_round_trip_saves_through_the_server()
    {
        await using var server = await Server.StartAsync(new OfficeAgentMcpOptions { EphemeralConnectionId = "session" });
        var imported = await CallAsync(server.Client, "import_document_content", new Dictionary<string, object?>
        {
            ["connectionId"] = "session", ["name"] = "contract.docx", ["contentBase64"] = Convert.ToBase64String(DocxFactory.Contract())
        });
        var documentId = imported.GetProperty("documentId").GetString()!;
        var preview = await CallAsync(server.Client, "preview_plan", new Dictionary<string, object?>
        {
            ["connectionId"] = "session", ["documentId"] = documentId, ["planJson"] = SetSubject
        });

        // What the view sends when the person chooses Apply.
        var applied = await CallAsync(server.Client, "apply_reviewed_plan", new Dictionary<string, object?>
        {
            ["connectionId"] = "session", ["documentId"] = documentId, ["planJson"] = SetSubject,
            ["inputSha256"] = preview.GetProperty("receipt").GetProperty("inputSha256").GetString(),
            ["saveMode"] = "Replace", ["newName"] = ""
        });

        Assert.True(applied.GetProperty("committed").GetBoolean(), applied.ToString());
    }

    [Theory]
    [InlineData(false, "Full")]
    [InlineData(true, "Copilot")]
    public async Task Without_the_view_nothing_links_to_it(bool reviewApp, string profile)
    {
        var options = new OfficeAgentMcpOptions { EphemeralConnectionId = "session", ReviewApp = reviewApp, ToolProfile = profile };
        await using var server = await Server.StartAsync(options);

        var tools = await server.Client.ListToolsAsync();
        Assert.DoesNotContain(tools, t => t.Name == "apply_reviewed_plan");
        Assert.All(tools, t => Assert.Null(t.ProtocolTool.Meta?["ui"]));
        Assert.Empty(OfficeAgentMcpServer.CreateResources(options));
    }

    [Fact]
    public void The_view_loads_nothing_from_elsewhere_and_writes_no_markup_from_data()
    {
        var html = ReviewApp.Html;

        Assert.DoesNotContain("innerHTML", html);
        Assert.DoesNotContain("outerHTML", html);
        Assert.DoesNotContain("insertAdjacentHTML", html);
        Assert.DoesNotContain("<script src", html);
        Assert.DoesNotContain("<link", html);
        Assert.DoesNotContain("@import", html);
        Assert.Contains("\"ui/initialize\"", html);
        Assert.Contains("\"apply_reviewed_plan\"", html);
    }

    private static async Task<byte[]> BytesAsync(AiToolsTests.ToolsWorkspace workspace, string itemId)
    {
        using var content = await workspace.Client.OpenReadAsync(OfficeAgent.Abstractions.DocumentReference.ForFileSystem("workspace", itemId));
        using var copy = new MemoryStream();
        await content.Stream.CopyToAsync(copy);
        return copy.ToArray();
    }

    private static async Task<JsonElement> CallAsync(McpClient client, string name, IReadOnlyDictionary<string, object?> arguments)
    {
        var result = await client.CallToolAsync(name, arguments);
        var text = Assert.Single(result.Content.OfType<TextContentBlock>()).Text;
        using var document = JsonDocument.Parse(text);
        var json = document.RootElement.ValueKind == JsonValueKind.String ? document.RootElement.GetString()! : text;
        using var inner = JsonDocument.Parse(json);
        return inner.RootElement.Clone();
    }

    private sealed class Server : IAsyncDisposable
    {
        private readonly WebApplication _app;

        private Server(WebApplication app, McpClient client)
        {
            _app = app;
            Client = client;
        }

        public McpClient Client { get; }

        public static async Task<Server> StartAsync(OfficeAgentMcpOptions options)
        {
            var builder = WebApplication.CreateBuilder(new[] { "--urls", "http://127.0.0.1:0" });
            builder.Services.AddHttpContextAccessor();
            builder.Services.AddMcpServer()
                .WithHttpTransport()
                .WithTools(OfficeAgentMcpServer.BuildToolset(options))
                .WithResources(OfficeAgentMcpServer.CreateResources(options));
            var app = builder.Build();
            app.MapMcp();
            await app.StartAsync();
            var address = new Uri(app.Services.GetRequiredService<IServer>()
                .Features.Get<IServerAddressesFeature>()!.Addresses.Single());
            var client = await McpClient.CreateAsync(new HttpClientTransport(
                new HttpClientTransportOptions { Endpoint = address, TransportMode = HttpTransportMode.StreamableHttp },
                NullLoggerFactory.Instance));
            return new Server(app, client);
        }

        public async ValueTask DisposeAsync()
        {
            await Client.DisposeAsync();
            await _app.DisposeAsync();
        }
    }
}
