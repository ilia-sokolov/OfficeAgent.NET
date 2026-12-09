using System.Text.Json;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.DependencyInjection;
using OfficeAgent.AgentFramework;
using OfficeAgent.Core;
using OfficeAgent.Core.DocumentProviders;
using OfficeAgent.Excel;
using OfficeAgent.PowerPoint;
using OfficeAgent.Word;

namespace OfficeAgent.Tests;

/// <summary>
/// The Copilot profile: a short list of job-shaped tools with flat arguments and short results,
/// which Copilot Studio and Microsoft 365 Copilot can choose among and call without plans.
/// </summary>
public sealed class CopilotProfileTests
{
    private static readonly string[] Expected =
    {
        "list_documents", "find_templates", "read_document", "revise_document", "review_document",
        "update_workbook", "fill_template", "build_deck", "save_attachment"
    };

    // ── The schemas a Copilot client can read ───────────────────────────

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void The_profile_is_short_flat_and_described_briefly(bool strict)
    {
        using var workspace = new Workspace();
        var functions = Copilot(workspace, strict);

        Assert.Equal(Expected.OrderBy(n => n), functions.Select(f => f.Name).OrderBy(n => n));
        foreach (var function in functions)
        {
            Assert.True(function.Description.Length <= 1000, $"{function.Name}: {function.Description.Length} characters");
            var schema = function.JsonSchema.GetRawText();
            foreach (var keyword in new[] { "$ref", "anyOf", "allOf", "oneOf", "$defs" })
                Assert.DoesNotContain($"\"{keyword}\"", schema, StringComparison.Ordinal);
            AssertFlat(function.Name, function.JsonSchema, depth: 0);
        }
    }

    [Fact]
    public void The_profile_instructions_are_short() =>
        Assert.True(OfficeAgentTools.CopilotPromptGuidance.Length < 2048, $"{OfficeAgentTools.CopilotPromptGuidance.Length} characters");

    [Fact]
    public void Registration_and_creation_still_gate_the_profile()
    {
        using var workspace = new Workspace();
        var tools = new OfficeAgentTools(workspace.Client);

        var readOnly = tools.AsAIFunctions(new OfficeAgentToolsOptions { Profile = OfficeAgentToolProfile.Copilot, AllowRegistration = true })
            .Select(f => f.Name).ToList();
        var createOnly = tools.AsAIFunctions(new OfficeAgentToolsOptions { Profile = OfficeAgentToolProfile.Copilot, AllowCreation = true })
            .Select(f => f.Name).ToList();

        Assert.Contains("revise_document", readOnly);
        Assert.DoesNotContain("fill_template", readOnly);
        Assert.Equal(new[] { "fill_template", "build_deck", "save_attachment" }, createOnly);
    }

    /// <summary>Every property is one type; an array holds objects whose properties are scalars.</summary>
    private static void AssertFlat(string tool, JsonElement schema, int depth)
    {
        if (schema.TryGetProperty("type", out var type))
            Assert.True(type.ValueKind == JsonValueKind.String, $"{tool}: a property has more than one type: {type}");
        if (schema.TryGetProperty("properties", out var properties))
        {
            Assert.True(depth <= 2, $"{tool}: nested more than an array of flat objects");
            foreach (var property in properties.EnumerateObject())
                AssertFlat(tool, property.Value, depth + 1);
        }
        if (schema.TryGetProperty("items", out var items))
        {
            Assert.Equal("object", items.GetProperty("type").GetString());
            foreach (var property in items.GetProperty("properties").EnumerateObject())
                Assert.Equal("string", property.Value.GetProperty("type").GetString());
        }
    }

    // ── The jobs ─────────────────────────────────────────────────────────

    [Fact]
    public async Task Read_document_returns_text_fields_and_a_short_shape()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());

        var read = Root(await Tools(workspace).ReadDocument("workspace", "contract.docx"));

        Assert.True(read.GetProperty("done").GetBoolean());
        Assert.Contains(DocxFactory.HeadingText, read.GetProperty("text").GetString());
        Assert.Equal(DocxFactory.ClientControlTag, read.GetProperty("fields")[0].GetString());
        Assert.Equal("word", read.GetProperty("format").GetString());
    }

    [Fact]
    public async Task Revise_document_makes_tracked_changes_and_comments_that_review_lists()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);

        var revised = Root(await tools.ReviseDocument("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Master Services Agreement" },
            new RevisionRequest { Find = "Effective date", Comment = "Confirm the date with Legal." }
        }));
        var reviewed = Root(await tools.ReviewDocument("workspace", "contract.docx"));

        Assert.True(revised.GetProperty("done").GetBoolean(), revised.GetRawText());
        Assert.Contains("Master Services Agreement", revised.GetProperty("summary").GetString());
        Assert.NotEmpty(reviewed.GetProperty("trackedChanges").EnumerateArray());
        Assert.Contains("Confirm the date with Legal.", reviewed.GetProperty("comments")[0].GetString());
    }

    [Fact]
    public async Task Revise_document_saves_nothing_when_a_text_is_not_there()
    {
        using var workspace = new Workspace();
        var original = DocxFactory.Contract();
        workspace.Stage("contract.docx", original);

        var revised = Root(await Tools(workspace).ReviseDocument("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Agreement" },
            new RevisionRequest { Find = "No such words", ReplaceWith = "x" }
        }));

        Assert.False(revised.GetProperty("done").GetBoolean());
        Assert.StartsWith("Not done. Nothing was saved.", revised.GetProperty("summary").GetString());
        Assert.Equal("anchor-not-found", revised.GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.Equal(original, File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx")));
    }

    [Fact]
    public async Task Fill_template_fills_fields_and_names_what_it_left()
    {
        using var workspace = new Workspace();
        workspace.Stage("letter-template.docx", DocxFactory.Contract());

        var filled = Root(await Tools(workspace).FillTemplate("workspace", "letter-template.docx", "letter.docx", new[]
        {
            new FieldValue { Field = DocxFactory.ClientControlTag, Value = "Northwind Traders" },
            new FieldValue { Field = "Nonexistent", Value = "x" }
        }));

        Assert.True(filled.GetProperty("done").GetBoolean(), filled.GetRawText());
        Assert.Equal("letter.docx", filled.GetProperty("name").GetString());
        Assert.Equal(DocxFactory.ClientControlTag, filled.GetProperty("filled")[0].GetString());
        Assert.Equal("Nonexistent", filled.GetProperty("unknownFields")[0].GetString());
        var text = workspace.Client.Inspect(File.ReadAllBytes(Path.Combine(workspace.Root, "letter.docx")))
            .Paragraphs.Select(p => p.Text);
        Assert.Contains(text, t => t.Contains("Northwind Traders", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Build_deck_makes_one_slide_per_entry()
    {
        using var workspace = new Workspace();

        var built = Root(await Tools(workspace).BuildDeck("workspace", "review.pptx", new[]
        {
            new SlideContent { Title = "FY27 Priorities", Bullets = "Finish the migration\n- Rebuild the pipeline" },
            new SlideContent { Title = "Questions" }
        }));

        Assert.True(built.GetProperty("done").GetBoolean(), built.GetRawText());
        var deck = workspace.Client.Inspect(File.ReadAllBytes(Path.Combine(workspace.Root, "review.pptx")));
        var text = deck.Paragraphs.Select(p => p.Text).ToList();
        Assert.Contains("FY27 Priorities", text);
        Assert.Contains("Rebuild the pipeline", text);
        Assert.Contains("Questions", text);
    }

    [Fact]
    public async Task Update_workbook_writes_values_and_formulas_by_sheet_name()
    {
        using var workspace = new Workspace();
        workspace.Stage("budget.xlsx", XlsxFactory.WorkbookWithTwoSheets());

        var updated = Root(await Tools(workspace).UpdateWorkbook("workspace", "budget.xlsx", new[]
        {
            new CellValue { Sheet = "Sheet2", Cell = "B2", Value = "42" },
            new CellValue { Sheet = "sheet2", Cell = "B3", Value = "=B2*2" }
        }));
        var unknownSheet = Root(await Tools(workspace).UpdateWorkbook("workspace", "budget.xlsx", new[]
        {
            new CellValue { Sheet = "Totals", Cell = "A1", Value = "1" }
        }));

        Assert.True(updated.GetProperty("done").GetBoolean(), updated.GetRawText());
        var cells = workspace.Client.Inspect(File.ReadAllBytes(Path.Combine(workspace.Root, "budget.xlsx")),
            new Abstractions.InspectOptions { Fidelity = Abstractions.Fidelity.Content, SheetId = 2 }).Cells;
        Assert.Contains(cells, c => c.Anchor.Address == "B2" && c.RawValue == "42");
        Assert.Contains(cells, c => c.Anchor.Address == "B3" && c.Formula == "B2*2");
        Assert.False(unknownSheet.GetProperty("done").GetBoolean());
        Assert.Contains("Sheet1, Sheet2", unknownSheet.GetProperty("errors")[0].GetProperty("message").GetString());
    }

    [Fact]
    public async Task Save_attachment_stores_the_file_for_the_other_tools()
    {
        using var workspace = new Workspace();
        var tools = Tools(workspace);

        var saved = Root(await tools.SaveAttachment("workspace", "from-chat.docx", Convert.ToBase64String(DocxFactory.Contract())));
        var read = Root(await tools.ReadDocument("workspace", saved.GetProperty("source").GetString()!));
        var tooLarge = Root(await tools.SaveAttachment("workspace", "big.docx",
            new string('A', (OfficeAgentTools.MaximumAttachmentBytes / 3 + 1) * 4)));

        Assert.True(saved.GetProperty("done").GetBoolean(), saved.GetRawText());
        Assert.True(read.GetProperty("done").GetBoolean(), read.GetRawText());
        Assert.False(tooLarge.GetProperty("done").GetBoolean());
        Assert.Contains("16 MB", tooLarge.GetProperty("errors")[0].GetProperty("message").GetString());
        Assert.False(File.Exists(Path.Combine(workspace.Root, "big.docx")));
    }

    [Fact]
    public async Task An_array_sent_as_json_text_is_read_as_the_array()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var revise = Copilot(workspace, strict: false).Single(f => f.Name == "revise_document");

        var result = await revise.InvokeAsync(new AIFunctionArguments
        {
            ["connectionId"] = "workspace",
            ["source"] = "contract.docx",
            ["changes"] = "[{\"find\":\"Service Agreement\",\"replaceWith\":\"Agreement\"}]"
        });

        var root = Root(result is JsonElement element ? element.GetString()! : result!.ToString()!);
        Assert.True(root.GetProperty("done").GetBoolean(), root.GetRawText());
    }

    // ── Fixtures ─────────────────────────────────────────────────────────

    private static OfficeAgentTools Tools(Workspace workspace) => new(workspace.Client);

    private static AIFunction[] Copilot(Workspace workspace, bool strict) =>
        Tools(workspace).AsAIFunctions(new OfficeAgentToolsOptions
        {
            Profile = OfficeAgentToolProfile.Copilot,
            AllowRegistration = true,
            AllowCreation = true,
            StrictToolSchemas = strict
        });

    private static JsonElement Root(string json) => JsonDocument.Parse(json).RootElement.Clone();

    private sealed class Workspace : IDisposable
    {
        private readonly ServiceProvider _services;

        public Workspace()
        {
            Root = Path.Combine(Path.GetTempPath(), $"officeagent-copilot-{Guid.NewGuid():N}");
            Directory.CreateDirectory(Root);
            var services = new ServiceCollection();
            services.AddWordFormat();
            services.AddPowerPointFormat();
            services.AddExcelFormat();
            services.AddFileSystemDocumentProvider("workspace", Root, o => o.AllowedExtensions = new[] { ".docx", ".pptx", ".xlsx" });
            services.AddOfficeAgent();
            _services = services.BuildServiceProvider();
            Client = _services.GetRequiredService<OfficeAgentClient>();
        }

        public string Root { get; }
        public OfficeAgentClient Client { get; }

        public void Stage(string name, byte[] bytes) => File.WriteAllBytes(Path.Combine(Root, name), bytes);

        public void Dispose()
        {
            _services.Dispose();
            if (Directory.Exists(Root)) Directory.Delete(Root, recursive: true);
        }
    }
}
