using System.Text.Json;
using System.Text.Json.Nodes;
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
    public async Task One_change_can_replace_a_text_and_comment_on_it()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);

        var revised = Root(await tools.ReviseDocument("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Master Services Agreement", Comment = "Renamed." }
        }));
        var reviewed = Root(await tools.ReviewDocument("workspace", "contract.docx"));

        Assert.True(revised.GetProperty("done").GetBoolean(), revised.GetRawText());
        Assert.NotEmpty(reviewed.GetProperty("trackedChanges").EnumerateArray());
        Assert.Contains("Renamed.", reviewed.GetProperty("comments")[0].GetString());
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
        // The message reaches the person and must not name a tool this profile does not have.
        Assert.DoesNotContain("inspect_document", revised.GetProperty("errors")[0].GetProperty("message").GetString());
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

    [Fact]
    public async Task Reviewed_revise_document_saves_nothing_until_the_review_block_is_applied()
    {
        using var workspace = new Workspace();
        var original = DocxFactory.Contract();
        workspace.Stage("contract.docx", original);
        var tools = Tools(workspace);

        var previewed = Root(await tools.ReviewRevision("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Master Services Agreement", Comment = "Renamed for the new template." }
        }));

        Assert.True(previewed.GetProperty("done").GetBoolean(), previewed.GetRawText());
        Assert.False(previewed.GetProperty("saved").GetBoolean());
        Assert.Contains("Nothing is saved yet", previewed.GetProperty("summary").GetString());
        Assert.Equal(original, File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx")));

        var review = previewed.GetProperty("review");
        var plan = JsonNode.Parse(review.GetProperty("planJson").GetString()!)!;
        Assert.NotNull(plan["snapshot"]?["eTag"]);
        Assert.All(plan["operations"]!.AsArray(), op => Assert.Null(op!["target"]!["find"]));
        Assert.Equal("Replace", review.GetProperty("saveMode").GetString());

        var applied = Root(await tools.ApplyReviewedPlan(
            review.GetProperty("connectionId").GetString()!, review.GetProperty("documentId").GetString()!,
            review.GetProperty("planJson").GetString()!, review.GetProperty("inputSha256").GetString()!,
            review.GetProperty("saveMode").GetString()!));
        var reviewed = Root(await tools.ReviewDocument("workspace", "contract.docx"));

        Assert.True(applied.GetProperty("committed").GetBoolean(), applied.GetRawText());
        Assert.NotEmpty(reviewed.GetProperty("trackedChanges").EnumerateArray());
        Assert.Contains("Renamed for the new template.", reviewed.GetProperty("comments")[0].GetString());
    }

    [Fact]
    public async Task A_reviewed_revision_is_not_applied_after_the_document_changed()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);

        var review = Root(await tools.ReviewRevision("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Agreement" }
        })).GetProperty("review");
        Assert.True(Root(await tools.ReviseDocument("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Effective date", Comment = "Changed meanwhile." }
        })).GetProperty("done").GetBoolean());
        var changed = File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx"));

        var applied = Root(await tools.ApplyReviewedPlan(
            review.GetProperty("connectionId").GetString()!, review.GetProperty("documentId").GetString()!,
            review.GetProperty("planJson").GetString()!, review.GetProperty("inputSha256").GetString()!));

        Assert.False(applied.GetProperty("committed").GetBoolean());
        Assert.Equal(changed, File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx")));
    }

    [Fact]
    public async Task Reviewed_update_workbook_previews_cells_and_a_missing_text_is_refused_as_before()
    {
        using var workspace = new Workspace();
        var workbook = XlsxFactory.WorkbookWithTwoSheets();
        workspace.Stage("budget.xlsx", workbook);
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);

        var cells = Root(await tools.ReviewWorkbookUpdate("workspace", "budget.xlsx", new[]
        {
            new CellValue { Sheet = "Sheet2", Cell = "B2", Value = "42" }
        }, saveAsCopy: true));
        var missing = Root(await tools.ReviewRevision("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "No such words", ReplaceWith = "x" }
        }));

        Assert.True(cells.GetProperty("done").GetBoolean(), cells.GetRawText());
        Assert.False(cells.GetProperty("saved").GetBoolean());
        Assert.Equal("NewVersion", cells.GetProperty("review").GetProperty("saveMode").GetString());
        Assert.Equal(workbook, File.ReadAllBytes(Path.Combine(workspace.Root, "budget.xlsx")));
        Assert.False(missing.GetProperty("done").GetBoolean());
        Assert.Equal("anchor-not-found", missing.GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.False(missing.TryGetProperty("review", out _));
    }

    [Fact]
    public async Task Reviewed_revision_items_show_each_paragraph_and_apply_only_what_the_person_kept()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);

        var review = Root(await tools.ReviewRevision("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "shall provide services", ReplaceWith = "will provide services", Comment = "Plainer." },
            new RevisionRequest { Find = "Effective date", Comment = "Confirm the date." }
        })).GetProperty("review");
        var items = review.GetProperty("items");

        Assert.Equal(2, items.GetArrayLength());
        var first = items[0];
        Assert.Equal(new[] { 0, 1 }, first.GetProperty("ops").EnumerateArray().Select(n => n.GetInt32()));
        var excerpt = first.GetProperty("excerpt");
        Assert.Equal(DocxFactory.HeadingText, excerpt.GetProperty("heading").GetString());
        Assert.Equal(JsonValueKind.Null, excerpt.GetProperty("before").ValueKind);
        Assert.Equal(DocxFactory.ClauseText, excerpt.GetProperty("text").GetString());
        Assert.Equal(DocxFactory.ClauseText.IndexOf("shall provide services", StringComparison.Ordinal), excerpt.GetProperty("start").GetInt32());
        Assert.Equal("shall provide services".Length, excerpt.GetProperty("length").GetInt32());
        Assert.StartsWith("Client: ", excerpt.GetProperty("after").GetString());
        Assert.Equal(1.0 / 3, excerpt.GetProperty("position").GetDouble(), 3);
        Assert.Equal(new[] { "with", "text" }, first.GetProperty("edits").EnumerateArray().Select(e => e.GetProperty("field").GetString()));
        Assert.Equal(JsonValueKind.Null, items[1].GetProperty("replaceWith").ValueKind);
        Assert.Equal(DocxFactory.DateText, items[1].GetProperty("excerpt").GetProperty("text").GetString());

        // As the view does: the second change left out, the first one's replacement edited.
        var planJson = ComposeLikeTheView(review, keep: new[] { true, false },
            edited: new Dictionary<(int, int), string> { [(0, 0)] = "must provide services" });
        var applied = Root(await tools.ApplyReviewedPlan(
            review.GetProperty("connectionId").GetString()!, review.GetProperty("documentId").GetString()!,
            planJson, review.GetProperty("inputSha256").GetString()!));
        var reviewed = Root(await tools.ReviewDocument("workspace", "contract.docx"));

        Assert.True(applied.GetProperty("committed").GetBoolean(), applied.GetRawText());
        Assert.Contains(reviewed.GetProperty("trackedChanges").EnumerateArray(), c => c.GetString()!.Contains("must provide services"));
        Assert.DoesNotContain(reviewed.GetProperty("trackedChanges").EnumerateArray(), c => c.GetString()!.Contains("will provide services"));
        var comment = Assert.Single(reviewed.GetProperty("comments").EnumerateArray());
        Assert.Contains("Plainer.", comment.GetString());
    }

    [Fact]
    public async Task Reviewed_workbook_items_name_row_and_column_and_an_edited_value_can_become_a_formula()
    {
        using var workspace = new Workspace();
        workspace.Stage("budget.xlsx", XlsxFactory.WorkbookWithTwoSheets());
        var tools = Tools(workspace);
        Assert.True(Root(await tools.UpdateWorkbook("workspace", "budget.xlsx", new[]
        {
            new CellValue { Sheet = "Sheet1", Cell = "A2", Value = "Revenue" },
            new CellValue { Sheet = "Sheet1", Cell = "B1", Value = "Q3" },
            new CellValue { Sheet = "Sheet1", Cell = "B2", Value = "100" }
        })).GetProperty("done").GetBoolean());

        var review = Root(await tools.ReviewWorkbookUpdate("workspace", "budget.xlsx", new[]
        {
            new CellValue { Sheet = "Sheet1", Cell = "B2", Value = "120" },
            new CellValue { Sheet = "Sheet1", Cell = "b3", Value = "5" }
        })).GetProperty("review");
        var items = review.GetProperty("items");

        Assert.Equal(2, items.GetArrayLength());
        var cell = items[0];
        Assert.Equal("Sheet1", cell.GetProperty("sheet").GetString());
        Assert.Equal("B2", cell.GetProperty("cell").GetString());
        Assert.Equal("Revenue", cell.GetProperty("row").GetString());
        Assert.Equal("Q3", cell.GetProperty("column").GetString());
        Assert.Equal("100", cell.GetProperty("before").GetString());
        Assert.Equal("120", cell.GetProperty("after").GetString());
        Assert.Equal("cell", cell.GetProperty("edits")[0].GetProperty("field").GetString());
        Assert.Equal("B3", items[1].GetProperty("cell").GetString());

        var planJson = ComposeLikeTheView(review, keep: new[] { true, false },
            edited: new Dictionary<(int, int), string> { [(0, 0)] = "=40+2" });
        var applied = Root(await tools.ApplyReviewedPlan(
            review.GetProperty("connectionId").GetString()!, review.GetProperty("documentId").GetString()!,
            planJson, review.GetProperty("inputSha256").GetString()!));

        Assert.True(applied.GetProperty("committed").GetBoolean(), applied.GetRawText());
        using var saved = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(Path.Combine(workspace.Root, "budget.xlsx"), false);
        var sheet = saved.WorkbookPart!.WorksheetParts.First(part =>
            saved.WorkbookPart.GetIdOfPart(part) == saved.WorkbookPart.Workbook.Sheets!
                .Elements<DocumentFormat.OpenXml.Spreadsheet.Sheet>().First(s => s.Name == "Sheet1").Id!.Value);
        var cells = sheet.Worksheet.Descendants<DocumentFormat.OpenXml.Spreadsheet.Cell>().ToList();
        Assert.Equal("40+2", cells.Single(c => c.CellReference == "B2").CellFormula?.Text);
        Assert.DoesNotContain(cells, c => c.CellReference == "B3");
    }

    [Fact]
    public async Task Under_a_required_snapshot_direct_saves_are_refused_and_reviewed_saves_apply()
    {
        using var workspace = new Workspace();
        var original = DocxFactory.Contract();
        workspace.Stage("contract.docx", original);
        workspace.Stage("budget.xlsx", XlsxFactory.WorkbookWithTwoSheets());
        var tools = new OfficeAgentTools(workspace.Client) { RequirePlanSnapshot = true };
        var change = new[] { new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Agreement" } };

        var direct = Root(await tools.ReviseDocument("workspace", "contract.docx", change));
        var cells = Root(await tools.UpdateWorkbook("workspace", "budget.xlsx", new[] { new CellValue { Sheet = "Sheet2", Cell = "B2", Value = "1" } }));

        Assert.False(direct.GetProperty("done").GetBoolean());
        Assert.Equal("snapshot-required", direct.GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.Contains("ReviewBeforeSave", direct.GetProperty("summary").GetString());
        Assert.DoesNotContain("inspect_document", direct.GetProperty("summary").GetString());
        Assert.Equal("snapshot-required", cells.GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.Equal(original, File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx")));

        var review = Root(await tools.ReviewRevision("workspace", "contract.docx", change)).GetProperty("review");
        var applied = Root(await tools.ApplyReviewedPlan(
            review.GetProperty("connectionId").GetString()!, review.GetProperty("documentId").GetString()!,
            review.GetProperty("planJson").GetString()!, review.GetProperty("inputSha256").GetString()!));
        var again = Root(await tools.ApplyReviewedPlan(
            review.GetProperty("connectionId").GetString()!, review.GetProperty("documentId").GetString()!,
            review.GetProperty("planJson").GetString()!, review.GetProperty("inputSha256").GetString()!));

        Assert.True(applied.GetProperty("committed").GetBoolean(), applied.GetRawText());
        Assert.False(again.GetProperty("committed").GetBoolean());
    }

    [Fact]
    public void Review_before_save_keeps_the_tool_names_and_only_changes_what_they_say()
    {
        using var workspace = new Workspace();
        var plain = Copilot(workspace, strict: false);
        var reviewed = Tools(workspace).AsAIFunctions(new OfficeAgentToolsOptions
        {
            Profile = OfficeAgentToolProfile.Copilot, AllowRegistration = true, AllowCreation = true,
            StrictToolSchemas = false, ReviewBeforeSave = true
        });

        Assert.Equal(plain.Select(f => f.Name), reviewed.Select(f => f.Name));
        Assert.Contains("Nothing is saved now", reviewed.Single(f => f.Name == "revise_document").Description);
        Assert.Contains("Nothing is saved now", reviewed.Single(f => f.Name == "update_workbook").Description);
        Assert.Equal(
            plain.Single(f => f.Name == "revise_document").JsonSchema.GetRawText(),
            reviewed.Single(f => f.Name == "revise_document").JsonSchema.GetRawText());
        Assert.True((OfficeAgentTools.CopilotPromptGuidance + OfficeAgentTools.CopilotReviewPromptGuidance).Length < 2048);
    }

    [Fact]
    public async Task A_retried_revision_returns_the_first_result_and_applies_nothing_again()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);
        var change = new[] { new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Agreement", Comment = "Shortened." } };

        var first = Root(await tools.ReviseDocument("workspace", "contract.docx", change));
        var saved = File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx"));
        var retry = Root(await tools.ReviseDocument("workspace", "contract.docx", change));
        var reviewed = Root(await tools.ReviewDocument("workspace", "contract.docx"));

        Assert.True(first.GetProperty("done").GetBoolean(), first.GetRawText());
        Assert.False(first.TryGetProperty("alreadySaved", out _));
        Assert.True(retry.GetProperty("done").GetBoolean(), retry.GetRawText());
        Assert.True(retry.GetProperty("alreadySaved").GetBoolean());
        Assert.Contains("Nothing was applied again", retry.GetProperty("summary").GetString());
        Assert.Equal(first.GetProperty("documentId").GetString(), retry.GetProperty("documentId").GetString());
        Assert.Equal(saved, File.ReadAllBytes(Path.Combine(workspace.Root, "contract.docx")));
        Assert.Single(reviewed.GetProperty("comments").EnumerateArray());
    }

    [Fact]
    public async Task The_same_request_after_the_document_changed_is_applied_again()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var tools = Tools(workspace);
        var comment = new[] { new RevisionRequest { Find = "Effective date", Comment = "Check." } };

        Assert.True(Root(await tools.ReviseDocument("workspace", "contract.docx", comment)).GetProperty("done").GetBoolean());
        Assert.True(Root(await tools.ReviseDocument("workspace", "contract.docx", new[]
        {
            new RevisionRequest { Find = "Service Agreement", ReplaceWith = "Agreement" }
        })).GetProperty("done").GetBoolean());
        var again = Root(await tools.ReviseDocument("workspace", "contract.docx", comment));
        var reviewed = Root(await tools.ReviewDocument("workspace", "contract.docx"));

        Assert.True(again.GetProperty("done").GetBoolean(), again.GetRawText());
        Assert.False(again.TryGetProperty("alreadySaved", out _));
        Assert.Equal(2, reviewed.GetProperty("comments").GetArrayLength());
    }

    [Fact]
    public async Task A_retried_save_as_copy_makes_one_copy()
    {
        using var workspace = new Workspace();
        workspace.Stage("budget.xlsx", XlsxFactory.WorkbookWithTwoSheets());
        var tools = Tools(workspace);
        var cells = new[] { new CellValue { Sheet = "Sheet2", Cell = "B2", Value = "42" } };

        var first = Root(await tools.UpdateWorkbook("workspace", "budget.xlsx", cells, saveAsCopy: true));
        var retry = Root(await tools.UpdateWorkbook("workspace", "budget.xlsx", cells, saveAsCopy: true));

        Assert.True(first.GetProperty("done").GetBoolean(), first.GetRawText());
        Assert.True(retry.GetProperty("alreadySaved").GetBoolean(), retry.GetRawText());
        Assert.Equal(first.GetProperty("name").GetString(), retry.GetProperty("name").GetString());
        Assert.Equal(2, Directory.GetFiles(workspace.Root, "*.xlsx").Length);
    }

    [Fact]
    public async Task An_expired_or_unreadable_record_does_not_stop_a_save()
    {
        using var workspace = new Workspace();
        workspace.Stage("contract.docx", DocxFactory.Contract());
        var comment = new[] { new RevisionRequest { Find = "Effective date", Comment = "Check." } };
        var expired = new OfficeAgentTools(workspace.Client) { RecentSaves = new FixedRecentSaves(DateTimeOffset.UtcNow.AddHours(-1)) };
        var broken = new OfficeAgentTools(workspace.Client) { RecentSaves = new FixedRecentSaves(null) };

        Assert.True(Root(await expired.ReviseDocument("workspace", "contract.docx", comment)).GetProperty("done").GetBoolean());
        var again = Root(await expired.ReviseDocument("workspace", "contract.docx", comment));
        var failing = Root(await broken.ReviseDocument("workspace", "contract.docx", comment));

        Assert.False(again.TryGetProperty("alreadySaved", out _), again.GetRawText());
        Assert.True(failing.GetProperty("done").GetBoolean(), failing.GetRawText());
        Assert.Equal(3, Root(await expired.ReviewDocument("workspace", "contract.docx")).GetProperty("comments").GetArrayLength());
    }

    /// <summary>A store that remembers everything with one saved time, or fails every call when that is null.</summary>
    private sealed class FixedRecentSaves(DateTimeOffset? savedAt) : IRecentSaveStore
    {
        private readonly Dictionary<string, RecentSave> _saves = new();

        public Task<RecentSave?> FindAsync(string key, CancellationToken cancellationToken = default) =>
            savedAt is null
                ? throw new InvalidOperationException("store down")
                : Task.FromResult(_saves.TryGetValue(key, out var save) ? save : null);

        public Task RememberAsync(string key, RecentSave save, CancellationToken cancellationToken = default)
        {
            if (savedAt is null) throw new InvalidOperationException("store down");
            _saves[key] = save with { SavedAt = savedAt.Value };
            return Task.CompletedTask;
        }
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

    /// <summary>
    /// The plan the review view sends for a person's choice: the operations of the items left
    /// ticked, with edited values written into them. Mirrors composedPlan in ReviewApp.html.
    /// </summary>
    private static string ComposeLikeTheView(JsonElement review, bool[] keep, IReadOnlyDictionary<(int Item, int Edit), string> edited)
    {
        var plan = JsonNode.Parse(review.GetProperty("planJson").GetString()!)!.AsObject();
        var operations = plan["operations"]!.AsArray();
        var kept = new HashSet<int>();
        var covered = new HashSet<int>();
        var items = review.GetProperty("items");
        for (var item = 0; item < items.GetArrayLength(); item++)
        {
            foreach (var op in items[item].GetProperty("ops").EnumerateArray())
            {
                covered.Add(op.GetInt32());
                if (keep[item]) kept.Add(op.GetInt32());
            }
            if (!keep[item]) continue;
            var edits = items[item].GetProperty("edits");
            for (var edit = 0; edit < edits.GetArrayLength(); edit++)
            {
                if (!edited.TryGetValue((item, edit), out var value)) continue;
                var operation = operations[edits[edit].GetProperty("op").GetInt32()]!.AsObject();
                var field = edits[edit].GetProperty("field").GetString()!;
                if (field != "cell") operation[field] = value;
                else if (value.StartsWith('=')) { operation["formula"] = value[1..]; operation.Remove("value"); }
                else { operation["value"] = value; operation.Remove("formula"); }
            }
        }
        var remaining = operations.Select((op, index) => (op, index))
            .Where(entry => kept.Contains(entry.index) || !covered.Contains(entry.index))
            .Select(entry => entry.op!.DeepClone()).ToArray();
        plan["operations"] = new JsonArray(remaining);
        return plan.ToJsonString();
    }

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
