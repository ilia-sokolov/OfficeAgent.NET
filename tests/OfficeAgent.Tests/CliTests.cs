using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json.Nodes;
using OfficeAgent.Bridge;
using OfficeAgent.Core;
using OfficeAgent.Excel;
using OfficeAgent.PowerPoint;
using OfficeAgent.Word;

namespace OfficeAgent.Tests;

/// <summary>
/// The <c>officeagent</c> command line: each command run in process with writers in place of
/// stdout and stderr, against real files in a temporary folder.
/// </summary>
public sealed class CliTests : IDisposable
{
    private readonly string _folder = Directory.CreateTempSubdirectory("officeagent-cli-").FullName;

    public void Dispose()
    {
        try { Directory.Delete(_folder, recursive: true); } catch (IOException) { }
    }

    [Fact]
    public async Task No_arguments_prints_help_and_exits_with_the_usage_code()
    {
        var run = await RunAsync();

        Assert.Equal(CliHost.Usage, run.Exit);
        Assert.Contains("officeagent", run.Out);
        Assert.Equal(CliHost.Done, (await RunAsync("--help")).Exit);
    }

    [Fact]
    public async Task A_replace_saves_a_new_file_and_leaves_the_source_as_it_was()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var before = Hash(source);
        var output = Path.Combine(_folder, "out.docx");

        var run = await RunAsync("replace", source, "Acme Corp", "Contoso Ltd", "--all", "-o", output);

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains("Saved", run.Out);
        Assert.Equal(before, Hash(source));
        Assert.Contains("Contoso Ltd", DocumentXml(output));
        Assert.DoesNotContain("Acme Corp", DocumentXml(output));
    }

    [Fact]
    public async Task A_tracked_replace_in_place_names_the_author()
    {
        var source = Save("contract.docx", DocxFactory.Contract());

        var run = await RunAsync("replace", source, "Acme Corp", "Contoso Ltd", "--all", "--track", "--author", "Legal", "--in-place");

        Assert.Equal(CliHost.Done, run.Exit);
        var xml = DocumentXml(source);
        Assert.Contains("<w:ins ", xml);
        Assert.Contains("w:author=\"Legal\"", xml);
    }

    [Fact]
    public async Task A_dry_run_reports_the_changes_and_writes_nothing()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var before = Hash(source);

        var run = await RunAsync("replace", source, "Acme Corp", "Contoso Ltd", "--all", "--dry-run", "--json");

        Assert.Equal(CliHost.Done, run.Exit);
        var result = JsonNode.Parse(run.Out)!;
        Assert.True((bool)result["done"]!);
        Assert.True((bool)result["dryRun"]!);
        Assert.NotEmpty(result["report"]!["changes"]!.AsArray());
        Assert.Equal(before, Hash(source));
        Assert.Single(Directory.GetFiles(_folder));
    }

    [Fact]
    public async Task A_write_without_an_output_is_a_usage_error_and_writes_nothing()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var before = Hash(source);

        var run = await RunAsync("replace", source, "Acme Corp", "Contoso Ltd");

        Assert.Equal(CliHost.Usage, run.Exit);
        Assert.Equal("usage", (string?)JsonNode.Parse(run.Err)!["code"]);
        Assert.Equal(before, Hash(source));
    }

    [Theory]
    [InlineData("bogus")]
    [InlineData("inspect", "--no-such-option")]
    public async Task An_unknown_command_or_option_is_a_usage_error(params string[] args)
    {
        var run = await RunAsync(args);

        Assert.Equal(CliHost.Usage, run.Exit);
        var error = JsonNode.Parse(run.Err)!;
        Assert.Equal("usage", (string?)error["code"]);
        Assert.Equal(CliHost.Usage, (int)error["exitCode"]!);
    }

    [Fact]
    public async Task Text_that_is_not_in_the_document_is_refused_with_the_anchor_code()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var before = Hash(source);

        var run = await RunAsync("replace", source, "Fabrikam", "Contoso", "--in-place");

        Assert.Equal(CliHost.Refused, run.Exit);
        Assert.Contains("anchor-not-found", run.Err);
        Assert.Equal(before, Hash(source));
    }

    [Fact]
    public async Task Text_found_twice_is_refused_unless_all_is_given()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var before = Hash(source);

        var run = await RunAsync("replace", source, "Acme Corp", "Contoso Ltd", "--in-place");

        Assert.Equal(CliHost.Refused, run.Exit);
        Assert.Equal(before, Hash(source));
    }

    [Fact]
    public async Task A_missing_file_is_unreadable()
    {
        var run = await RunAsync("inspect", Path.Combine(_folder, "missing.docx"));

        Assert.Equal(CliHost.Unreadable, run.Exit);
        Assert.Equal("not-found", (string?)JsonNode.Parse(run.Err)!["code"]);
    }

    [Fact]
    public async Task A_file_that_is_not_an_Office_package_is_unreadable()
    {
        var source = Save("notes.docx", "plain text, not a package"u8.ToArray());

        var run = await RunAsync("inspect", source);

        Assert.Equal(CliHost.Unreadable, run.Exit);
    }

    [Fact]
    public async Task Inspect_and_find_print_JSON_an_agent_can_read()
    {
        var source = Save("contract.docx", DocxFactory.Contract());

        var inspect = await RunAsync("inspect", source, "--json");
        Assert.Equal(CliHost.Done, inspect.Exit);
        Assert.Contains(DocxFactory.HeadingText, inspect.Out);
        Assert.NotNull(JsonNode.Parse(inspect.Out));

        var find = await RunAsync("find", source, "Acme Corp", "--json");
        Assert.Equal(CliHost.Done, find.Exit);
        Assert.DoesNotContain("\\u0022", find.Out);
        Assert.NotNull(JsonNode.Parse(find.Out));
    }

    [Fact]
    public async Task Fill_sets_a_content_control_by_its_tag()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var output = Path.Combine(_folder, "filled.docx");

        var run = await RunAsync("fill", source, "--set", $"{DocxFactory.ClientControlTag}=Contoso Ltd", "-o", output);

        Assert.Equal(CliHost.Done, run.Exit);
        var xml = DocumentXml(output);
        Assert.Contains("Contoso Ltd", xml);
        Assert.DoesNotContain(DocxFactory.ClientPlaceholder, xml);
    }

    [Fact]
    public async Task A_template_filled_into_a_docx_is_a_document_Word_opens()
    {
        var template = Save("letter.dotx", AsTemplate(DocxFactory.Contract()));
        var output = Path.Combine(_folder, "letter.docx");

        var run = await RunAsync("fill", template, "--set", $"{DocxFactory.ClientControlTag}=Northwind", "-o", output);

        Assert.Equal(CliHost.Done, run.Exit);
        using var filled = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(output, false);
        Assert.Equal(DocumentFormat.OpenXml.WordprocessingDocumentType.Document, filled.DocumentType);
        using var source = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(template, false);
        Assert.Equal(DocumentFormat.OpenXml.WordprocessingDocumentType.Template, source.DocumentType);
    }

    [Fact]
    public async Task Fill_without_a_value_is_a_usage_error()
    {
        var source = Save("contract.docx", DocxFactory.Contract());

        Assert.Equal(CliHost.Usage, (await RunAsync("fill", source, "-o", Path.Combine(_folder, "x.docx"))).Exit);
        Assert.Equal(CliHost.Usage, (await RunAsync("fill", source, "--set", "novalue", "-o", Path.Combine(_folder, "x.docx"))).Exit);
    }

    [Fact]
    public async Task Apply_reads_a_plan_from_stdin()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var output = Path.Combine(_folder, "out.docx");
        var plan = """[{"op":"changeText","target":{"find":"Service Agreement"},"with":"Master Services Agreement"}]""";

        var run = await RunAsync(new StringReader(plan), "apply", source, "-", "-o", output, "--json");

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Equal(output, (string?)JsonNode.Parse(run.Out)!["saved"]!["path"]);
        Assert.Contains("Master Services Agreement", DocumentXml(output));
    }

    [Fact]
    public async Task Preview_reads_a_plan_file_and_writes_nothing()
    {
        var source = Save("contract.docx", DocxFactory.Contract());
        var before = Hash(source);
        var plan = Path.Combine(_folder, "plan.json");
        File.WriteAllText(plan, """{"operations":[{"op":"changeText","target":{"find":"Service Agreement"},"with":"Agreement"}]}""");

        var run = await RunAsync("preview", source, plan);

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains("nothing was written", run.Out);
        Assert.Equal(before, Hash(source));
    }

    [Fact]
    public async Task Create_makes_a_blank_document_and_refuses_to_overwrite()
    {
        var output = Path.Combine(_folder, "new.docx");

        var created = await RunAsync("create", output, "--json");
        Assert.Equal(CliHost.Done, created.Exit);
        Assert.True(File.Exists(output));
        var before = Hash(output);

        var again = await RunAsync("create", output);
        Assert.Equal(CliHost.Failed, again.Exit);
        Assert.Equal("already-exists", (string?)JsonNode.Parse(again.Err)!["code"]);
        Assert.Equal(before, Hash(output));
    }

    [Fact]
    public async Task Create_from_a_template_keeps_the_template_s_content()
    {
        var template = Save("contract.docx", DocxFactory.Contract());
        var output = Path.Combine(_folder, "from-template.docx");

        var run = await RunAsync("create", output, "--template", template);

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains(DocxFactory.HeadingText, DocumentXml(output));
    }

    [Fact]
    public async Task Compare_lists_the_differences_between_two_documents()
    {
        var original = Save("old.docx", DocxFactory.Contract());
        var revised = Path.Combine(_folder, "new.docx");
        Assert.Equal(CliHost.Done, (await RunAsync("replace", original, "Acme Corp", "Contoso Ltd", "--all", "-o", revised)).Exit);

        var run = await RunAsync("compare", original, revised);

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains("difference", run.Out);
        Assert.DoesNotContain("0 differences", run.Out);
    }

    [Fact]
    public async Task Compare_refuses_when_a_document_has_tracked_changes()
    {
        var original = Save("original.docx", DocxFactory.Contract());
        var revised = Path.Combine(_folder, "revised.docx");
        Assert.Equal(CliHost.Done, (await RunAsync("replace", original, "Acme Corp", "Contoso Ltd", "--all", "--track", "-o", revised)).Exit);

        var run = await RunAsync("compare", original, revised);

        Assert.Equal(CliHost.Refused, run.Exit);
        var error = JsonNode.Parse(run.Err)!;
        Assert.Equal("unsupported-existing-revisions", (string?)error["code"]);
        Assert.Contains("tracked revisions", (string?)error["message"], StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("0 differences", run.Out);
    }

    [Fact]
    public async Task Compare_refuses_when_the_format_cannot_be_compared()
    {
        var workbook = Save("a.xlsx", DataRefreshTests.FinanceWorkbook());
        var other = Save("b.xlsx", DataRefreshTests.FinanceWorkbook());

        var run = await RunAsync("compare", workbook, other);

        Assert.Equal(CliHost.Refused, run.Exit);
        var error = JsonNode.Parse(run.Err)!;
        Assert.Equal("unsupported-comparison-format", (string?)error["code"]);
        Assert.DoesNotContain("0 differences", run.Out);
    }

    [Fact]
    public async Task Compare_json_reports_incomplete_comparison_and_exits_refused()
    {
        var original = Save("original.docx", DocxFactory.Contract());
        var revised = Path.Combine(_folder, "revised.docx");
        Assert.Equal(CliHost.Done, (await RunAsync("replace", original, "Acme Corp", "Contoso Ltd", "--all", "--track", "-o", revised)).Exit);

        var run = await RunAsync("compare", original, revised, "--json");

        Assert.Equal(CliHost.Refused, run.Exit);
        var result = JsonNode.Parse(run.Out)!;
        Assert.False((bool)result["isComplete"]!);
        Assert.NotEmpty(result["diagnostics"]!.AsArray());
    }

    [Fact]
    public async Task Compare_reports_incomplete_when_differences_exist_but_not_everything_was_compared()
    {
        var original = Save("original.docx", DocxFactory.Contract());
        var revised = Path.Combine(_folder, "revised.docx");
        Assert.Equal(CliHost.Done, (await RunAsync("replace", original, "Acme Corp", "Contoso Ltd", "--all", "-o", revised)).Exit);
        var revisedBytes = AddHeader(File.ReadAllBytes(revised), "Confidential");
        File.WriteAllBytes(revised, revisedBytes);

        var run = await RunAsync("compare", original, revised);

        Assert.Equal(CliHost.Refused, run.Exit);
        Assert.Contains("difference", run.Out);
        Assert.DoesNotContain("0 differences", run.Out);
        Assert.Contains("Comparison incomplete:", run.Out);
    }

    [Fact]
    public async Task Refresh_writes_the_workbook_values_into_a_bound_report()
    {
        var office = new OfficeAgentClient(new WordModule(), new PowerPointModule(), new ExcelModule());
        var report = Save("report.docx", DataRefreshTests.BoundReport(office));
        var workbook = Save("finance.xlsx", DataRefreshTests.FinanceWorkbook());
        var before = Hash(report);

        var preview = await RunAsync("refresh", report, workbook, "--dry-run", "--json");
        Assert.Equal(CliHost.Done, preview.Exit);
        Assert.True((bool)JsonNode.Parse(preview.Out)!["dryRun"]!);
        Assert.Equal(before, Hash(report));

        var output = Path.Combine(_folder, "refreshed.docx");
        var run = await RunAsync("refresh", report, workbook, "-o", output);
        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains("$4,200,000", DocumentXml(output));
        Assert.Equal(before, Hash(report));
    }

    [Fact]
    public async Task List_shows_the_Office_files_in_a_folder()
    {
        Save("a.docx", DocxFactory.Contract());
        Save("b.txt", "not office"u8.ToArray());

        var run = await RunAsync("list", _folder, "--json");

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains("a.docx", run.Out);
        Assert.DoesNotContain("b.txt", run.Out);
    }

    [Fact]
    public async Task Templates_shows_only_the_templates_in_a_folder()
    {
        Save("a.docx", DocxFactory.Contract());
        Save("letter.dotx", AsTemplate(DocxFactory.Contract()));

        var run = await RunAsync("templates", _folder);

        Assert.Equal(CliHost.Done, run.Exit);
        Assert.Contains("letter.dotx", run.Out);
        Assert.DoesNotContain("a.docx", run.Out);
    }

    [Fact]
    public async Task Ops_names_every_operation_and_the_fields_of_one()
    {
        var all = await RunAsync("ops");
        Assert.Equal(CliHost.Done, all.Exit);
        Assert.Contains("changeText", all.Out);

        var one = await RunAsync("ops", "changeText");
        Assert.Equal(CliHost.Done, one.Exit);
        Assert.Contains("target", one.Out);
    }

    [Theory]
    [InlineData("outcome-unknown", CliHost.OutcomeUnknown)]
    [InlineData("not-found", CliHost.Unreadable)]
    [InlineData("version-conflict", CliHost.Failed)]
    [InlineData("anchor-not-found", CliHost.Refused)]
    public void Each_error_code_maps_to_one_exit_code(string code, int exit) =>
        Assert.Equal(exit, CliHost.ExitCodeFor(code));

    // ── helpers ──────────────────────────────────────────────────────────

    private sealed record Run(int Exit, string Out, string Err);

    private Task<Run> RunAsync(params string[] args) => RunAsync(null, args);

    private static async Task<Run> RunAsync(TextReader? stdin, params string[] args)
    {
        using var stdout = new StringWriter();
        using var stderr = new StringWriter();
        var exit = await CliHost.RunAsync(args, stdout, stderr, stdin);
        return new Run(exit, stdout.ToString(), stderr.ToString());
    }

    private string Save(string name, byte[] bytes)
    {
        var path = Path.Combine(_folder, name);
        File.WriteAllBytes(path, bytes);
        return path;
    }

    private static byte[] AsTemplate(byte[] document)
    {
        using var stream = new MemoryStream();
        stream.Write(document);
        using (var word = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, true))
            word.ChangeDocumentType(DocumentFormat.OpenXml.WordprocessingDocumentType.Template);
        return stream.ToArray();
    }

    private static string Hash(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static string DocumentXml(string path)
    {
        using var zip = ZipFile.OpenRead(path);
        using var reader = new StreamReader(zip.GetEntry("word/document.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static byte[] AddHeader(byte[] document, string text)
    {
        using var stream = new MemoryStream();
        stream.Write(document);
        using (var word = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, true))
        {
            var main = word.MainDocumentPart!;
            var headerPart = main.AddNewPart<DocumentFormat.OpenXml.Packaging.HeaderPart>();
            headerPart.Header = new DocumentFormat.OpenXml.Wordprocessing.Header(
                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                        new DocumentFormat.OpenXml.Wordprocessing.Text(text))));
            headerPart.Header.Save();
            var headerId = main.GetIdOfPart(headerPart);
            var sectPr = main.Document.Body!.Elements<DocumentFormat.OpenXml.Wordprocessing.SectionProperties>().LastOrDefault();
            if (sectPr is null)
            {
                sectPr = new DocumentFormat.OpenXml.Wordprocessing.SectionProperties();
                main.Document.Body.Append(sectPr);
            }
            sectPr.Append(new DocumentFormat.OpenXml.Wordprocessing.HeaderReference
            {
                Id = headerId,
                Type = DocumentFormat.OpenXml.Wordprocessing.HeaderFooterValues.Default
            });
            main.Document.Save();
        }
        return stream.ToArray();
    }
}
