using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json.Nodes;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeAgent.Bridge;

namespace OfficeAgent.Tests;

/// <summary>
/// The library bridge the Python package speaks: JSON-RPC lines in, results, errors and the
/// <c>writing</c> notice out. Driven through <see cref="BridgeHost"/> exactly as the
/// executable runs it, with streams in place of stdin and stdout.
/// </summary>
public sealed class LibraryBridgeTests : IDisposable
{
    private readonly string _folder = Directory.CreateTempSubdirectory("officeagent-bridge-").FullName;

    public void Dispose()
    {
        try { Directory.Delete(_folder, recursive: true); } catch (IOException) { }
    }

    [Fact]
    public void Legacy_clients_keep_the_original_contract()
    {
        Assert.Equal("5dfce598762b75fa58397e6b69537cb10bae37abf10cf1983fb2c34c948733fd", BridgeContract.LegacySha256);
        Assert.DoesNotContain(BridgeContract.Operations(legacy: true), op => op.Name == "calculate");
    }

    [Fact]
    public async Task Calculate_edits_and_recalculates_before_saving_a_copy()
    {
        var path = Save("sales.xlsx", XlsxFactory.WorkbookWithTable());
        var output = Path.Combine(_folder, "calculated.xlsx");
        var before = File.ReadAllBytes(path);
        var replies = await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "calculate", Plan("d1", new JsonObject
            {
                ["op"] = "setCell",
                ["target"] = new JsonObject { ["sheetId"] = 7, ["address"] = "B2" },
                ["value"] = "25"
            })),
            Request(3, "save", new JsonObject { ["handle"] = "d1", ["path"] = output }),
            Request(4, "open", Source(output)),
            Request(5, "inspect", new JsonObject { ["handle"] = "d2" }));
        Assert.True(Result(replies, 2)["committed"]!.GetValue<bool>());
        Assert.NotNull(Result(replies, 2)["report"]!["calculation"]);
        Assert.Equal("25", Cell(Result(replies, 5)["cells"]!.AsArray(), "C2")["rawValue"]!.GetValue<string>());
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public async Task Hello_reports_the_contract_committed_in_docs()
    {
        var replies = await RunAsync(Request(1, "hello", new JsonObject { ["client"] = "test" }));

        var result = Result(replies, 1);
        Assert.Equal(BridgeContract.Version, result["contractVersion"]!.GetValue<string>());
        var committed = File.ReadAllText(Path.Combine(RepositoryRoot(), "docs", "library-contract.json")).Replace("\r\n", "\n");
        Assert.Equal(Hash(Encoding.UTF8.GetBytes(committed)), result["contractSha256"]!.GetValue<string>());
        Assert.False(string.IsNullOrEmpty(result["engineVersion"]!.GetValue<string>()));
    }

    [Fact]
    public void Every_operation_is_in_the_contract_with_a_request_and_result_schema()
    {
        var contract = JsonNode.Parse(BridgeContract.Text)!;
        Assert.Equal("officeagent-mcp --bridge --contract=0.2", contract["protocol"]!["start"]!.GetValue<string>());
        var operations = contract["operations"]!.AsObject();
        Assert.True(operations.ContainsKey("calculate"));
        Assert.Equal(BridgeOperation.All.Select(operation => operation.Name), operations.Select(pair => pair.Key));
        Assert.All(operations, pair =>
        {
            Assert.NotNull(pair.Value!["params"]);
            Assert.NotNull(pair.Value!["result"]);
        });
        Assert.Contains("version-conflict", contract["errorCodes"]!.AsArray().Select(code => code!.GetValue<string>()));
    }

    [Fact]
    public async Task A_tracked_edit_by_find_target_is_saved_in_place_after_the_writing_notice()
    {
        var path = Save("contract.docx", DocxFactory.Contract());

        var replies = await RunAsync(
            Request(1, "open", new JsonObject
            {
                ["source"] = new JsonObject { ["path"] = path },
                ["trackChanges"] = true,
                ["author"] = "Legal bot"
            }),
            Request(2, "apply", Plan("d1", ChangeText(DocxFactory.DateText, "Effective date: 2026-12-08."))),
            Request(3, "save", new JsonObject { ["handle"] = "d1" }));

        Assert.True(Result(replies, 2)["committed"]!.GetValue<bool>());
        var saved = Result(replies, 3);
        Assert.Equal("committed", saved["writeOutcome"]!.GetValue<string>());

        // The notice comes before the reply and names what the reply then confirms.
        var notice = replies.FindIndex(reply => reply["method"]?.GetValue<string>() == "writing");
        var reply3 = replies.FindIndex(reply => reply["id"]?.GetValue<int>() == 3);
        Assert.InRange(notice, 0, reply3 - 1);
        Assert.Equal(saved["sha256"]!.GetValue<string>(), replies[notice]["params"]!["expectedSha256"]!.GetValue<string>());
        Assert.Equal(saved["previousSha256"]!.GetValue<string>(), replies[notice]["params"]!["previousSha256"]!.GetValue<string>());

        var xml = DocumentXml(path);
        Assert.Contains("<w:ins ", xml);
        Assert.Contains("w:author=\"Legal bot\"", xml);
        Assert.Equal(saved["sha256"]!.GetValue<string>(), Hash(File.ReadAllBytes(path)));
        Assert.Empty(Directory.GetFiles(_folder, ".~officeagent-*"));
    }

    [Fact]
    public async Task Edits_are_direct_unless_track_changes_is_on()
    {
        var path = Save("contract.docx", DocxFactory.Contract());

        await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "apply", Plan("d1", ChangeText(DocxFactory.DateText, "Effective date: 2026-12-08."))),
            Request(3, "save", new JsonObject { ["handle"] = "d1" }));

        var xml = DocumentXml(path);
        Assert.DoesNotContain("<w:ins ", xml);
        Assert.Contains("Effective date: 2026-12-08.", xml);
    }

    [Fact]
    public async Task Save_refuses_a_file_changed_on_disk_since_it_was_opened()
    {
        var path = Save("contract.docx", DocxFactory.Contract());
        var outside = DocxFactory.Contract().Concat(Array.Empty<byte>()).ToArray();

        var replies = await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "apply", Plan("d1", ChangeText(DocxFactory.DateText, "Effective date: 2026-12-08."))),
            Request(3, "toBytes", new JsonObject { ["handle"] = "d1" }),
            Request(4, "save", new JsonObject { ["handle"] = "d1" }),
            beforeLast: () => File.WriteAllBytes(path, Changed(outside)));

        Assert.Equal("version-conflict", ErrorCode(replies, 4));
        Assert.Equal(Changed(outside), File.ReadAllBytes(path));
        Assert.DoesNotContain(replies, reply => reply["method"]?.GetValue<string>() == "writing");
    }

    [Fact]
    public async Task Save_as_refuses_an_existing_destination_unless_overwrite_is_set()
    {
        var path = Save("contract.docx", DocxFactory.Contract());
        var destination = Save("existing.docx", DocxFactory.Contract());
        var before = File.ReadAllBytes(destination);

        var replies = await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "apply", Plan("d1", ChangeText(DocxFactory.DateText, "Effective date: 2026-12-08."))),
            Request(3, "save", new JsonObject { ["handle"] = "d1", ["path"] = destination }),
            Request(4, "save", new JsonObject { ["handle"] = "d1", ["path"] = destination, ["overwrite"] = true }));

        Assert.Equal("already-exists", ErrorCode(replies, 3));
        Assert.Equal("committed", Result(replies, 4)["writeOutcome"]!.GetValue<string>());
        Assert.NotEqual(before, File.ReadAllBytes(destination));
        Assert.Contains("Effective date: 2026-12-08.", DocumentXml(destination));
    }

    [Fact]
    public async Task Preview_changes_neither_the_file_nor_the_open_document()
    {
        var path = Save("contract.docx", DocxFactory.Contract());
        var before = File.ReadAllBytes(path);

        var replies = await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "preview", Plan("d1", ChangeText(DocxFactory.DateText, "Effective date: 2026-12-08."))),
            Request(3, "toBytes", new JsonObject { ["handle"] = "d1" }));

        Assert.True(Result(replies, 2)["report"]!["isValid"]!.GetValue<bool>());
        Assert.False(Result(replies, 2)["committed"]!.GetValue<bool>());
        Assert.Equal(Result(replies, 1)["sha256"]!.GetValue<string>(), Result(replies, 3)["sha256"]!.GetValue<string>());
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public async Task Text_that_is_not_there_is_refused_with_the_wire_code()
    {
        var path = Save("contract.docx", DocxFactory.Contract());

        var replies = await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "apply", Plan("d1", ChangeText("Not in the document", "x"))));

        var outcome = Result(replies, 2);
        Assert.False(outcome["committed"]!.GetValue<bool>());
        Assert.Equal("anchor-not-found", outcome["report"]!["errors"]![0]!["code"]!.GetValue<string>());
    }

    [Fact]
    public async Task A_deck_is_edited_directly_and_a_tracked_edit_on_it_is_refused()
    {
        var path = Save("deck.pptx", PptxFactory.Deck());
        var inspect = await RunAsync(Request(1, "open", Source(path)), Request(2, "inspect", new JsonObject { ["handle"] = "d1" }));
        var text = Result(inspect, 2)["paragraphs"]!.AsArray()
            .Select(paragraph => paragraph!["text"]!.GetValue<string>())
            .First(value => value.Length > 3);

        var tracked = ChangeText(text, "Changed title");
        tracked["mode"] = "Tracked";
        var replies = await RunAsync(
            Request(1, "open", new JsonObject { ["source"] = new JsonObject { ["path"] = path }, ["trackChanges"] = true }),
            Request(2, "apply", Plan("d1", ChangeText(text, "Changed title"))),
            Request(3, "apply", Plan("d1", tracked)));

        Assert.True(Result(replies, 2)["committed"]!.GetValue<bool>());
        Assert.False(Result(replies, 3)["committed"]!.GetValue<bool>());
    }

    [Fact]
    public async Task A_cell_edit_keeps_the_formula_that_reads_it()
    {
        var path = Save("sales.xlsx", XlsxFactory.WorkbookWithTable());

        var replies = await RunAsync(
            Request(1, "open", Source(path)),
            Request(2, "apply", Plan("d1", new JsonObject
            {
                ["op"] = "setCell",
                ["target"] = new JsonObject { ["sheetId"] = 7, ["address"] = "B2" },
                ["value"] = "25"
            })),
            Request(3, "save", new JsonObject { ["handle"] = "d1" }),
            Request(4, "open", Source(path)),
            Request(5, "inspect", new JsonObject { ["handle"] = "d2" }));

        Assert.True(Result(replies, 2)["committed"]!.GetValue<bool>());
        var cells = Result(replies, 5)["cells"]!.AsArray();
        Assert.Equal("25", Cell(cells, "B2")["rawValue"]!.GetValue<string>());
        Assert.Equal("SUM(B2)", Cell(cells, "C2")["formula"]!.GetValue<string>());
    }

    [Fact]
    public async Task An_invalid_batch_writes_nothing_and_the_valid_items_go_through_as_a_new_batch()
    {
        var template = Save("quote.docx", QuoteTemplate());
        var output = Directory.CreateDirectory(Path.Combine(_folder, "out")).FullName;

        var discovered = Result(await RunAsync(Request(1, "templateDiscover",
            new JsonObject { ["template"] = new JsonObject { ["path"] = template } })), 1);
        var row = discovered["repeatingRows"]![0]!;

        JsonObject Item(string name, string? customer) => new()
        {
            ["outputName"] = name,
            ["binding"] = new JsonObject
            {
                ["values"] = customer is null ? new JsonObject() : new JsonObject { ["CustomerName"] = customer },
                ["repeatingTables"] = new JsonArray(new JsonObject
                {
                    ["tablePath"] = row["tablePath"]!.GetValue<string>(),
                    ["templateRowIndex"] = row["templateRowIndex"]!.GetValue<int>(),
                    ["records"] = new JsonArray(
                        new JsonObject { ["Description"] = "Consulting", ["Quantity"] = "2", ["Price"] = "1200.00" },
                        new JsonObject { ["Description"] = "Support", ["Quantity"] = "1", ["Price"] = "300.00" })
                })
            }
        };

        JsonObject Populate(int id, params JsonObject[] items) => Request(id, "templatePopulate", new JsonObject
        {
            ["template"] = new JsonObject { ["path"] = template },
            ["batch"] = new JsonObject { ["items"] = new JsonArray(items) },
            ["outputFolder"] = output
        });

        var refused = await RunAsync(Populate(1, Item("acme.docx", "Acme"), Item("blank.docx", null), Item("contoso.docx", "Contoso")));
        var refusal = Result(refused, 1);
        Assert.False(refusal["committed"]!.GetValue<bool>());
        Assert.Empty(Directory.GetFiles(output));
        var blank = refusal["items"]!.AsArray().Single(item => item!["outputName"]!.GetValue<string>() == "blank.docx")!;
        Assert.Equal("Failed", blank["outcome"]!.GetValue<string>());
        Assert.Contains("CustomerName", blank["diagnostics"]!.ToJsonString());

        var accepted = await RunAsync(Populate(1, Item("acme.docx", "Acme"), Item("contoso.docx", "Contoso")));
        Assert.True(Result(accepted, 1)["committed"]!.GetValue<bool>());
        Assert.Equal(new[] { "acme.docx", "contoso.docx" }, Directory.GetFiles(output).Select(Path.GetFileName).Order());
        var acme = DocumentXml(Path.Combine(output, "acme.docx"));
        Assert.Contains("Acme", acme);
        Assert.Contains("Support", acme);
    }

    [Fact]
    public async Task Unknown_operations_and_handles_are_refused_with_their_codes()
    {
        var replies = await RunAsync(
            Request(1, "nope", new JsonObject()),
            Request(2, "inspect", new JsonObject { ["handle"] = "d9" }),
            Request(3, "open", new JsonObject { ["source"] = new JsonObject { ["path"] = Path.Combine(_folder, "missing.docx") } }),
            Request(4, "open", new JsonObject { ["source"] = new JsonObject(), ["unexpected"] = 1 }));

        Assert.Equal("unknown-operation", ErrorCode(replies, 1));
        Assert.Equal("unknown-handle", ErrorCode(replies, 2));
        Assert.Equal("not-found", ErrorCode(replies, 3));
        Assert.Equal("invalid-json", ErrorCode(replies, 4));
    }

    // ── Helpers ─────────────────────────────────────────────────────────

    private static async Task<List<JsonObject>> RunAsync(params JsonObject[] requests) =>
        await RunAsync(requests, beforeLast: null);

    private static Task<List<JsonObject>> RunAsync(JsonObject first, JsonObject second, JsonObject third, JsonObject fourth, Action beforeLast) =>
        RunAsync(new[] { first, second, third, fourth }, beforeLast);

    /// <summary>
    /// Runs the requests through one bridge session. With <paramref name="beforeLast"/>, the
    /// session is split: everything but the last request runs, the action runs, then the last
    /// request is sent, so a test can change the disk between two calls of one session.
    /// </summary>
    private static async Task<List<JsonObject>> RunAsync(JsonObject[] requests, Action? beforeLast)
    {
        var input = new BlockingInput();
        var output = new LockedOutput();
        var run = Task.Run(() => BridgeHost.RunAsync(input, output));

        var expected = requests.Length - 1;
        foreach (var request in requests[..^1]) input.Send(request.ToJsonString());
        if (beforeLast is not null)
        {
            await WaitForRepliesAsync(output, expected);
            beforeLast();
        }
        input.Send(requests[^1].ToJsonString());
        input.Complete();
        Assert.Equal(0, await run);

        return Lines(output);
    }

    private static async Task WaitForRepliesAsync(LockedOutput output, int count)
    {
        for (var attempt = 0; attempt < 600; attempt++)
        {
            if (Lines(output).Count(line => line.ContainsKey("id")) >= count) return;
            await Task.Delay(50);
        }
        throw new TimeoutException("The bridge did not answer in time.");
    }

    private static List<JsonObject> Lines(LockedOutput output) =>
        Encoding.UTF8.GetString(output.Snapshot())
            .Split('\n', StringSplitOptions.RemoveEmptyEntries)
            .Select(line => JsonNode.Parse(line)!.AsObject())
            .ToList();

    private static JsonObject Request(int id, string method, JsonObject parameters) => new()
    {
        ["jsonrpc"] = "2.0",
        ["id"] = id,
        ["method"] = method,
        ["params"] = parameters
    };

    private static JsonObject Source(string path) => new() { ["source"] = new JsonObject { ["path"] = path } };

    private static JsonObject Plan(string handle, params JsonObject[] operations) => new()
    {
        ["handle"] = handle,
        ["plan"] = new JsonObject { ["operations"] = new JsonArray(operations) }
    };

    private static JsonObject ChangeText(string find, string with) => new()
    {
        ["op"] = "changeText",
        ["target"] = new JsonObject { ["find"] = find },
        ["with"] = with
    };

    private static JsonNode Result(List<JsonObject> replies, int id)
    {
        var reply = replies.Single(line => line["id"]?.GetValue<int>() == id);
        Assert.True(reply.ContainsKey("result"), $"Request {id} failed: {reply.ToJsonString()}");
        return reply["result"]!;
    }

    private static string ErrorCode(List<JsonObject> replies, int id)
    {
        var reply = replies.Single(line => line["id"]?.GetValue<int>() == id);
        Assert.True(reply.ContainsKey("error"), $"Request {id} succeeded: {reply.ToJsonString()}");
        return reply["error"]!["data"]!["code"]!.GetValue<string>();
    }

    private static JsonNode Cell(JsonArray cells, string address) =>
        cells.Single(cell => cell!["anchor"]!["address"]!.GetValue<string>() == address)!;

    private string Save(string name, byte[] bytes)
    {
        var path = Path.Combine(_folder, name);
        File.WriteAllBytes(path, bytes);
        return path;
    }

    private static byte[] Changed(byte[] bytes)
    {
        using var stream = new MemoryStream();
        stream.Write(bytes);
        using (var document = WordprocessingDocument.Open(stream, isEditable: true))
        {
            document.MainDocumentPart!.Document.Body!.AppendChild(new Paragraph(new Run(new Text("Someone else's edit."))));
            document.MainDocumentPart.Document.Save();
        }
        return stream.ToArray();
    }

    private static string DocumentXml(string path)
    {
        using var archive = ZipFile.OpenRead(path);
        using var reader = new StreamReader(archive.GetEntry("word/document.xml")!.Open());
        return reader.ReadToEnd();
    }

    private static string Hash(byte[] bytes) => Convert.ToHexStringLower(SHA256.HashData(bytes));

    private static string RepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "OfficeAgent.NET.sln")))
            directory = directory.Parent;
        return directory?.FullName ?? throw new InvalidOperationException("The repository root was not found.");
    }

    private static byte[] QuoteTemplate()
    {
        using var ms = new MemoryStream();
        using (var document = WordprocessingDocument.Create(ms, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new Document(new Body(
                new Paragraph(new Run(new Text("Quote for ") { Space = DocumentFormat.OpenXml.SpaceProcessingModeValues.Preserve }),
                    new SdtRun(
                        new SdtProperties(new Tag { Val = "CustomerName" }, new SdtId { Val = 11 }),
                        new SdtContentRun(new Run(new Text("CUSTOMER"))))),
                new Table(
                    new TableProperties(new TableStyle { Val = "TableGrid" }),
                    new TableGrid(new GridColumn { Width = "3600" }, new GridColumn { Width = "1200" }, new GridColumn { Width = "1800" }),
                    QuoteRow("Description", "Quantity", "Price"),
                    QuoteRow("{{Description}}", "{{Quantity}}", "{{Price}}")),
                new Paragraph()));
            main.Document.Save();
        }
        return ms.ToArray();
    }

    private static TableRow QuoteRow(params string[] values) =>
        new(values.Select(value => new TableCell(new Paragraph(new Run(new Text(value))))));

    /// <summary>A stdout stand-in a test can read while the bridge is still writing to it.</summary>
    private sealed class LockedOutput : MemoryStream
    {
        public override void Write(byte[] buffer, int offset, int count)
        {
            lock (this) base.Write(buffer, offset, count);
        }

        public byte[] Snapshot()
        {
            lock (this) return ToArray();
        }
    }

    /// <summary>A stdin stand-in that hands lines to the bridge as they are sent and ends on <see cref="Complete"/>.</summary>
    private sealed class BlockingInput : Stream
    {
        private readonly System.Collections.Concurrent.BlockingCollection<byte[]> _chunks = new();
        private byte[] _current = Array.Empty<byte>();
        private int _offset;

        public void Send(string line) => _chunks.Add(Encoding.UTF8.GetBytes(line + "\n"));

        public void Complete() => _chunks.CompleteAdding();

        public override int Read(byte[] buffer, int offset, int count)
        {
            if (_offset >= _current.Length)
            {
                if (!_chunks.TryTake(out var next, Timeout.Infinite)) return 0;
                _current = next;
                _offset = 0;
            }
            var taken = Math.Min(count, _current.Length - _offset);
            Array.Copy(_current, _offset, buffer, offset, taken);
            _offset += taken;
            return taken;
        }

        public override bool CanRead => true;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }
}
