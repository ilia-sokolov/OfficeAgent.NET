using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAgent.Abstractions;
using OfficeAgent.AgentFramework;
using OfficeAgent.Core;
using OfficeAgent.Core.DocumentProviders;
using Microsoft.Extensions.DependencyInjection;
using OfficeAgent.Excel;
using OfficeAgent.Excel.Calculation;
using OfficeAgent.PowerPoint;
using OfficeAgent.Word;
using DocFormat = OfficeAgent.Abstractions.DocumentFormat;

namespace OfficeAgent.Bridge;

/// <summary>
/// The operations of the library contract. One instance serves one client process; documents
/// opened through it live here until they are closed or the client goes away.
/// </summary>
/// <remarks>
/// Every operation works on local files or bytes the caller holds. There are no storage
/// connections: the caller of a library already has the file access, and the engine's own
/// package limits, encryption and macro refusals still apply to everything it reads.
/// </remarks>
internal sealed class BridgeOperations : IDisposable
{
    /// <summary>Environment variable that makes a save stop at a named point, for tests only.</summary>
    internal const string FaultVariable = "OFFICEAGENT_BRIDGE_FAULT";

    /// <summary>Exit code of a process stopped by <see cref="FaultVariable"/>.</summary>
    internal const int FaultExitCode = 86;

    private static readonly HashSet<string> TrackedVerbs = new(
        PlanOperationJsonConverter.ByVerb
            .Where(pair => typeof(ITrackedOperation).IsAssignableFrom(pair.Value))
            .Select(pair => pair.Key),
        StringComparer.OrdinalIgnoreCase);

    private static readonly IReadOnlyDictionary<DocFormat, string[]> Extensions = new Dictionary<DocFormat, string[]>
    {
        [DocFormat.Word] = new[] { ".docx", ".dotx" },
        [DocFormat.PowerPoint] = new[] { ".pptx", ".potx" },
        [DocFormat.Excel] = new[] { ".xlsx", ".xltx" }
    };

    private readonly BridgeWriter _writer;
    private readonly OfficeAgentClient _client;
    private readonly Dictionary<string, OpenDocument> _documents = new(StringComparer.Ordinal);
    private readonly string? _fault;
    private int _nextHandle;

    private readonly bool _legacy;
    private readonly ServiceProvider? _services;

    internal BridgeOperations(BridgeWriter writer, bool legacy = false)
    {
        _writer = writer;
        _legacy = legacy;
        if (legacy)
            _client = new OfficeAgentClient(new WordModule(), new PowerPointModule(), new ExcelModule());
        else
        {
            _services = new ServiceCollection().AddWordFormat().AddPowerPointFormat().AddExcelFormat()
                .AddExcelFormulaCalculation().AddOfficeAgent().BuildServiceProvider();
            _client = _services.GetRequiredService<OfficeAgentClient>();
        }
        _fault = Environment.GetEnvironmentVariable(FaultVariable);
    }

    public void Dispose()
    {
        _documents.Clear();
        _services?.Dispose();
    }

    // ── Session ────────────────────────────────────────────────────────

    [LibraryOperation("hello", "Returns the engine and contract versions. Call it first; a client refuses an engine outside the range it accepts.")]
    internal HelloResult Hello(HelloRequest request) => new()
    {
        EngineVersion = EngineVersion,
        ContractVersion = _legacy ? BridgeContract.LegacyVersion : BridgeContract.Version,
        ContractSha256 = _legacy ? BridgeContract.LegacySha256 : BridgeContract.Sha256,
        Platform = RuntimeInformation.RuntimeIdentifier,
        Formats = new[] { "word", "powerpoint", "excel" }
    };

    [LibraryOperation("capabilities", "Describes the formats, operations and change modes this engine supports.")]
    internal EngineCapabilities Capabilities() => _client.DescribeCapabilities();

    // ── Documents ──────────────────────────────────────────────────────

    [LibraryOperation("open", "Opens a document from a local path or from base64 bytes and returns a handle. Nothing is written.")]
    internal OpenResult Open(OpenRequest request)
    {
        if (request.Author is not null && string.IsNullOrWhiteSpace(request.Author))
            throw new ArgumentException("author must not be blank; leave it out for the default \"OfficeAgent\".");

        var (bytes, path, name) = Read(request.Source, nameof(request.Source));
        var format = ReadFormat(bytes, name);

        var handle = $"d{++_nextHandle}";
        var sha = Sha256(bytes);
        _documents[handle] = new OpenDocument
        {
            Bytes = bytes,
            Path = path,
            Name = name,
            Format = format,
            DiskSha256 = path is null ? null : sha,
            TrackChanges = request.TrackChanges,
            Author = request.Author
        };
        return new OpenResult { Handle = handle, Name = name, Path = path, Format = format, Sha256 = sha, Size = bytes.LongLength };
    }

    [LibraryOperation("close", "Frees a document handle. Unsaved changes are discarded.")]
    internal CloseResult Close(HandleRequest request) =>
        new() { Closed = _documents.Remove(request.Handle) };

    [LibraryOperation("inspect", "Returns the document's structure: paragraphs, slots, tables, slides, sheets and anchors.")]
    internal InspectResult Inspect(InspectRequest request)
    {
        var document = Document(request.Handle);
        return _client.Inspect(document.Handle(), request.Options ?? new InspectOptions());
    }

    [LibraryOperation("find", "Finds text in the document and returns each hit with its anchor and context.")]
    internal FindResult Find(FindRequest request)
    {
        var document = Document(request.Handle);
        return new FindResult { Hits = _client.Find(document.Handle(), request.Query) };
    }

    [LibraryOperation("preview", "Validates a plan against the document and reports what it would change. Writes nothing, changes nothing.")]
    internal async Task<ApplyOutcome> Preview(PlanRequest request)
    {
        var document = Document(request.Handle);
        if (Prepare(document, request.Plan) is { } refused) return refused;
        var plan = Plan(document, request.Plan);
        using var result = await _client.ApplyAsync(document.Handle(), plan, ApplyOptions.Preview).ConfigureAwait(false);
        return new ApplyOutcome { Committed = false, Report = result.Report, Receipt = result.Receipt };
    }

    [LibraryOperation("apply", "Applies a plan to the open document in memory. All or nothing: a refused plan changes nothing. Call save to write the file.")]
    internal async Task<ApplyOutcome> Apply(PlanRequest request)
    {
        var document = Document(request.Handle);
        if (Prepare(document, request.Plan) is { } refused) return refused;
        var plan = Plan(document, request.Plan);
        using var result = await _client.CommitAsync(document.Handle(), plan).ConfigureAwait(false);
        if (!result.Committed)
            return new ApplyOutcome { Committed = false, Report = result.Report, Receipt = result.Receipt };

        document.Bytes = result.ToBytes();
        return new ApplyOutcome
        {
            Committed = true,
            Report = result.Report,
            Receipt = result.Receipt,
            Sha256 = Sha256(document.Bytes)
        };
    }

    [LibraryOperation("calculate", "Apply an Excel plan (possibly empty) and calculate supported formulas in memory. Inspect calculation for skipped cells and errors before saving.")]
    internal async Task<ApplyOutcome> Calculate(PlanRequest request)
    {
        var document = Document(request.Handle);
        if (document.Format != DocFormat.Excel)
            throw new ArgumentException("Only Excel workbooks support formula calculation.");
        if (Prepare(document, request.Plan) is { } refused) return refused;
        using var result = await _client.ApplyAsync(document.Handle(), Plan(document, request.Plan),
            new ApplyOptions { DryRun = false, CalculateFormulas = true }).ConfigureAwait(false);
        if (!result.Committed || result.Report.Calculation is null)
            return new ApplyOutcome { Committed = false, Report = result.Report, Receipt = result.Receipt };

        document.Bytes = result.ToBytes();
        return new ApplyOutcome
        {
            Committed = true,
            Report = result.Report,
            Receipt = result.Receipt,
            Sha256 = Sha256(document.Bytes)
        };
    }

    [LibraryOperation("save", "Writes the document to its own path, or to a new path. Refuses to overwrite a file changed since it was opened, or an existing destination unless overwrite is set.")]
    internal SaveResult Save(SaveRequest request)
    {
        var document = Document(request.Handle);
        var target = request.Path is null ? document.Path : Path.GetFullPath(request.Path);
        if (target is null)
            throw new ArgumentException("This document was opened from bytes, so it has no path of its own. Pass a path to save it.");
        RequireExtension(target, document.Format);

        var inPlace = document.Path is not null && SamePath(target, document.Path);
        string? previous = File.Exists(target) ? HashFile(target) : null;

        if (inPlace)
        {
            if (previous is null)
                throw new BridgeException(ToolErrorCodes.NotFound,
                    $"{target} no longer exists. Save to a new path, or restore the file and open it again.");
            if (!string.Equals(previous, document.DiskSha256, StringComparison.Ordinal))
                throw new BridgeException(ToolErrorCodes.VersionConflict,
                    $"{target} changed on disk after it was opened, so saving would overwrite someone else's changes. Nothing was written. Open it again and re-apply the edits, or save to a new path.",
                    new JsonObject { ["path"] = target, ["openedSha256"] = document.DiskSha256, ["currentSha256"] = previous });
        }
        else if (previous is not null && !request.Overwrite)
        {
            throw new BridgeException(ToolErrorCodes.AlreadyExists,
                $"{target} already exists. Nothing was written. Choose another path, or pass overwrite to replace it.",
                new JsonObject { ["path"] = target, ["currentSha256"] = previous });
        }

        // A filled template saved as a .docx must be a document inside too, or Word refuses
        // the file; a document saved as a template likewise becomes one.
        document.Bytes = TypedFor(target, document.Format, document.Bytes);
        var written = WriteFile(target, document.Bytes, previous, request.Handle);
        document.Path = target;
        document.DiskSha256 = written.Sha256;
        return written;
    }

    [LibraryOperation("toBytes", "Returns the document's current bytes as base64.")]
    internal ContentResult ToBytes(HandleRequest request)
    {
        var document = Document(request.Handle);
        return new ContentResult
        {
            ContentBase64 = Convert.ToBase64String(document.Bytes),
            Sha256 = Sha256(document.Bytes),
            Size = document.Bytes.LongLength
        };
    }

    // ── Workflows ──────────────────────────────────────────────────────

    [LibraryOperation("refresh", "Updates a Word report or PowerPoint deck in memory from the cells its bindings name in a workbook. A binding that cannot be read changes nothing.")]
    internal async Task<RefreshResult> Refresh(RefreshRequest request)
    {
        var document = Document(request.Handle);
        var (workbook, _, _) = Read(request.Workbook, nameof(request.Workbook));
        var refresh = _client.PlanDataRefresh(document.Bytes, workbook);
        if (!refresh.IsComplete || refresh.Plan.Operations.Count == 0)
            return new RefreshResult { Committed = false, Bindings = refresh.Bindings };

        using var result = await _client.CommitAsync(document.Handle(), refresh.Plan).ConfigureAwait(false);
        if (result.Committed) document.Bytes = result.ToBytes();
        return new RefreshResult
        {
            Committed = result.Committed,
            Bindings = refresh.Bindings,
            Report = result.Report,
            Receipt = result.Receipt
        };
    }

    [LibraryOperation("compare", "Compares two Word documents and returns their differences, with a tracked plan that turns the original into the revised one when the comparison is complete.")]
    internal DocumentComparisonResult Compare(CompareRequest request)
    {
        var (original, _, _) = Read(request.Original, nameof(request.Original));
        var (revised, _, _) = Read(request.Revised, nameof(request.Revised));
        return _client.CompareDocuments(original, revised, request.Options);
    }

    [LibraryOperation("templateDiscover", "Lists the slots, repeating rows and media slots a template offers. Writes nothing.")]
    internal async Task<TemplateDiscoveryResult> TemplateDiscover(TemplateRequest request)
    {
        var (store, reference) = Stage(request.Template);
        return await ClientFor(store).DiscoverTemplateAsync(reference).ConfigureAwait(false);
    }

    [LibraryOperation("templatePreview", "Validates every item of a template batch and returns a token binding the review to the exact template and batch. Writes nothing.")]
    internal async Task<TemplateBatchPreview> TemplatePreview(TemplateBatchPreviewRequest request)
    {
        var (store, reference) = Stage(request.Template);
        return await ClientFor(store).PreviewTemplateBatchAsync(reference, request.Batch).ConfigureAwait(false);
    }

    [LibraryOperation("templatePopulate", "Fills a template once per batch item and writes each output into a folder. All or nothing: if any item is invalid the whole batch is refused and nothing is written.")]
    internal async Task<TemplatePopulateResult> TemplatePopulate(TemplatePopulateRequest request)
    {
        var folder = Path.GetFullPath(request.OutputFolder);
        if (!Directory.Exists(folder))
            throw new BridgeException(ToolErrorCodes.NotFound, $"The output folder {folder} does not exist.");

        // Every destination is checked before the engine runs, so a clash refuses the batch
        // before any output exists rather than after some have been written.
        var destinations = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var item in request.Batch.Items)
        {
            if (string.IsNullOrWhiteSpace(item.OutputName) || item.OutputName != Path.GetFileName(item.OutputName))
                throw new ArgumentException($"outputName '{item.OutputName}' must be a file name, not a path; the folder is outputFolder.");
            var destination = Path.Combine(folder, item.OutputName);
            if (File.Exists(destination) && !request.Overwrite)
                throw new BridgeException(ToolErrorCodes.AlreadyExists,
                    $"{destination} already exists. Nothing was written. Choose other output names, or pass overwrite.",
                    new JsonObject { ["path"] = destination });
            destinations[item.OutputName] = destination;
        }

        var (store, reference) = Stage(request.Template);
        var client = ClientFor(store);

        // All or nothing. The engine refuses a batch with batch-level problems before any
        // output exists, but writes the valid items of a batch whose other items fail. A
        // library caller gets the stricter rule: one invalid item refuses the whole batch,
        // nothing is written, and the caller resubmits the jobs that were valid.
        var preview = await client.PreviewTemplateBatchAsync(reference, request.Batch).ConfigureAwait(false);
        if (!preview.IsValid)
        {
            return new TemplatePopulateResult
            {
                Committed = false,
                Diagnostics = preview.Diagnostics,
                Items = preview.Items.Select(item => new TemplateOutput
                {
                    OutputName = item.OutputName,
                    Outcome = item.IsValid ? TemplateItemOutcome.Skipped : TemplateItemOutcome.Failed,
                    Diagnostics = item.Diagnostics
                }).ToArray()
            };
        }

        var batch = await client
            .PopulateTemplateBatchAsync(reference, request.Batch, request.Token)
            .ConfigureAwait(false);

        var items = new List<TemplateOutput>();
        foreach (var item in batch.Items)
        {
            if (item is not { Committed: true, Document: { } produced })
            {
                items.Add(new TemplateOutput
                {
                    OutputName = item.OutputName,
                    Outcome = item.Outcome,
                    Report = item.Report,
                    Diagnostics = item.Diagnostics
                });
                continue;
            }

            var destination = destinations[item.OutputName];
            var previous = File.Exists(destination) ? HashFile(destination) : null;
            var written = WriteFile(destination, store.Read(produced.ItemId), previous, handle: null);
            items.Add(new TemplateOutput
            {
                OutputName = item.OutputName,
                Outcome = item.Outcome,
                Path = written.Path,
                Sha256 = written.Sha256,
                Report = item.Report,
                Receipt = item.Receipt,
                Diagnostics = item.Diagnostics
            });
        }

        return new TemplatePopulateResult { Committed = batch.Committed, Items = items };
    }

    [LibraryOperation("mergePreview", "Previews joining Word documents in order into one, and returns a hash-bound merge plan. Writes nothing.")]
    internal DocumentMergePreview MergePreview(MergePreviewRequest request)
    {
        var sources = request.Sources.Select((source, index) => Read(source, $"sources[{index}]").Bytes).ToArray();
        return _client.PreviewMerge(sources, request.Options);
    }

    [LibraryOperation("merge", "Joins Word documents in the order the merge plan was previewed with, and writes the result. Refused if any source changed since the preview.")]
    internal SaveResult Merge(MergeRequest request)
    {
        var target = Path.GetFullPath(request.OutputPath);
        RequireExtension(target, DocFormat.Word);
        var previous = File.Exists(target) ? HashFile(target) : null;
        if (previous is not null && !request.Overwrite)
            throw new BridgeException(ToolErrorCodes.AlreadyExists,
                $"{target} already exists. Nothing was written. Choose another path, or pass overwrite to replace it.",
                new JsonObject { ["path"] = target });

        var sources = request.Sources.Select((source, index) => Read(source, $"sources[{index}]").Bytes).ToArray();
        var merged = _client.CommitMerge(request.Plan, sources);
        if (!merged.Committed || merged.Content is null)
        {
            throw new BridgeException(
                merged.Diagnostics.FirstOrDefault()?.Code ?? ToolErrorCodes.InvalidArgument,
                "The merge was refused and nothing was written: " +
                string.Join("; ", merged.Diagnostics.Select(diagnostic => diagnostic.Message)),
                JsonSerializer.SerializeToNode(merged.Diagnostics, BridgeJson.Write));
        }

        return WriteFile(target, merged.Content, previous, handle: null);
    }

    // ── Plans ──────────────────────────────────────────────────────────

    /// <summary>
    /// Binds <c>find</c> targets against the open bytes and fills in the document's change
    /// mode and author. Returns a refusal when a target cannot be bound.
    /// </summary>
    private ApplyOutcome? Prepare(OpenDocument document, JsonObject plan)
    {
        var hadOperations = plan["operations"] is JsonArray { Count: > 0 };
        var failures = new FindTargetResolver(_client).Resolve(document.Bytes, document.Name, plan);
        if (failures.Count > 0)
            return Refused(failures.Select(failure => new ValidationError(failure.Code, failure.Message, target: null)));
        if (hadOperations && plan["operations"] is JsonArray { Count: 0 })
            return Refused(new[] { new ValidationError(ValidationErrorCodes.AnchorNotFound, "No operation's text matched the document, so there is nothing to change.", target: null) });
        return null;
    }

    private static DocumentPlan Plan(OpenDocument document, JsonObject plan)
    {
        // A deck has no revision markup, so its only workable default is a direct edit. A
        // Word document follows the document's track-changes switch. An operation that
        // states its own mode keeps it, and a tracked edit on a deck is still refused.
        var tracked = document.TrackChanges && document.Format != DocFormat.PowerPoint;
        if (!tracked && plan["operations"] is JsonArray operations)
        {
            foreach (var node in operations)
            {
                if (node is not JsonObject operation || operation.ContainsKey("mode")) continue;
                if (operation["op"]?.GetValue<string>() is { } verb && TrackedVerbs.Contains(verb))
                    operation["mode"] = nameof(ChangeMode.Direct);
            }
        }

        if (document.Author is not null && !plan.ContainsKey("revision"))
            plan["revision"] = new JsonObject { ["author"] = document.Author };

        var parsed = plan.Deserialize<DocumentPlan>(OfficeAgentTools.PlanJson)
            ?? throw new JsonException("The plan did not deserialize to a document plan.");
        if (parsed.Operations is null)
            throw new JsonException("Plan \"operations\" was null; supply an array of operation objects.");
        return parsed;
    }

    private static ApplyOutcome Refused(IEnumerable<ValidationError> errors) => new()
    {
        Committed = false,
        Report = new ChangeReport { IsValid = false, Errors = errors.ToArray() }
    };

    // ── Files ──────────────────────────────────────────────────────────

    /// <summary>
    /// Writes bytes beside the destination and renames them into place, telling the client
    /// first what it is about to write. A client that loses the reply after that notice knows
    /// the outcome is uncertain and has the hashes to settle it.
    /// </summary>
    private SaveResult WriteFile(string target, byte[] bytes, string? previous, string? handle)
    {
        var expected = Sha256(bytes);
        Fault("before-notice");
        _writer.Notify("writing", new WritingNotice
        {
            Handle = handle,
            Path = target,
            ExpectedSha256 = expected,
            PreviousSha256 = previous
        });
        Fault("after-notice");

        var directory = Path.GetDirectoryName(target)
            ?? throw new ArgumentException($"{target} has no folder.");
        if (!Directory.Exists(directory))
            throw new BridgeException(ToolErrorCodes.NotFound, $"The folder {directory} does not exist.");

        var temporary = Path.Combine(directory, $".~officeagent-{Guid.NewGuid():N}.tmp");
        try
        {
            using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                stream.Write(bytes, 0, bytes.Length);
                stream.Flush(flushToDisk: true);
            }

            // The last look before the rename: a destination that changed during this call
            // keeps its new content.
            var current = File.Exists(target) ? HashFile(target) : null;
            if (!string.Equals(current, previous, StringComparison.Ordinal))
                throw new BridgeException(ToolErrorCodes.VersionConflict,
                    $"{target} changed while it was being saved. Nothing was written.",
                    new JsonObject { ["path"] = target, ["currentSha256"] = current });

            File.Move(temporary, target, overwrite: true);
        }
        finally
        {
            if (File.Exists(temporary)) File.Delete(temporary);
        }

        Fault("after-write");
        return new SaveResult
        {
            Path = target,
            Sha256 = expected,
            PreviousSha256 = previous,
            Size = bytes.LongLength,
            WriteOutcome = "committed"
        };
    }

    private void Fault(string point)
    {
        if (!string.Equals(_fault, point, StringComparison.Ordinal)) return;
        Console.Error.WriteLine($"{FaultVariable}={point}: stopping the engine for a test.");
        Environment.Exit(FaultExitCode);
    }

    private (byte[] Bytes, string? Path, string Name) Read(DocumentSource? source, string what)
    {
        if (source is null) throw new ArgumentException($"{what} is required.");
        var given = (source.Path is not null ? 1 : 0) + (source.ContentBase64 is not null ? 1 : 0) + (source.Handle is not null ? 1 : 0);
        if (given != 1)
            throw new ArgumentException($"{what} takes exactly one of path, contentBase64 or handle.");

        if (source.Handle is not null)
        {
            var open = Document(source.Handle);
            return (open.Bytes, open.Path, open.Name);
        }

        if (source.Path is not null)
        {
            var path = Path.GetFullPath(source.Path);
            if (!File.Exists(path))
                throw new BridgeException(ToolErrorCodes.NotFound, $"{path} does not exist.");
            if (!Extensions.Values.Any(list => list.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase)))
                throw new BridgeException(BridgeErrorCodes.UnsupportedFile,
                    $"{Path.GetFileName(path)} is not a Word, PowerPoint or Excel file (.docx, .dotx, .pptx, .potx, .xlsx, .xltx).");
            return (File.ReadAllBytes(path), path, source.Name ?? Path.GetFileName(path));
        }

        byte[] bytes;
        try
        {
            bytes = Convert.FromBase64String(source.ContentBase64!);
        }
        catch (FormatException)
        {
            throw new ArgumentException($"{what}.contentBase64 is not valid base64.");
        }
        return (bytes, null, source.Name ?? "document");
    }

    private DocFormat ReadFormat(byte[] bytes, string name)
    {
        try
        {
            return _client.Inspect(
                new StreamHandle(new MemoryStream(bytes, writable: false), name),
                new InspectOptions { Fidelity = Fidelity.Outline }).Format;
        }
        catch (Exception ex) when (ex is not OperationCanceledException and not OutOfMemoryException
                                       and not OpenXmlIngestionLimitException and not EncryptedDocumentException
                                       and not MacroEnabledDocumentException and not OpenXmlPackageRejectedException)
        {
            throw new BridgeException(BridgeErrorCodes.UnsupportedFile,
                $"{name} is not a readable .docx, .pptx or .xlsx package: {ex.Message}");
        }
    }

    private static void RequireExtension(string path, DocFormat format)
    {
        if (Extensions.TryGetValue(format, out var allowed) &&
            !allowed.Contains(Path.GetExtension(path), StringComparer.OrdinalIgnoreCase))
        {
            throw new ArgumentException(
                $"{Path.GetFileName(path)} must end in {string.Join(" or ", allowed)}, the extension of a {format} document.");
        }
    }

    /// <summary>
    /// The bytes with the package type the extension of <paramref name="path"/> names: a
    /// template or a document. Unchanged when it already matches.
    /// </summary>
    internal static byte[] TypedFor(string path, DocFormat format, byte[] bytes)
    {
        var template = Path.GetExtension(path).ToLowerInvariant() is ".dotx" or ".potx" or ".xltx";
        using var stream = new MemoryStream();
        stream.Write(bytes, 0, bytes.Length);
        stream.Position = 0;
        var changed = false;
        switch (format)
        {
            case DocFormat.Word:
                using (var word = DocumentFormat.OpenXml.Packaging.WordprocessingDocument.Open(stream, true))
                {
                    var wanted = template
                        ? DocumentFormat.OpenXml.WordprocessingDocumentType.Template
                        : DocumentFormat.OpenXml.WordprocessingDocumentType.Document;
                    if (word.DocumentType != wanted) { word.ChangeDocumentType(wanted); changed = true; }
                }
                break;
            case DocFormat.PowerPoint:
                using (var deck = DocumentFormat.OpenXml.Packaging.PresentationDocument.Open(stream, true))
                {
                    var wanted = template
                        ? DocumentFormat.OpenXml.PresentationDocumentType.Template
                        : DocumentFormat.OpenXml.PresentationDocumentType.Presentation;
                    if (deck.DocumentType != wanted) { deck.ChangeDocumentType(wanted); changed = true; }
                }
                break;
            case DocFormat.Excel:
                using (var book = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(stream, true))
                {
                    var wanted = template
                        ? DocumentFormat.OpenXml.SpreadsheetDocumentType.Template
                        : DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook;
                    if (book.DocumentType != wanted) { book.ChangeDocumentType(wanted); changed = true; }
                }
                break;
        }
        return changed ? stream.ToArray() : bytes;
    }

    private static bool SamePath(string left, string right) =>
        string.Equals(Path.GetFullPath(left), Path.GetFullPath(right),
            OperatingSystem.IsWindows() || OperatingSystem.IsMacOS()
                ? StringComparison.OrdinalIgnoreCase
                : StringComparison.Ordinal);

    // ── Templates ──────────────────────────────────────────────────────

    /// <summary>Puts a template into a fresh in-memory store, so workflows that address storage can run on it.</summary>
    private (MemoryDocumentProvider Store, DocumentReference Reference) Stage(DocumentSource template)
    {
        var (bytes, _, name) = Read(template, "template");
        var store = new MemoryDocumentProvider("bridge", new MemoryDocumentProviderOptions
        {
            AllowedExtensions = Extensions.Values.SelectMany(list => list).ToList(),
            MaximumBytes = Math.Max(bytes.LongLength, 25L * 1024 * 1024),
            MaximumTotalBytes = long.MaxValue,
            DefaultChangeMode = ChangeMode.Direct
        });
        return (store, store.Add(name, bytes));
    }

    /// <summary>
    /// The bytes of a new document named <paramref name="name"/>: blank, or a copy of the
    /// template at <paramref name="templatePath"/> made an ordinary document, with every check a
    /// template gets. For the command line's <c>create</c>; not an operation of the contract.
    /// </summary>
    internal async Task<byte[]> NewDocumentAsync(string name, string? templatePath)
    {
        if (templatePath is null) return _client.CreateBlank(name);

        var (store, template) = Stage(new DocumentSource { Path = templatePath });
        var created = await ClientFor(store).CreateFromTemplateAsync(store.ConnectionId, name, template).ConfigureAwait(false);
        using var content = await store.OpenReadAsync(created.Document!).ConfigureAwait(false);
        using var copy = new MemoryStream();
        await content.Stream.CopyToAsync(copy).ConfigureAwait(false);
        return copy.ToArray();
    }

    private static OfficeAgentClient ClientFor(MemoryDocumentProvider store) =>
        new(new DocumentProviderRegistry(new IDocumentProvider[] { store }),
            new WordModule(), new PowerPointModule(), new ExcelModule());

    // ── State ──────────────────────────────────────────────────────────

    private OpenDocument Document(string handle) =>
        _documents.TryGetValue(handle, out var document)
            ? document
            : throw new BridgeException(BridgeErrorCodes.UnknownHandle,
                $"'{handle}' is not an open document. It was closed, or never opened in this engine process.");

    private static string Sha256(byte[] bytes) => Convert.ToHexStringLower(SHA256.HashData(bytes));

    private static string HashFile(string path)
    {
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
        return Convert.ToHexStringLower(SHA256.HashData(stream));
    }

    internal static string EngineVersion { get; } = ReadEngineVersion();

    private static string ReadEngineVersion()
    {
        var informational = typeof(BridgeOperations).Assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion ?? "0.0.0";
        var plus = informational.IndexOf('+');
        return plus < 0 ? informational : informational[..plus];
    }

    private sealed class OpenDocument
    {
        public required byte[] Bytes { get; set; }
        public string? Path { get; set; }
        public required string Name { get; init; }
        public DocFormat Format { get; init; }
        public string? DiskSha256 { get; set; }
        public bool TrackChanges { get; init; }
        public string? Author { get; init; }

        public StreamHandle Handle() => new(new MemoryStream(Bytes, writable: false), Name);
    }
}
