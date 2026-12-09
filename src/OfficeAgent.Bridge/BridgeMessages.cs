using System.Text.Json.Nodes;
using OfficeAgent.Abstractions;
using DocFormat = OfficeAgent.Abstractions.DocumentFormat;

namespace OfficeAgent.Bridge;

// Requests and results of the library contract. Their JSON Schema is generated from these
// classes (docs/library-contract.json); a renamed or retyped member is a contract change.

/// <summary>Where a document comes from: exactly one of a local path, base64 bytes, or an open handle.</summary>
internal sealed class DocumentSource
{
    public string? Path { get; init; }
    public string? ContentBase64 { get; init; }
    public string? Handle { get; init; }
    /// <summary>A display name for bytes; defaults to the file name.</summary>
    public string? Name { get; init; }
}

internal sealed class HelloRequest
{
    public string? Client { get; init; }
    public string? ClientVersion { get; init; }
}

internal sealed class HelloResult
{
    public required string EngineVersion { get; init; }
    public required string ContractVersion { get; init; }
    public required string ContractSha256 { get; init; }
    public required string Platform { get; init; }
    public required IReadOnlyList<string> Formats { get; init; }
}

internal sealed class OpenRequest
{
    public required DocumentSource Source { get; init; }
    /// <summary>Word edits are tracked changes when true. Decks are always edited directly.</summary>
    public bool TrackChanges { get; init; }
    /// <summary>The author of tracked changes and comments. Default "OfficeAgent".</summary>
    public string? Author { get; init; }
}

internal sealed class OpenResult
{
    public required string Handle { get; init; }
    public required string Name { get; init; }
    public string? Path { get; init; }
    public DocFormat Format { get; init; }
    public required string Sha256 { get; init; }
    public long Size { get; init; }
}

internal sealed class HandleRequest
{
    public required string Handle { get; init; }
}

internal sealed class CloseResult
{
    public bool Closed { get; init; }
}

internal sealed class InspectRequest
{
    public required string Handle { get; init; }
    public InspectOptions? Options { get; init; }
}

internal sealed class FindRequest
{
    public required string Handle { get; init; }
    public required FindQuery Query { get; init; }
}

internal sealed class FindResult
{
    public required IReadOnlyList<FindHit> Hits { get; init; }
}

internal sealed class PlanRequest
{
    public required string Handle { get; init; }
    /// <summary>A document plan, as in docs/wire-contract.md. Operations may use find targets.</summary>
    public required JsonObject Plan { get; init; }
}

internal sealed class ApplyOutcome
{
    public bool Committed { get; init; }
    public required ChangeReport Report { get; init; }
    public ApplyReceipt? Receipt { get; init; }
    /// <summary>The SHA-256 of the document's bytes after a committed apply.</summary>
    public string? Sha256 { get; init; }
}

internal sealed class SaveRequest
{
    public required string Handle { get; init; }
    /// <summary>Where to write. Leave out to save over the file the document was opened from.</summary>
    public string? Path { get; init; }
    /// <summary>Replace an existing file at a new path. An in-place save never needs it.</summary>
    public bool Overwrite { get; init; }
}

internal sealed class SaveResult
{
    public required string Path { get; init; }
    public required string Sha256 { get; init; }
    public string? PreviousSha256 { get; init; }
    public long Size { get; init; }
    /// <summary>Always "committed" in a result; any other outcome arrives as an error.</summary>
    public required string WriteOutcome { get; init; }
}

/// <summary>Sent just before a file is written, so a client that loses the reply can settle the outcome.</summary>
internal sealed class WritingNotice
{
    public string? Handle { get; init; }
    public required string Path { get; init; }
    public required string ExpectedSha256 { get; init; }
    /// <summary>The destination's SHA-256 before the write, or null when it did not exist.</summary>
    public string? PreviousSha256 { get; init; }
}

internal sealed class ContentResult
{
    public required string ContentBase64 { get; init; }
    public required string Sha256 { get; init; }
    public long Size { get; init; }
}

internal sealed class RefreshRequest
{
    public required string Handle { get; init; }
    public required DocumentSource Workbook { get; init; }
}

internal sealed class RefreshResult
{
    public bool Committed { get; init; }
    public required IReadOnlyList<DataRefreshBinding> Bindings { get; init; }
    public ChangeReport? Report { get; init; }
    public ApplyReceipt? Receipt { get; init; }
}

internal sealed class CompareRequest
{
    public required DocumentSource Original { get; init; }
    public required DocumentSource Revised { get; init; }
    public DocumentComparisonOptions? Options { get; init; }
}

internal sealed class TemplateRequest
{
    public required DocumentSource Template { get; init; }
}

internal sealed class TemplateBatchPreviewRequest
{
    public required DocumentSource Template { get; init; }
    public required TemplateBatchRequest Batch { get; init; }
}

internal sealed class TemplatePopulateRequest
{
    public required DocumentSource Template { get; init; }
    public required TemplateBatchRequest Batch { get; init; }
    /// <summary>The token from templatePreview; the commit is refused if the template or batch changed since.</summary>
    public TemplateBatchToken? Token { get; init; }
    public required string OutputFolder { get; init; }
    public bool Overwrite { get; init; }
}

internal sealed class TemplateOutput
{
    public required string OutputName { get; init; }
    public TemplateItemOutcome Outcome { get; init; }
    public string? Path { get; init; }
    public string? Sha256 { get; init; }
    public ChangeReport? Report { get; init; }
    public ApplyReceipt? Receipt { get; init; }
    public IReadOnlyList<WorkflowDiagnostic> Diagnostics { get; init; } = Array.Empty<WorkflowDiagnostic>();
}

internal sealed class TemplatePopulateResult
{
    public bool Committed { get; init; }
    public required IReadOnlyList<TemplateOutput> Items { get; init; }
    /// <summary>Batch-level problems, such as a duplicate output name.</summary>
    public IReadOnlyList<WorkflowDiagnostic> Diagnostics { get; init; } = Array.Empty<WorkflowDiagnostic>();
}

internal sealed class MergePreviewRequest
{
    public required IReadOnlyList<DocumentSource> Sources { get; init; }
    public DocumentMergeOptions? Options { get; init; }
}

internal sealed class MergeRequest
{
    public required DocumentMergePlan Plan { get; init; }
    public required IReadOnlyList<DocumentSource> Sources { get; init; }
    public required string OutputPath { get; init; }
    public bool Overwrite { get; init; }
}
