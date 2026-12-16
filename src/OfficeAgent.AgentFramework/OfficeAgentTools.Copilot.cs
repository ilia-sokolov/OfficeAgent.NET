using System.ComponentModel;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Extensions.AI;
using OfficeAgent.Abstractions;
using OfficeAgent.Core;
using OfficeAgent.Core.DocumentProviders;

namespace OfficeAgent.AgentFramework;

/// <summary>Which set of tools <see cref="OfficeAgentTools.AsAIFunctions(OfficeAgentToolsOptions)"/> returns.</summary>
public enum OfficeAgentToolProfile
{
    /// <summary>Every tool, with plans: the surface a coding agent or a capable chat client uses.</summary>
    Full,

    /// <summary>
    /// A short list of job-shaped tools with flat arguments and short results, for Microsoft
    /// Copilot Studio, Microsoft 365 Copilot and other clients that choose among few tools and
    /// cannot write plans: list and find files, read, revise, review, fill a template, build a
    /// deck, update a workbook, and save an attachment.
    /// </summary>
    Copilot,

    /// <summary>
    /// The plan tools an agent needs to open, read and edit documents it is given by name:
    /// <c>open_document</c>, <c>find_in_document</c>, <c>preview_plan</c>, <c>apply_plan</c>,
    /// <c>edit_document</c>, <c>list_documents</c> and <c>get_guide</c>, with guidance on demand.
    /// Needs <see cref="OfficeAgentToolsOptions.AllowRegistration"/>. Pair it with
    /// <see cref="OfficeAgentTools.CorePromptGuidance"/> and <see cref="OfficeAgentTools.EditPromptGuidance"/>.
    /// </summary>
    Edit
}

/// <summary>One edit <c>revise_document</c> makes: text to find, and what to do there.</summary>
public sealed class RevisionRequest
{
    /// <summary>Gets the exact text to find; it must occur once in the document.</summary>
    [Description("The exact text to find. It must occur once; add surrounding words if it occurs more often.")]
    public string Find { get; init; } = string.Empty;

    /// <summary>Gets the text to put in its place, or empty to leave the text as it is.</summary>
    [Description("The text to put in its place. Empty leaves the text as it is.")]
    public string ReplaceWith { get; init; } = string.Empty;

    /// <summary>Gets a comment to attach to the text, or empty for none.</summary>
    [Description("A comment to attach to the text. Empty for none.")]
    public string Comment { get; init; } = string.Empty;
}

/// <summary>One field value <c>fill_template</c> writes.</summary>
public sealed class FieldValue
{
    /// <summary>Gets the field's name, as <c>read_document</c> lists it under fields.</summary>
    [Description("The field's name, as read_document lists it under fields.")]
    public string Field { get; init; } = string.Empty;

    /// <summary>Gets the value to write.</summary>
    [Description("The value to write.")]
    public string Value { get; init; } = string.Empty;
}

/// <summary>One slide <c>build_deck</c> adds.</summary>
public sealed class SlideContent
{
    /// <summary>Gets the slide's title.</summary>
    [Description("The slide's title.")]
    public string Title { get; init; } = string.Empty;

    /// <summary>Gets the bullet points, one per line.</summary>
    [Description("The bullet points, one per line. Empty for a title-only slide.")]
    public string Bullets { get; init; } = string.Empty;

    /// <summary>Gets the speaker notes.</summary>
    [Description("Speaker notes. Empty for none.")]
    public string Notes { get; init; } = string.Empty;

    /// <summary>Gets the layout name, or empty to choose one from the content.</summary>
    [Description("A layout: title, titleAndContent, sectionHeader, titleOnly, or a layout the template names. Empty to choose from the content.")]
    public string Layout { get; init; } = string.Empty;
}

/// <summary>One cell <c>update_workbook</c> writes.</summary>
public sealed class CellValue
{
    /// <summary>Gets the sheet's name.</summary>
    [Description("The sheet's name, such as Sheet1.")]
    public string Sheet { get; init; } = string.Empty;

    /// <summary>Gets the cell address.</summary>
    [Description("The cell address, such as B2.")]
    public string Cell { get; init; } = string.Empty;

    /// <summary>Gets the value; one that starts with '=' is written as a formula.</summary>
    [Description("The value. One that starts with = is written as a formula, such as =SUM(B2:B8).")]
    public string Value { get; init; } = string.Empty;
}

public sealed partial class OfficeAgentTools
{
    /// <summary>The largest attachment <c>save_attachment</c> takes, decoded.</summary>
    public const int MaximumAttachmentBytes = 16 * 1024 * 1024;

    /// <summary>The most changes a Copilot-profile result lists; the rest are counted.</summary>
    internal const int MaximumListedChanges = 25;

    /// <summary>
    /// The most changes a review lists one by one, each with its excerpt, a checkbox and the
    /// fields the person can edit. A larger review is shown as a list, applied whole.
    /// </summary>
    internal const int MaximumReviewItems = 50;

    /// <summary>The most characters of a changed paragraph a review excerpt shows.</summary>
    internal const int MaximumExcerptCharacters = 600;

    /// <summary>The most characters of the paragraph before or after a change that an excerpt shows.</summary>
    internal const int MaximumContextCharacters = 240;

    /// <summary>The most characters of document text <c>read_document</c> returns.</summary>
    internal const int MaximumReadCharacters = 40_000;

    /// <summary>
    /// The instructions a Copilot-profile host gives its agent: short, because Copilot Studio
    /// and Microsoft 365 Copilot cap and summarise long instructions.
    /// </summary>
    public const string CopilotPromptGuidance = """
        You edit the user's existing Word, PowerPoint and Excel files and make new ones from the company's templates.
        - Find a file with list_documents or a template with find_templates, unless the user gave you a link. A link from SharePoint, OneDrive or Teams works as source.
        - read_document before you change a file you have not seen, so you quote its text exactly.
        - revise_document changes wording and adds comments, as tracked changes by default. Quote the text to change exactly as it appears.
        - fill_template makes a new document from a template; read the template first for its fields.
        - build_deck makes a presentation, from a template when there is one.
        - update_workbook writes cells; review_document lists tracked changes and comments.
        - save_attachment stores a file the user attached so the other tools can open it.
        - Every result has summary and link. Show the summary and give the user the link. If done is false, tell the user what errors says; nothing was saved.
        """;

    /// <summary>
    /// The line a Copilot-profile host adds to <see cref="CopilotPromptGuidance"/> when
    /// <see cref="OfficeAgentToolsOptions.ReviewBeforeSave"/> is on.
    /// </summary>
    public const string CopilotReviewPromptGuidance = """

        - revise_document and update_workbook save nothing: their result (saved false) shows the user the changes with Apply and Discard, and only Apply saves. Tell the user to review them; do not call the tool again to save.
        """;

    private AIFunction[] CopilotFunctions(AIJsonSchemaCreateOptions schema, OfficeAgentToolsOptions options)
    {
        var functions = new List<AIFunction>();
        if (!options.AllowConnectionAddressing) return functions.ToArray();

        if (options.AllowRegistration)
        {
            functions.Add(AIFunctionFactory.Create(CopilotListDocuments, CopilotOpts(schema,
                "list_documents",
                "List files in a connection to find the one the user means. folder is a folder in the connection, empty for its top; " +
                "nameContains keeps names containing it. Returns items with source, name, folder and link; pass source to the other tools.")));
            functions.Add(AIFunctionFactory.Create(CopilotFindTemplates, CopilotOpts(schema,
                "find_templates",
                "Find the company's templates. format is word, powerpoint, excel, or empty for all; nameContains keeps names containing it. " +
                "Returns templates with connectionId, source and name; pass them to fill_template or build_deck.")));
            functions.Add(AIFunctionFactory.Create(ReadDocument, CopilotOpts(schema,
                "read_document",
                "Read a Word, PowerPoint or Excel file. source is a link to the file or a source from list_documents. " +
                "Returns its text, the fields a template can fill, its sheets, and a link.")));
            functions.Add(options.ReviewBeforeSave
                ? AIFunctionFactory.Create(ReviewRevision, CopilotOpts(schema,
                    "revise_document",
                    "Propose wording changes and comments in a Word or PowerPoint file for the user to review. Each change finds exact text, then replaces it, comments on it, or both. " +
                    "tracked=true (the default) makes each change a tracked change. Nothing is saved now: the user sees the changes with Apply and Discard, and only Apply saves " +
                    "(saveAsCopy=true makes Apply keep the original and save a new copy). Returns summary, link and the changes, with saved false."))
                : AIFunctionFactory.Create(ReviseDocument, CopilotOpts(schema,
                    "revise_document",
                    "Change wording and add comments in a Word or PowerPoint file. Each change finds exact text, then replaces it, comments on it, or both. " +
                    "tracked=true (the default) shows each change as a tracked change a reviewer can accept or reject. saveAsCopy=true keeps the original and saves a new copy. " +
                    "Nothing is saved unless every change can be made. Returns summary, link and the changes.")));
            functions.Add(AIFunctionFactory.Create(ReviewDocument, CopilotOpts(schema,
                "review_document",
                "List the tracked changes and comments in a Word or PowerPoint file, with who made them. Changes nothing. Returns summary, link and the items.")));
            functions.Add(options.ReviewBeforeSave
                ? AIFunctionFactory.Create(ReviewWorkbookUpdate, CopilotOpts(schema,
                    "update_workbook",
                    "Propose values or formulas for cells of an Excel workbook for the user to review. Each cell names its sheet, address and value; a value starting with = is a formula. " +
                    "Nothing is saved now: the user sees the changes with Apply and Discard, and only Apply saves (saveAsCopy=true makes Apply keep the original). " +
                    "Returns summary, link and the changes, with saved false."))
                : AIFunctionFactory.Create(UpdateWorkbook, CopilotOpts(schema,
                    "update_workbook",
                    "Write values or formulas into cells of an Excel workbook. Each cell names its sheet, address and value; a value starting with = is a formula. " +
                    "saveAsCopy=true keeps the original. Nothing is saved unless every cell can be written. Returns summary, link and the changes.")));
        }

        if (options.AllowCreation)
        {
            functions.Add(AIFunctionFactory.Create(FillTemplate, CopilotOpts(schema,
                "fill_template",
                "Make a new document from a template and fill its fields. templateConnectionId and templateSource name the template (from find_templates); " +
                "connectionId is where the new document goes; name is its file name, with the template's extension (.docx, .pptx or .xlsx). " +
                "Fields you leave out stay as the template has them and are listed in notFilled. Returns summary, link, filled, notFilled and unknownFields.")));
            functions.Add(AIFunctionFactory.Create(BuildDeck, CopilotOpts(schema,
                "build_deck",
                "Make a new PowerPoint presentation, one slide per entry in slides. Give templateSource (and templateConnectionId) to start from the company's template; " +
                "empty starts from a plain deck. name is the file name, ending .pptx. Returns summary and link.")));
            functions.Add(AIFunctionFactory.Create(SaveAttachment, CopilotOpts(schema,
                "save_attachment",
                $"Save a file the user attached (Word, PowerPoint or Excel, up to {MaximumAttachmentBytes / (1024 * 1024)} MB) into a connection so the other tools can open it. " +
                "contentBase64 is the file's content, base64. Returns source, name and link; pass source to read_document or revise_document.")));
        }

        return functions.ToArray();
    }

    /// <summary>
    /// The factory options for a Copilot-profile tool: those of the full profile, plus an array
    /// argument sent as JSON text is read as the array, as clients without nested schemas send it.
    /// </summary>
    private static AIFunctionFactoryOptions CopilotOpts(AIJsonSchemaCreateOptions schema, string name, string description)
    {
        var options = Opts(schema, name, description);
        var strings = options.ConfigureParameterBinding;
        options.ConfigureParameterBinding = parameter => parameter.ParameterType.IsArray
            ? new AIFunctionFactoryOptions.ParameterBindingOptions { BindParameter = BindArray }
            : strings!(parameter);
        return options;
    }

    private static object? BindArray(System.Reflection.ParameterInfo parameter, AIFunctionArguments arguments)
    {
        if (!arguments.TryGetValue(parameter.Name!, out var value) || value is null)
            return parameter.HasDefaultValue ? parameter.DefaultValue : Array.CreateInstance(parameter.ParameterType.GetElementType()!, 0);
        var json = value switch
        {
            string text => text,
            JsonElement { ValueKind: JsonValueKind.String } element => element.GetString() ?? "[]",
            JsonElement element => element.GetRawText(),
            JsonNode node when node.GetValueKind() == JsonValueKind.String => node.GetValue<string>(),
            JsonNode node => node.ToJsonString(),
            _ => JsonSerializer.Serialize(value)
        };
        return JsonSerializer.Deserialize(json, parameter.ParameterType, CopilotArguments)
            ?? Array.CreateInstance(parameter.ParameterType.GetElementType()!, 0);
    }

    private static readonly JsonSerializerOptions CopilotArguments = new(JsonSerializerDefaults.Web);

    // ── The tools ────────────────────────────────────────────────────────

    /// <summary>Lists documents in a connection, with the Copilot profile's short result.</summary>
    public async Task<string> CopilotListDocuments(
        string connectionId,
        string folder = "",
        string nameContains = "",
        CancellationToken cancellationToken = default)
    {
        var listed = Parse(await ListDocuments(connectionId, folder, nameContains, cancellationToken: cancellationToken).ConfigureAwait(false));
        if (listed["errors"] is JsonArray) return CopilotFailure(listed);
        var items = (listed["items"] as JsonArray ?? new JsonArray())
            .Select(item => new
            {
                source = (string?)item?["source"],
                name = (string?)item?["name"],
                folder = (string?)item?["folder"],
                link = (string?)item?["webUrl"]
            }).ToList();
        return JsonSerializer.Serialize(new
        {
            done = true,
            summary = items.Count == 0 ? "No files matched." : $"{items.Count} file{(items.Count == 1 ? "" : "s")} found.",
            connectionId,
            items,
            more = !string.IsNullOrEmpty((string?)listed["continuation"])
        }, Json);
    }

    /// <summary>Finds templates, with the Copilot profile's short result.</summary>
    public async Task<string> CopilotFindTemplates(
        string format = "",
        string nameContains = "",
        CancellationToken cancellationToken = default)
    {
        var found = Parse(await FindTemplates(format, nameContains, cancellationToken: cancellationToken).ConfigureAwait(false));
        if (found["errors"] is JsonArray) return CopilotFailure(found);
        var templates = (found["templates"] as JsonArray ?? new JsonArray())
            .Select(item => new
            {
                connectionId = (string?)item?["connectionId"],
                source = (string?)item?["source"],
                name = (string?)item?["name"],
                format = (string?)item?["format"]
            }).ToList();
        return JsonSerializer.Serialize(new
        {
            done = true,
            summary = templates.Count == 0 ? "No templates matched." : $"{templates.Count} template{(templates.Count == 1 ? "" : "s")} found.",
            templates
        }, Json);
    }

    /// <summary>Reads a document's text, fields and sheets.</summary>
    public Task<string> ReadDocument(
        string connectionId,
        string source,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or source", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
            var inspected = await _client.InspectAsync(
                connectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Content, MaximumCells = 200 }, cancellationToken)
                .ConfigureAwait(false);

            var text = new StringBuilder();
            var truncated = false;
            foreach (var paragraph in inspected.Paragraphs)
            {
                if (paragraph.Text.Length == 0) continue;
                if (text.Length + paragraph.Text.Length + 1 > MaximumReadCharacters)
                {
                    truncated = true;
                    break;
                }
                text.Append(paragraph.Text).Append('\n');
            }
            var sheetNames = inspected.Worksheets.ToDictionary(sheet => sheet.SheetId, sheet => sheet.Name);
            foreach (var cell in inspected.Cells)
            {
                var shown = cell.FormattedValue ?? cell.DisplayValue ?? cell.RawValue;
                if (string.IsNullOrEmpty(shown)) continue;
                var sheetName = sheetNames.TryGetValue(cell.Anchor.SheetId, out var known) ? known : cell.Anchor.SheetId.ToString(System.Globalization.CultureInfo.InvariantCulture);
                var line = $"{sheetName}!{cell.Anchor.Address}: {shown}";
                if (text.Length + line.Length + 1 > MaximumReadCharacters)
                {
                    truncated = true;
                    break;
                }
                text.Append(line).Append('\n');
            }

            var fields = inspected.StructuralAnchors
                .Where(anchor => anchor.Kind is "contentControl" or "shapeName" && anchor.Tag.Length > 0)
                .Select(anchor => anchor.Tag)
                .Distinct(StringComparer.Ordinal)
                .ToList();

            return JsonSerializer.Serialize(new
            {
                done = true,
                summary = $"Read {reference.Name}.",
                link = reference.WebUrl,
                connectionId = reference.ConnectionId,
                source,
                name = reference.Name,
                format = inspected.Format.ToString().ToLowerInvariant(),
                text = text.ToString(),
                truncated,
                fields,
                sheets = inspected.Worksheets.Select(sheet => sheet.Name).ToList(),
                comments = inspected.Nodes.Count(node => node.Kind == "comment"),
                trackedChanges = inspected.Nodes.Count(node => node.Kind == "revision")
            }, Json);
        });

    /// <summary>Changes wording and adds comments, as tracked changes by default.</summary>
    public Task<string> ReviseDocument(
        string connectionId,
        string source,
        RevisionRequest[] changes,
        bool tracked = true,
        bool saveAsCopy = false,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or source", () =>
        {
            var operations = RevisionOperations(changes, tracked);
            return CopilotSaveAsync("revise_document", connectionId, source, _ => Task.FromResult(operations),
                saveAsCopy, "Revised", cancellationToken);
        });

    /// <summary>
    /// <c>revise_document</c> when changes are reviewed before they are saved: previews the
    /// changes and returns them with a <c>review</c> block for <see cref="ApplyReviewedPlan"/>.
    /// </summary>
    public Task<string> ReviewRevision(
        string connectionId,
        string source,
        RevisionRequest[] changes,
        bool tracked = true,
        bool saveAsCopy = false,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or source", () =>
        {
            var operations = RevisionOperations(changes, tracked, out var groups);
            return CopilotPreviewAsync(connectionId, source, _ => Task.FromResult(operations), saveAsCopy,
                (reference, plan, _) => RevisionItemsAsync(reference, plan, groups, cancellationToken), cancellationToken);
        });

    /// <summary>One requested revision and the indexes of the plan operations it became.</summary>
    private sealed record RevisionGroup(RevisionRequest Change, int? CommentOperation, int? TextOperation);

    /// <summary>The plan operations for <c>revise_document</c>'s changes: a find-anchored replace, comment, or both.</summary>
    private static JsonArray RevisionOperations(RevisionRequest[] changes, bool tracked) =>
        RevisionOperations(changes, tracked, out _);

    private static JsonArray RevisionOperations(RevisionRequest[] changes, bool tracked, out List<RevisionGroup> groups)
    {
        groups = new List<RevisionGroup>();
        if (changes is null || changes.Length == 0)
            throw new ArgumentException("changes is empty: give at least one text to find and what to do there.", nameof(changes));

        var operations = new JsonArray();
        foreach (var change in changes)
        {
            if (string.IsNullOrWhiteSpace(change.Find))
                throw new ArgumentException("Every change needs find: the exact text to change or comment on.", nameof(changes));
            var replaces = change.ReplaceWith.Length > 0;
            var comments = !string.IsNullOrWhiteSpace(change.Comment);
            if (!replaces && !comments)
                throw new ArgumentException($"The change at \"{Shorten(change.Find)}\" has neither replaceWith nor comment.", nameof(changes));
            // Targets are bound against the document as it is, so a change that does both
            // comments on the text first and then replaces it, both anchored on find.
            int? commentOperation = comments ? operations.Count : null;
            int? textOperation = replaces ? operations.Count + (comments ? 1 : 0) : null;
            groups.Add(new RevisionGroup(change, commentOperation, textOperation));
            if (comments)
                operations.Add(new JsonObject
                {
                    ["op"] = "comment",
                    ["target"] = new JsonObject { ["find"] = change.Find, ["caseSensitive"] = true },
                    ["text"] = change.Comment
                });
            if (replaces)
                operations.Add(new JsonObject
                {
                    ["op"] = "changeText",
                    ["target"] = new JsonObject { ["find"] = change.Find, ["caseSensitive"] = true },
                    ["with"] = change.ReplaceWith,
                    ["mode"] = tracked ? "Tracked" : "Direct"
                });
        }
        return operations;
    }

    /// <summary>Lists tracked changes and comments.</summary>
    public Task<string> ReviewDocument(
        string connectionId,
        string source,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or source", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
            var inspected = await _client.InspectAsync(
                connectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Content }, cancellationToken)
                .ConfigureAwait(false);
            var revisions = inspected.Nodes.Where(node => node.Kind == "revision").Select(node => node.Summary).ToList();
            var comments = inspected.Nodes.Where(node => node.Kind == "comment").Select(node => node.Summary).ToList();

            var summary = new StringBuilder();
            summary.Append($"**{reference.Name}**: {Count(revisions.Count, "tracked change")}, {Count(comments.Count, "comment")}.");
            foreach (var line in revisions.Take(MaximumListedChanges)) summary.Append("\n- ").Append(line);
            foreach (var line in comments.Take(MaximumListedChanges)) summary.Append("\n- Comment by ").Append(line);

            return JsonSerializer.Serialize(new
            {
                done = true,
                summary = summary.ToString(),
                link = reference.WebUrl,
                connectionId = reference.ConnectionId,
                name = reference.Name,
                trackedChanges = revisions,
                comments
            }, Json);
        });

    /// <summary>Writes cells of a workbook.</summary>
    public Task<string> UpdateWorkbook(
        string connectionId,
        string source,
        CellValue[] cells,
        bool saveAsCopy = false,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or source", () =>
        {
            RequireCells(cells);
            return CopilotSaveAsync("update_workbook", connectionId, source,
                reference => CellOperationsAsync(reference, cells, cancellationToken), saveAsCopy, "Updated", cancellationToken);
        });

    /// <summary>
    /// <c>update_workbook</c> when changes are reviewed before they are saved: previews the
    /// cell writes and returns them with a <c>review</c> block for <see cref="ApplyReviewedPlan"/>.
    /// </summary>
    public Task<string> ReviewWorkbookUpdate(
        string connectionId,
        string source,
        CellValue[] cells,
        bool saveAsCopy = false,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or source", () =>
        {
            RequireCells(cells);
            return CopilotPreviewAsync(connectionId, source,
                reference => CellOperationsAsync(reference, cells, cancellationToken), saveAsCopy,
                (reference, plan, preview) => WorkbookItemsAsync(reference, plan, preview, cancellationToken), cancellationToken);
        });

    /// <summary>
    /// The plan operations for <c>update_workbook</c>'s cells, one <c>setCell</c> each, with
    /// sheet names resolved against the workbook. Refuses a file that is not a workbook.
    /// </summary>
    private async Task<JsonArray> CellOperationsAsync(
        DocumentReference reference, CellValue[] cells, CancellationToken cancellationToken)
    {
        var inspected = await _client.InspectAsync(
            reference.ConnectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Outline }, cancellationToken)
            .ConfigureAwait(false);
        if (inspected.Format != Abstractions.DocumentFormat.Excel)
            throw new ArgumentException("update_workbook writes cells of an Excel workbook; this file is not one.", "source");

        var operations = new JsonArray();
        foreach (var cell in cells)
        {
            var sheet = inspected.Worksheets.FirstOrDefault(s => string.Equals(s.Name, cell.Sheet?.Trim(), StringComparison.OrdinalIgnoreCase))
                ?? (string.IsNullOrWhiteSpace(cell.Sheet) && inspected.Worksheets.Count == 1 ? inspected.Worksheets[0] : null)
                ?? throw new ArgumentException(
                    $"The workbook has no sheet named \"{cell.Sheet}\". Its sheets are: {string.Join(", ", inspected.Worksheets.Select(s => s.Name))}.",
                    nameof(cells));
            var operation = new JsonObject
            {
                ["op"] = "setCell",
                ["target"] = new JsonObject { ["sheetId"] = sheet.SheetId, ["address"] = cell.Cell?.Trim() ?? string.Empty }
            };
            var value = cell.Value ?? string.Empty;
            if (value.StartsWith("=", StringComparison.Ordinal)) operation["formula"] = value.Substring(1);
            else operation["value"] = value;
            operations.Add(operation);
        }
        return operations;
    }

    /// <summary>
    /// Previews the operations <paramref name="operationsFor"/> builds for the document named by <paramref name="source"/>
    /// and returns the short result with a <c>review</c> block: the connection, the document id,
    /// the plan exactly as previewed (targets bound, the document's snapshot added) and the
    /// preview receipt's <c>inputSha256</c>, which is what <see cref="ApplyReviewedPlan"/> takes.
    /// Saving rights are checked now, so a person is never shown changes they cannot apply.
    /// <paramref name="itemsFor"/> describes the changes one by one for the review view, from the
    /// bound plan and the full preview; when it fails the review is still returned, without items,
    /// and the view lists the changes to apply whole.
    /// </summary>
    private async Task<string> CopilotPreviewAsync(
        string connectionId, string source, Func<DocumentReference, Task<JsonArray>> operationsFor,
        bool saveAsCopy, Func<DocumentReference, JsonObject, JsonObject, Task<JsonArray?>> itemsFor,
        CancellationToken cancellationToken)
    {
        var (reference, operations, saveMode) = await CopilotPrepareAsync(
            connectionId, source, operationsFor, saveAsCopy, cancellationToken).ConfigureAwait(false);
        var plan = new JsonObject { ["operations"] = operations };
        var edit = await EditReferenceAsync(
            reference, plan, saveMode, outputName: null, preview: true, bindSnapshot: true, cancellationToken)
            .ConfigureAwait(false);
        var full = Parse(edit.Payload);
        if ((bool?)full["isValid"] != true) return CopilotFailure(full);

        var changes = (full["changes"] as JsonArray ?? new JsonArray())
            .Select(change => new ChangeSummaries.Line(
                (string?)change?["verb"] ?? string.Empty,
                (string?)change?["before"],
                (string?)change?["after"]))
            .ToList();
        var inputSha256 = (string?)full["receipt"]?["inputSha256"];
        var review = new JsonObject
        {
            ["connectionId"] = reference.ConnectionId,
            ["documentId"] = reference.ItemId,
            ["planJson"] = plan.ToJsonString(),
            ["inputSha256"] = inputSha256,
            ["saveMode"] = saveMode == SaveMode.Replace ? "Replace" : "NewVersion"
        };
        // The excerpts are a convenience for the person: reading them must never cost the review.
        try
        {
            if (await itemsFor(reference, plan, full).ConfigureAwait(false) is { } items) review["items"] = items;
        }
        catch (Exception exception) when (exception is not OperationCanceledException)
        {
        }

        return new JsonObject
        {
            ["done"] = true,
            ["saved"] = false,
            ["summary"] = ChangeSummaries.Markdown($"To review in {reference.Name}", changes, MaximumListedChanges) +
                "\n\nNothing is saved yet: the user chooses Apply to save these changes, or Discard.",
            ["link"] = reference.WebUrl,
            ["connectionId"] = reference.ConnectionId,
            ["documentId"] = reference.ItemId,
            ["name"] = reference.Name,
            ["changes"] = new JsonArray(changes.Take(MaximumListedChanges).Select(change => (JsonNode?)new JsonObject
            {
                ["what"] = change.Verb,
                ["before"] = ChangeSummaries.Shorten(change.Before),
                ["after"] = ChangeSummaries.Shorten(change.After)
            }).ToArray()),
            ["moreChanges"] = Math.Max(0, changes.Count - MaximumListedChanges),
            ["isValid"] = true,
            ["receipt"] = new JsonObject { ["inputSha256"] = inputSha256 },
            ["review"] = review
        }.ToJsonString(Json);
    }

    // ── Review items: what the review view shows of each change ──────────
    //
    // Each item names the plan operations it covers ("ops", indexes into the review's planJson),
    // what the document reads there, and the fields the person may edit ("edits": an operation
    // index, the field of that operation, a label and the value). The view applies a person's
    // choice by keeping the operations of the items left ticked and writing the edited values
    // into them, and apply_reviewed_plan then validates that plan in full, as any other, and
    // saves it only if the document is unchanged since the preview.

    /// <summary>The items of a reviewed revision: one per requested change, with its paragraph.</summary>
    private async Task<JsonArray?> RevisionItemsAsync(
        DocumentReference reference, JsonObject plan, IReadOnlyList<RevisionGroup> groups,
        CancellationToken cancellationToken)
    {
        if (groups.Count > MaximumReviewItems || plan["operations"] is not JsonArray operations) return null;

        var inspected = await _client.InspectAsync(
            reference.ConnectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Content }, cancellationToken)
            .ConfigureAwait(false);
        var paragraphs = inspected.Paragraphs;
        var positions = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < paragraphs.Count; i++) AddFirst(positions, paragraphs[i].ParaId, i);
        var headings = new HashSet<string>(
            Headings(inspected.Outline).Select(node => (node.Anchor as TextSpanAnchor)?.ParaId ?? string.Empty),
            StringComparer.Ordinal);

        var items = new JsonArray();
        foreach (var group in groups)
        {
            var ops = new JsonArray();
            var edits = new JsonArray();
            if (group.CommentOperation is int comment) ops.Add(comment);
            if (group.TextOperation is int text)
            {
                ops.Add(text);
                edits.Add(Edit(text, "with", "Replace with", group.Change.ReplaceWith));
            }
            if (group.CommentOperation is int commented) edits.Add(Edit(commented, "text", "Comment", group.Change.Comment));

            var first = group.CommentOperation ?? group.TextOperation ?? 0;
            items.Add(new JsonObject
            {
                ["ops"] = ops,
                ["find"] = group.Change.Find,
                ["replaceWith"] = group.TextOperation is null ? null : group.Change.ReplaceWith,
                ["comment"] = group.CommentOperation is null ? null : group.Change.Comment,
                ["edits"] = edits,
                ["excerpt"] = Excerpt(operations[first]?["target"] as JsonObject, paragraphs, positions, headings)
            });
        }
        return items;
    }

    /// <summary>Adds the value unless the key is there already (netstandard2.0 has no <c>TryAdd</c>).</summary>
    private static void AddFirst<TValue>(Dictionary<string, TValue> map, string key, TValue value)
    {
        if (!map.ContainsKey(key)) map[key] = value;
    }

    private static IEnumerable<OutlineNode> Headings(IEnumerable<OutlineNode> nodes) =>
        nodes.SelectMany(node => new[] { node }.Concat(Headings(node.Children)));

    private static JsonObject Edit(int operation, string field, string label, string? value) => new()
    {
        ["op"] = operation,
        ["field"] = field,
        ["label"] = label,
        ["value"] = value ?? string.Empty
    };

    /// <summary>
    /// What the document reads at a bound text target: the heading it is under, the paragraph
    /// before, the paragraph itself with where the target text starts in it, and the paragraph
    /// after. Long paragraphs are cut around the target. Null when the paragraph is not found.
    /// </summary>
    private static JsonObject? Excerpt(
        JsonObject? target, IReadOnlyList<ParagraphInfo> paragraphs, IReadOnlyDictionary<string, int> positions,
        ISet<string> headings)
    {
        if ((string?)target?["paraId"] is not { Length: > 0 } paraId || !positions.TryGetValue(paraId, out var at))
            return null;
        var expect = (string?)target!["expect"] ?? string.Empty;
        var occurrence = target["occurrence"] is JsonValue value && value.TryGetValue<int>(out var n) ? n : 0;
        var paragraph = paragraphs[at];

        string? heading = null;
        if (!headings.Contains(paraId))
            for (var i = at - 1; i >= 0; i--)
                if (paragraphs[i].Location == paragraph.Location && headings.Contains(paragraphs[i].ParaId))
                {
                    heading = paragraphs[i].Text;
                    break;
                }

        var start = IndexOfOccurrence(paragraph.Text, expect, occurrence);
        var (text, shownStart) = Window(paragraph.Text, start, expect.Length, MaximumExcerptCharacters);

        // Where the paragraph sits among those in the same place, from 0 (first) to 1 (last),
        // for the view's map of the document.
        int place = 0, count = 0;
        for (var i = 0; i < paragraphs.Count; i++)
        {
            if (paragraphs[i].Location != paragraph.Location) continue;
            if (i < at) place++;
            count++;
        }

        return new JsonObject
        {
            ["position"] = count > 1 ? Math.Round(place / (double)(count - 1), 3) : 0,
            ["heading"] = heading is null ? null : Clip(heading, MaximumContextCharacters, fromEnd: false),
            ["before"] = Neighbour(paragraphs, at, -1, headings, paragraph) is { } before
                ? Clip(before, MaximumContextCharacters, fromEnd: true) : null,
            ["text"] = text,
            ["start"] = shownStart,
            ["length"] = start < 0 ? 0 : expect.Length,
            ["after"] = Neighbour(paragraphs, at, 1, headings, paragraph) is { } after
                ? Clip(after, MaximumContextCharacters, fromEnd: false) : null
        };
    }

    /// <summary>
    /// The nearest non-empty paragraph in the same place and the same section: a heading ends the
    /// search, since the heading over the change is shown on its own and the next one starts
    /// another section.
    /// </summary>
    private static string? Neighbour(
        IReadOnlyList<ParagraphInfo> paragraphs, int at, int step, ISet<string> headings, ParagraphInfo paragraph)
    {
        for (var i = at + step; i >= 0 && i < paragraphs.Count && Math.Abs(i - at) <= 3; i += step)
        {
            var candidate = paragraphs[i];
            if (candidate.Location != paragraph.Location || candidate.In != paragraph.In) return null;
            if (headings.Contains(candidate.ParaId)) return null;
            if (!string.IsNullOrWhiteSpace(candidate.Text)) return candidate.Text;
        }
        return null;
    }

    /// <summary>Where the zero-based <paramref name="occurrence"/> of <paramref name="needle"/> starts, as anchors count them.</summary>
    private static int IndexOfOccurrence(string text, string needle, int occurrence)
    {
        if (string.IsNullOrEmpty(needle) || occurrence < 0) return -1;
        int index = -1, from = 0;
        for (var i = 0; i <= occurrence; i++)
        {
            index = text.IndexOf(needle, from, StringComparison.Ordinal);
            if (index < 0) return -1;
            from = index + needle.Length;
        }
        return index;
    }

    /// <summary>
    /// The paragraph cut to at most <paramref name="maximum"/> characters around the target,
    /// with an ellipsis where it was cut, and where the target starts in what is shown.
    /// </summary>
    private static (string Text, int Start) Window(string text, int start, int length, int maximum)
    {
        if (text.Length <= maximum) return (text, start);
        if (start < 0) return (text.Substring(0, maximum - 1) + "…", -1);
        var spare = Math.Max(0, maximum - length);
        var from = Math.Max(0, start - spare / 2);
        var to = Math.Min(text.Length, Math.Max(from + maximum, start + length));
        from = Math.Max(0, Math.Min(from, to - maximum));
        var shown = text.Substring(from, to - from);
        var shownStart = start - from;
        if (from > 0) { shown = "…" + shown; shownStart++; }
        if (to < text.Length) shown += "…";
        return (shown, shownStart);
    }

    private static string Clip(string text, int maximum, bool fromEnd) =>
        text.Length <= maximum ? text
        : fromEnd ? "…" + text.Substring(text.Length - (maximum - 1))
        : text.Substring(0, maximum - 1) + "…";

    /// <summary>
    /// The items of a reviewed workbook update: one per cell, with its current value, the new
    /// one, and the labels of its row and column (the cell in column A and in row 1) when the
    /// sheet has them.
    /// </summary>
    private async Task<JsonArray?> WorkbookItemsAsync(
        DocumentReference reference, JsonObject plan, JsonObject preview, CancellationToken cancellationToken)
    {
        if (plan["operations"] is not JsonArray operations || operations.Count > MaximumReviewItems) return null;

        var before = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var change in preview["changes"] as JsonArray ?? new JsonArray())
            if (change?["target"] is JsonObject { } target && (string?)target["kind"] == "cell")
                AddFirst(before, $"{(uint?)target["sheetId"]}!{(string?)target["address"]}", (string?)change["before"] ?? string.Empty);

        var outline = await _client.InspectAsync(
            reference.ConnectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Outline }, cancellationToken)
            .ConfigureAwait(false);
        var cells = operations
            .Select((node, index) => (Index: index, Op: node as JsonObject))
            .Select(entry => (entry.Index, entry.Op,
                SheetId: (uint?)entry.Op?["target"]?["sheetId"] ?? 0,
                Address: ((string?)entry.Op?["target"]?["address"] ?? string.Empty).ToUpperInvariant()))
            .ToList();

        // The labels: one bounded read per sheet, of A1 to the farthest cell written there.
        var labels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var sheet in cells.GroupBy(cell => cell.SheetId))
        {
            var places = sheet.Select(cell => CellPlace(cell.Address)).Where(place => place is not null).Select(place => place!.Value).ToList();
            if (places.Count == 0) continue;
            int rows = places.Max(place => place.Row), columns = places.Max(place => place.Column);
            if ((long)rows * columns > 10_000) continue;
            var read = await _client.InspectAsync(reference.ConnectionId, reference.ItemId, new InspectOptions
            {
                Fidelity = Fidelity.Content,
                SheetId = sheet.Key,
                Range = $"A1:{ColumnName(columns)}{rows}",
                MaximumCells = 10_000
            }, cancellationToken).ConfigureAwait(false);
            foreach (var cell in read.Cells.Where(cell => cell.Anchor.SheetId == sheet.Key))
                AddFirst(labels, $"{sheet.Key}!{cell.Anchor.Address}", cell.DisplayValue ?? cell.FormattedValue ?? cell.RawValue ?? string.Empty);
        }

        var items = new JsonArray();
        foreach (var cell in cells)
        {
            var name = outline.Worksheets.FirstOrDefault(sheet => sheet.SheetId == cell.SheetId)?.Name ?? string.Empty;
            var place = CellPlace(cell.Address);
            string? Label(string address) =>
                labels.TryGetValue($"{cell.SheetId}!{address}", out var label) && !string.IsNullOrWhiteSpace(label)
                    ? Clip(label, 80, fromEnd: false) : null;
            var value = cell.Op?["formula"] is JsonValue formula ? "=" + (string?)formula : (string?)cell.Op?["value"] ?? string.Empty;
            items.Add(new JsonObject
            {
                ["ops"] = new JsonArray(cell.Index),
                ["sheet"] = name,
                ["cell"] = cell.Address,
                ["row"] = place is { Column: > 1 } p ? Label($"A{p.Row}") : null,
                ["column"] = place is { Row: > 1 } q ? Label($"{ColumnName(q.Column)}1") : null,
                ["before"] = before.TryGetValue($"{cell.SheetId}!{cell.Address}", out var old) ? Clip(old, 300, fromEnd: false) : null,
                ["after"] = value,
                ["edits"] = new JsonArray(Edit(cell.Index, "cell", "Value", value))
            });
        }
        return items;
    }

    /// <summary>The one-based row and column of an A1 address such as <c>B12</c>, or null.</summary>
    private static (int Row, int Column)? CellPlace(string address)
    {
        var letters = 0;
        while (letters < address.Length && char.IsLetter(address[letters])) letters++;
        if (letters is 0 or > 3 || !int.TryParse(address.Substring(letters), System.Globalization.NumberStyles.None,
                System.Globalization.CultureInfo.InvariantCulture, out var row) || row < 1)
            return null;
        var column = 0;
        foreach (var letter in address.Substring(0, letters)) column = column * 26 + (char.ToUpperInvariant(letter) - 'A' + 1);
        return (row, column);
    }

    private static string ColumnName(int column)
    {
        var name = string.Empty;
        for (; column > 0; column = (column - 1) / 26) name = (char)('A' + (column - 1) % 26) + name;
        return name;
    }

    private static void RequireCells(CellValue[] cells)
    {
        if (cells is null || cells.Length == 0)
            throw new ArgumentException("cells is empty: give at least one sheet, cell and value.", nameof(cells));
    }

    /// <summary>
    /// What both a Copilot save and a Copilot preview start with: the rights a save needs, checked
    /// before anything is read, so a person is never shown changes they cannot apply; the source
    /// registered once; and the operations built against it.
    /// </summary>
    private async Task<(DocumentReference Reference, JsonArray Operations, SaveMode Mode)> CopilotPrepareAsync(
        string connectionId, string source, Func<DocumentReference, Task<JsonArray>> operationsFor,
        bool saveAsCopy, CancellationToken cancellationToken)
    {
        var saveMode = saveAsCopy ? SaveMode.NewVersion : SaveMode.Replace;
        await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
        await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
        await DemandAccessAsync(
            connectionId,
            saveMode == SaveMode.Replace ? ConnectionCapability.Edit : ConnectionCapability.Create,
            cancellationToken).ConfigureAwait(false);
        var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
        var operations = await operationsFor(reference).ConfigureAwait(false);
        return (reference, operations, saveMode);
    }

    /// <summary>
    /// Saves <c>revise_document</c>'s or <c>update_workbook</c>'s operations, unless the same
    /// request from the same user on the same source was saved in the last
    /// <see cref="RecentSaveWindow"/> and the document is still as that save left it: then it is a
    /// retry, answered with the first result and applied nowhere.
    /// </summary>
    private async Task<string> CopilotSaveAsync(
        string tool, string connectionId, string source, Func<DocumentReference, Task<JsonArray>> operationsFor,
        bool saveAsCopy, string verb, CancellationToken cancellationToken)
    {
        if (RequirePlanSnapshot) return CopilotSnapshotRequired(tool);
        var (reference, operations, saveMode) = await CopilotPrepareAsync(
            connectionId, source, operationsFor, saveAsCopy, cancellationToken).ConfigureAwait(false);

        var key = RecentSaveKey(tool, connectionId, source, saveMode, operations);
        var earlier = await FindRecentSaveAsync(key, cancellationToken).ConfigureAwait(false);
        if (earlier is not null && await StillAsSavedAsync(reference, earlier, cancellationToken).ConfigureAwait(false))
            return AlreadySaved(earlier, verb);

        var edit = await EditReferenceAsync(
            reference, new JsonObject { ["operations"] = operations }, saveMode, outputName: null,
            preview: false, bindSnapshot: false, cancellationToken).ConfigureAwait(false);
        var full = Parse(edit.Payload);
        var result = CopilotResultNode(full, verb);
        if ((bool?)full["committed"] == true)
        {
            var copy = saveMode != SaveMode.Replace;
            await RememberSaveAsync(key, new RecentSave
            {
                Version = copy ? reference.Version : (string?)full["outputVersion"],
                Sha256 = (string?)full["receipt"]?[copy ? "inputSha256" : "outputSha256"],
                SavedAt = DateTimeOffset.UtcNow,
                Name = (string?)full["outputName"] ?? string.Empty,
                Link = (string?)full["outputWebUrl"],
                ConnectionId = (string?)full["outputConnectionId"],
                DocumentId = (string?)full["outputDocumentId"],
                Changes = (full["changes"] as JsonArray)?.Count ?? 0
            }, cancellationToken).ConfigureAwait(false);
        }
        return result.ToJsonString(Json);
    }

    /// <summary>
    /// The key a save is remembered under: a SHA-256 over the tool, the user, the connection, the
    /// source as given, the save mode and the operations as built from the request, before any
    /// target is bound. The source, not the document id, because a storage that mints a new id
    /// on every registration would give a retry a different id.
    /// </summary>
    private string RecentSaveKey(string tool, string connectionId, string source, SaveMode saveMode, JsonArray operations)
    {
        var principal = _principalAccessor.Principal;
        var user = principal.FindFirst("http://schemas.microsoft.com/identity/claims/objectidentifier")?.Value
            ?? principal.FindFirst("oid")?.Value
            ?? principal.FindFirst(System.Security.Claims.ClaimTypes.NameIdentifier)?.Value
            ?? principal.Identity?.Name
            ?? string.Empty;
        var request = new JsonObject
        {
            ["tool"] = tool,
            ["user"] = user,
            ["connectionId"] = connectionId,
            ["source"] = source.Trim(),
            ["saveMode"] = saveMode.ToString(),
            ["operations"] = operations.DeepClone()
        };
        using var sha = System.Security.Cryptography.SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(request.ToJsonString())))
            .Replace("-", string.Empty).ToLowerInvariant();
    }

    private async Task<RecentSave?> FindRecentSaveAsync(string key, CancellationToken cancellationToken)
    {
        RecentSave? save;
        try
        {
            save = await _recentSaves.FindAsync(key, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            // A store that cannot be read only loses the retry check; the save goes ahead.
            return null;
        }
        return save is not null && DateTimeOffset.UtcNow - save.SavedAt <= RecentSaveWindow ? save : null;
    }

    private async Task RememberSaveAsync(string key, RecentSave save, CancellationToken cancellationToken)
    {
        try
        {
            await _recentSaves.RememberAsync(key, save, cancellationToken).ConfigureAwait(false);
        }
        catch (Exception ex) when (ex is not OperationCanceledException)
        {
            // The document is saved; failing to remember it only loses the retry check.
        }
    }

    /// <summary>
    /// Whether the document still is what <paramref name="save"/> left: the same storage version,
    /// or, where storage changed the version without a new edit (such as SharePoint updating a
    /// property), exactly the same bytes.
    /// </summary>
    private async Task<bool> StillAsSavedAsync(DocumentReference reference, RecentSave save, CancellationToken cancellationToken)
    {
        if (!string.IsNullOrEmpty(save.Version) && string.Equals(save.Version, reference.Version, StringComparison.Ordinal))
            return true;
        if (string.IsNullOrEmpty(save.Sha256)) return false;
        using var content = await _client.OpenReadAsync(reference, cancellationToken).ConfigureAwait(false);
        using var sha = System.Security.Cryptography.SHA256.Create();
        var hash = BitConverter.ToString(sha.ComputeHash(content.Stream)).Replace("-", string.Empty);
        return string.Equals(hash, save.Sha256, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>The answer to a retry: the first save's document, and that nothing was applied again.</summary>
    private static string AlreadySaved(RecentSave save, string verb) => new JsonObject
    {
        ["done"] = true,
        ["alreadySaved"] = true,
        ["summary"] = $"**{verb} {save.Name}** ({Count(save.Changes, "change")}), already saved by the same request at " +
            $"{save.SavedAt:HH:mm} UTC. Nothing was applied again.",
        ["link"] = save.Link,
        ["connectionId"] = save.ConnectionId,
        ["documentId"] = save.DocumentId,
        ["name"] = save.Name,
        ["changes"] = new JsonArray(),
        ["moreChanges"] = 0
    }.ToJsonString(Json);

    /// <summary>Makes a new document from a template and fills its fields.</summary>
    public Task<string> FillTemplate(
        string connectionId,
        string templateSource,
        string name,
        FieldValue[] values,
        string templateConnectionId = "",
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId, templateConnectionId, templateSource or name", async () =>
        {
            var templateConnection = string.IsNullOrWhiteSpace(templateConnectionId) ? connectionId : templateConnectionId;
            await DemandAccessAsync(templateConnection, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(templateConnection, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);

            var template = await _client.RegisterAsync(templateConnection, templateSource, cancellationToken).ConfigureAwait(false);
            var given = new Dictionary<string, string?>(StringComparer.Ordinal);
            foreach (var value in values ?? Array.Empty<FieldValue>())
                if (!string.IsNullOrWhiteSpace(value.Field)) given[value.Field.Trim()] = value.Value ?? string.Empty;

            var inspected = await _client.InspectAsync(template, InspectOptions.Default, cancellationToken).ConfigureAwait(false);
            var label = TemplateLabel(inspected);
            if (RequireSensitivityLabel && label is null)
                return CopilotErrors(new[]
                {
                    (TemplateDiagnosticCodes.SensitivityLabelRequired,
                     "This server makes documents only from templates that carry a sensitivity label, and this template " +
                     "has none. Nothing was written. Ask the template's owner to label it, or pick a labelled template.")
                });
            var slots = inspected.StructuralAnchors
                .Where(anchor => anchor.Kind is "contentControl" or "shapeName" && anchor.Tag.Length > 0)
                .GroupBy(anchor => anchor.Tag, StringComparer.Ordinal)
                .ToDictionary(group => group.Key, group => group.Count(), StringComparer.Ordinal);
            var unknown = given.Keys.Where(field => !slots.ContainsKey(field)).ToList();
            var duplicated = slots.Where(slot => slot.Value > 1).Select(slot => slot.Key).ToList();
            var filled = given.Keys.Where(field => slots.TryGetValue(field, out var count) && count == 1).ToList();
            var notFilled = slots.Keys.Where(field => !given.ContainsKey(field)).ToList();

            var built = await _client.BuildTemplatePlanAsync(template, new TemplateBinding
            {
                Values = given.Where(entry => filled.Contains(entry.Key)).ToDictionary(entry => entry.Key, entry => entry.Value, StringComparer.Ordinal),
                MissingValueBehavior = MissingTemplateValueBehavior.Ignore,
                RejectUnknownValues = false
            }, cancellationToken).ConfigureAwait(false);
            if (built.Plan is null)
                return CopilotErrors(built.Diagnostics.Select(d => (d.Code, d.Message)));

            var created = await _client.CreateFromTemplateAsync(connectionId, name, template, built.Plan, cancellationToken).ConfigureAwait(false);
            var outcome = Parse(SerializeReport(created.Report, created.Committed, created.Committed ? created.Document : null, receipt: created.Receipt));
            var result = CopilotResultNode(outcome, "Created");
            result["filled"] = new JsonArray(filled.Select(field => (JsonNode?)field).ToArray());
            result["notFilled"] = new JsonArray(notFilled.Select(field => (JsonNode?)field).ToArray());
            result["unknownFields"] = new JsonArray(unknown.Select(field => (JsonNode?)field).ToArray());
            result["sensitivityLabel"] = created.Committed ? label : null;
            if (duplicated.Count > 0)
                result["unfillableFields"] = new JsonArray(duplicated.Select(field => (JsonNode?)field).ToArray());
            if (created.Committed && (notFilled.Count > 0 || unknown.Count > 0))
            {
                var note = new StringBuilder((string?)result["summary"]);
                if (notFilled.Count > 0) note.Append($"\n\nNot filled: {string.Join(", ", notFilled)}.");
                if (unknown.Count > 0) note.Append($"\n\nThe template has no field named: {string.Join(", ", unknown)}.");
                result["summary"] = note.ToString();
            }
            return result.ToJsonString(Json);
        });

    /// <summary>Makes a new presentation, from a template when one is named.</summary>
    public Task<string> BuildDeck(
        string connectionId,
        string name,
        SlideContent[] slides,
        string templateSource = "",
        string templateConnectionId = "",
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId, templateConnectionId, templateSource or name", async () =>
        {
            if (slides is null || slides.Length == 0)
                throw new ArgumentException("slides is empty: give at least one slide.", nameof(slides));
            if (!string.Equals(Path.GetExtension(name ?? string.Empty), ".pptx", StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("name must end in .pptx.", nameof(name));

            var operations = new JsonArray();
            foreach (var slide in slides)
            {
                var content = new JsonObject { ["title"] = slide.Title ?? string.Empty };
                var bullets = (slide.Bullets ?? string.Empty)
                    .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries)
                    .Select(line => line.Trim().TrimStart('-', '•', '*').Trim())
                    .Where(line => line.Length > 0)
                    .ToList();
                if (bullets.Count > 0) content["body"] = new JsonArray(bullets.Select(line => (JsonNode?)line).ToArray());
                if (!string.IsNullOrWhiteSpace(slide.Notes)) content["notes"] = slide.Notes;
                if (!string.IsNullOrWhiteSpace(slide.Layout)) content["layout"] = slide.Layout.Trim();
                operations.Add(new JsonObject { ["op"] = "insertSlide", ["slide"] = content });
            }

            var result = await CreateDocument(connectionId, name!, new JsonObject { ["operations"] = operations }.ToJsonString(),
                templateConnectionId, templateSource, cancellationToken).ConfigureAwait(false);
            return CopilotResult(result, "Created");
        });

    /// <summary>Saves an attached file into a connection.</summary>
    public Task<string> SaveAttachment(
        string connectionId,
        string name,
        string contentBase64,
        CancellationToken cancellationToken = default)
        => CopilotSafeAsync("connectionId or name", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(contentBase64))
                throw new ArgumentException("contentBase64 is empty: pass the attached file's content, base64.", nameof(contentBase64));
            if ((long)contentBase64.Length / 4 * 3 > MaximumAttachmentBytes)
                throw new ArgumentException(
                    $"The attachment is larger than {MaximumAttachmentBytes / (1024 * 1024)} MB. Save it to SharePoint or OneDrive and pass its link instead.",
                    nameof(contentBase64));
            var bytes = DecodeContent(contentBase64);

            var created = await _client.CreateFromContentAsync(connectionId, name, new MemoryStream(bytes, writable: false), cancellationToken: cancellationToken)
                .ConfigureAwait(false);
            var document = created.Document!;
            return JsonSerializer.Serialize(new
            {
                done = true,
                summary = $"Saved **{document.Name}**.",
                link = document.WebUrl,
                connectionId = document.ConnectionId,
                // A registration source the other tools take: the link where storage has one,
                // else the name, which is where a connection without links creates the file.
                source = document.WebUrl ?? document.Name,
                documentId = document.ItemId,
                name = document.Name
            }, Json);
        });

    // ── Result shaping ───────────────────────────────────────────────────

    /// <summary>Runs a Copilot-profile tool and turns a failure into the short result.</summary>
    private static async Task<string> CopilotSafeAsync(string storageArguments, Func<Task<string>> work)
    {
        var result = await SafeAsync(storageArguments, work).ConfigureAwait(false);
        var node = Parse(result);
        return node["done"] is not null ? result : CopilotFailure(node);
    }

    private static string CopilotResult(string toolJson, string verb) =>
        CopilotResultNode(Parse(toolJson), verb).ToJsonString(Json);

    /// <summary>
    /// The short result of a full-profile tool result: whether it was saved, a Markdown
    /// summary, the link, and at most <see cref="MaximumListedChanges"/> changes.
    /// </summary>
    private static JsonObject CopilotResultNode(JsonObject full, string verb)
    {
        var committed = (bool?)full["committed"] == true;
        if (!committed) return Parse(CopilotFailure(full));

        var changes = (full["changes"] as JsonArray ?? new JsonArray())
            .Select(change => new ChangeSummaries.Line(
                (string?)change?["verb"] ?? string.Empty,
                (string?)change?["before"],
                (string?)change?["after"]))
            .ToList();
        var name = (string?)full["outputName"];
        var link = (string?)full["outputWebUrl"];
        return new JsonObject
        {
            ["done"] = true,
            ["summary"] = ChangeSummaries.Markdown($"{verb} {name}", changes, MaximumListedChanges),
            ["link"] = link,
            ["connectionId"] = (string?)full["outputConnectionId"],
            ["documentId"] = (string?)full["outputDocumentId"],
            ["name"] = name,
            ["changes"] = new JsonArray(changes.Take(MaximumListedChanges).Select(change => (JsonNode?)new JsonObject
            {
                ["what"] = change.Verb,
                ["before"] = ChangeSummaries.Shorten(change.Before),
                ["after"] = ChangeSummaries.Shorten(change.After)
            }).ToArray()),
            ["moreChanges"] = Math.Max(0, changes.Count - MaximumListedChanges)
        };
    }

    /// <summary>
    /// Why <c>revise_document</c> or <c>update_workbook</c> saves nothing directly under
    /// <see cref="RequirePlanSnapshot"/>. They build their plan inside the call, so a retried call
    /// would build and bind a new plan: no snapshot they could carry would stop it saving twice.
    /// Under <see cref="OfficeAgentToolsOptions.ReviewBeforeSave"/> they preview instead, and the
    /// person's Apply carries the snapshot. Refused before anything is read or registered.
    /// </summary>
    private static string CopilotSnapshotRequired(string tool) => CopilotErrors(new[]
    {
        (ToolErrorCodes.SnapshotRequired,
         $"This server requires every save to be checked against the version that was reviewed, and {tool} cannot save directly under that rule. " +
         "Ask the server's administrator to turn on ReviewBeforeSave, so you review the changes and choose Apply, or to turn off RequirePlanSnapshot.")
    });

    /// <summary>The short result of a failure: what went wrong, and that nothing was saved where that is so.</summary>
    private static string CopilotFailure(JsonObject full)
    {
        var errors = (full["errors"] as JsonArray ?? new JsonArray())
            .Select(error => ((string?)error?["code"] ?? ToolErrorCodes.InternalError, (string?)error?["message"] ?? string.Empty))
            .ToList();
        var outcome = (string?)full["writeOutcome"];
        return CopilotErrors(errors, outcome);
    }

    private static string CopilotErrors(IEnumerable<(string Code, string Message)> failures, string? writeOutcome = null)
    {
        var errors = failures.ToList();
        var saved = writeOutcome switch
        {
            "unknown" => "It is not known whether the file was saved; check the folder before trying again.",
            "writtenNotRegistered" => "The file was saved, but could not be registered.",
            _ => "Nothing was saved."
        };
        var summary = new StringBuilder("Not done. ").Append(saved);
        foreach (var (_, message) in errors.Take(5)) summary.Append("\n- ").Append(message);
        return JsonSerializer.Serialize(new
        {
            done = false,
            summary = summary.ToString(),
            link = (string?)null,
            errors = errors.Select(error => new { code = error.Code, message = error.Message })
        }, Json);
    }

    private static JsonObject Parse(string json) => JsonNode.Parse(json) as JsonObject ?? new JsonObject();

    private static string Count(int count, string noun) => $"{count} {noun}{(count == 1 ? "" : "s")}";

    private static string Shorten(string text) => ChangeSummaries.Shorten(text) ?? string.Empty;
}

/// <summary>Renders a change report as the short Markdown summary a person reads.</summary>
internal static class ChangeSummaries
{
    /// <summary>The longest before or after text a summary quotes.</summary>
    internal const int MaximumQuote = 300;

    internal readonly record struct Line(string Verb, string? Before, string? After);

    /// <summary>
    /// A heading line, then one bullet per change: "replaced 'a' with 'b'", "added 'c'",
    /// "removed 'd'", or the verb and what it touched; then how many more there were.
    /// </summary>
    /// <summary>The most changes or problems a full-profile result's summary lists.</summary>
    internal const int MaximumReportLines = 20;

    /// <summary>
    /// The Markdown summary every edit result carries as <c>summary</c>: what was saved, what a
    /// preview would change, or why nothing was saved.
    /// </summary>
    internal static string ForReport(ChangeReport report, bool committed, string? savedName)
    {
        if (!report.IsValid)
        {
            var text = new StringBuilder("**Nothing was saved**");
            text.Append(report.Errors.Count == 1 ? ": 1 problem." : $": {report.Errors.Count} problems.");
            foreach (var error in report.Errors.Take(MaximumReportLines))
                text.Append("\n- `").Append(error.Code).Append("` ").Append(Shorten(error.Message));
            if (report.Errors.Count > MaximumReportLines) text.Append($"\n- …and {report.Errors.Count - MaximumReportLines} more.");
            return text.ToString();
        }
        var heading = committed
            ? string.IsNullOrWhiteSpace(savedName) ? "Saved" : $"Saved {savedName}"
            : "Preview, nothing saved yet";
        return Markdown(heading, report.Changes.Select(c => new Line(c.Verb, c.Before, c.After)).ToList(), MaximumReportLines);
    }

    internal static string Markdown(string heading, IReadOnlyList<Line> changes, int maximum)
    {
        var text = new StringBuilder($"**{heading.Trim()}**");
        text.Append(changes.Count switch
        {
            0 => ": no changes.",
            1 => ": 1 change.",
            _ => $": {changes.Count} changes."
        });
        foreach (var change in changes.Take(maximum))
        {
            var before = Shorten(change.Before);
            var after = Shorten(change.After);
            text.Append("\n- ").Append(
                !string.IsNullOrEmpty(before) && !string.IsNullOrEmpty(after) ? $"{change.Verb}: \"{before}\" → \"{after}\""
                : !string.IsNullOrEmpty(after) ? $"{change.Verb}: \"{after}\""
                : !string.IsNullOrEmpty(before) ? $"{change.Verb}: \"{before}\" removed"
                : change.Verb);
        }
        if (changes.Count > maximum) text.Append($"\n- …and {changes.Count - maximum} more.");
        return text.ToString();
    }

    internal static string? Shorten(string? text)
    {
        if (string.IsNullOrEmpty(text)) return text;
        var flat = text!.Replace("\r", " ").Replace("\n", " ");
        return flat.Length <= MaximumQuote ? flat : flat.Substring(0, MaximumQuote) + "…";
    }
}
