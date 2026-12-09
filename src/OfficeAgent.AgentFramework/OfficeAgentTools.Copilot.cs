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
    Copilot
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
            functions.Add(AIFunctionFactory.Create(ReviseDocument, CopilotOpts(schema,
                "revise_document",
                "Change wording and add comments in a Word or PowerPoint file. Each change finds exact text, then replaces it, comments on it, or both. " +
                "tracked=true (the default) shows each change as a tracked change a reviewer can accept or reject. saveAsCopy=true keeps the original and saves a new copy. " +
                "Nothing is saved unless every change can be made. Returns summary, link and the changes.")));
            functions.Add(AIFunctionFactory.Create(ReviewDocument, CopilotOpts(schema,
                "review_document",
                "List the tracked changes and comments in a Word or PowerPoint file, with who made them. Changes nothing. Returns summary, link and the items.")));
            functions.Add(AIFunctionFactory.Create(UpdateWorkbook, CopilotOpts(schema,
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
        => CopilotSafeAsync("connectionId or source", async () =>
        {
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
                if (replaces)
                    operations.Add(new JsonObject
                    {
                        ["op"] = "changeText",
                        ["target"] = new JsonObject { ["find"] = change.Find, ["caseSensitive"] = true },
                        ["with"] = change.ReplaceWith,
                        ["mode"] = tracked ? "Tracked" : "Direct"
                    });
                if (comments)
                    operations.Add(new JsonObject
                    {
                        ["op"] = "comment",
                        ["target"] = new JsonObject { ["find"] = replaces ? change.ReplaceWith : change.Find, ["caseSensitive"] = true },
                        ["text"] = change.Comment
                    });
            }

            var result = await EditDocument(connectionId, source, new JsonObject { ["operations"] = operations }.ToJsonString(),
                saveAsCopy ? "NewVersion" : "Replace", cancellationToken: cancellationToken).ConfigureAwait(false);
            return CopilotResult(result, "Revised");
        });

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
        => CopilotSafeAsync("connectionId or source", async () =>
        {
            if (cells is null || cells.Length == 0)
                throw new ArgumentException("cells is empty: give at least one sheet, cell and value.", nameof(cells));
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
            var inspected = await _client.InspectAsync(
                connectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Outline }, cancellationToken)
                .ConfigureAwait(false);
            if (inspected.Format != Abstractions.DocumentFormat.Excel)
                throw new ArgumentException("update_workbook writes cells of an Excel workbook; this file is not one.", nameof(source));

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

            var result = await EditDocument(connectionId, source, new JsonObject { ["operations"] = operations }.ToJsonString(),
                saveAsCopy ? "NewVersion" : "Replace", cancellationToken: cancellationToken).ConfigureAwait(false);
            return CopilotResult(result, "Updated");
        });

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
