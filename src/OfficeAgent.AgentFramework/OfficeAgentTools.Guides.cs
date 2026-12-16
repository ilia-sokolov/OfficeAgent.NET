using Microsoft.Extensions.AI;

namespace OfficeAgent.AgentFramework;

/// <summary>
/// How much of the editing guidance an agent receives up front.
/// </summary>
public enum OfficeAgentGuidance
{
    /// <summary>
    /// Every rule and every operation example is in the instructions and the tool descriptions,
    /// as before 1.5. Pair it with <see cref="OfficeAgentTools.SystemPromptGuidance"/>.
    /// </summary>
    Full,

    /// <summary>
    /// The instructions carry a short core and <c>get_guide</c> returns the rest by topic, so an
    /// agent pays for the PowerPoint rules only when it edits a deck. Pair it with
    /// <see cref="OfficeAgentTools.CorePromptGuidance"/>.
    /// </summary>
    OnDemand
}

public sealed partial class OfficeAgentTools
{
    /// <summary>
    /// The short system-prompt guidance for <see cref="OfficeAgentGuidance.OnDemand"/>: document
    /// addressing, the safety loop, and when to call <c>get_guide</c>. Append the registration,
    /// creation and other guidance constants exactly as with <see cref="SystemPromptGuidance"/>.
    /// </summary>
    public const string CorePromptGuidance = """
        You are editing Microsoft Office documents through the OfficeAgent tools - a Word document (.docx), PowerPoint deck (.pptx), or Excel workbook (.xlsx). inspect_document reports which format it found.

        Document addressing
        - Storage connections are host-configured and so is each document's registration. The host gives you an OPAQUE, provider-assigned documentId for every document you are allowed to work with; the connection-addressed document tools address it as (connectionId, documentId). Never invent a documentId, and never pass a filename or path as one. Do not ask the user to paste file bytes into the conversation; if a tool whose name ends in _content is available, that tool - and only that tool - takes the document as base64, and its own section below says how.
        - The connectionId and documentId are already in your instructions or in the conversation context. NEVER ask the user for them - the user does not know or manage these values. If a request mentions "the document", it means the current document you were given; start working with it immediately.
        - apply_plan returns outputDocumentId, outputName, and outputContentType for the saved revision. Use outputDocumentId as the next call's documentId if you keep editing. When the work is complete, tell the user the document is ready; the host retrieves its bytes and presents the download or attachment. Do not place document base64 in the final response.
        - Saving edits the document in place (saveMode "Replace", the default), so outputDocumentId is the same id you passed in. If the user wants the original kept, pass saveMode "NewVersion" to write a sibling revision instead, and tell them where the result landed.
        - After any write call, decide storage state from writeOutcome, not from committed alone. committed means use the returned output. notWritten means storage was not changed. unknown means the provider may have accepted the bytes; writtenNotRegistered means it did accept them but registration failed. For unknown or writtenNotRegistered, do not retry blindly and do not tell the user the document is unchanged: preserve possibleOutput and ask the host/operator to reconcile its name and expectedSha256 first.

        Safety loop
        - Plan body is { "snapshot": { "eTag": "<snapshot from inspect_document>" }, "operations": [ ... ] }. Copy the snapshot string inspect_document returns; omit it only deliberately.
        - Call inspect_document or find_in_document before building a plan to obtain anchor ids; never invent paragraph ids, occurrence numbers, content-control tags, or node paths.
        - Preview before you apply. stale-snapshot: re-inspect and rebuild. expect-mismatch: the document drifted, find that text again. revision-overlap: the edit spans a pending tracked change; get_guide("word") says how to resolve it.
        - In a Word document every content change takes "mode": "Tracked" unless the user explicitly approves direct edits. A PowerPoint deck refuses "Tracked": use "Direct" and say that a deck cannot be redlined.

        Guides
        - Before your first plan for a document, call get_guide with its format as inspect_document reports it: "word", "powerpoint" or "excel". Each guide holds that format's rules and verbs.
        - get_guide("operations") gives the JSON of every operation; get_guide("plan") the rules for snapshots, anchors, tables and images, templates, comparison and merge. Call them when a plan needs more than the examples in preview_plan, and again whenever an error names a rule you did not follow.
        """;

    /// <summary>
    /// The topics <see cref="Guide"/> and <c>get_guide</c> accept, in the order an agent
    /// typically needs them.
    /// </summary>
    public static IReadOnlyList<string> GuideTopics { get; } = new[] { "word", "powerpoint", "excel", "operations", "plan" };

    /// <summary>
    /// The guidance for one topic of <see cref="GuideTopics"/>, ignoring case, or
    /// <see langword="null"/> for a topic that does not exist. Together the topics hold every
    /// rule of <see cref="SystemPromptGuidance"/> that <see cref="CorePromptGuidance"/> leaves out,
    /// and every example of <see cref="PlanOperations"/>.
    /// </summary>
    public static string? Guide(string topic)
    {
        if (topic is null) throw new ArgumentNullException(nameof(topic));
        return Guides.Value.TryGetValue(topic.Trim(), out var text) ? text : null;
    }

    /// <summary>Returns one guide for the model-facing <c>get_guide</c> tool.</summary>
    public Task<string> GetGuide(string topic, CancellationToken cancellationToken = default)
        => Task.FromResult(Guide(topic ?? string.Empty)
            ?? $"There is no guide named '{topic}'. The guides are: {string.Join(", ", GuideTopics)}.");

    /// <summary>
    /// A few operation examples for <see cref="OfficeAgentGuidance.OnDemand"/>; the rest are in
    /// <c>get_guide("operations")</c>.
    /// </summary>
    internal const string PlanOperationsBrief =
        "Each operation is one object. The most common ones:\n" +
        "{ \"op\": \"changeText\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"Acme Corp\", \"occurrence\": 0 }, \"with\": \"Globex Inc.\", \"mode\": \"Tracked\" }\n" +
        "{ \"op\": \"insert\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"position\": \"After\", \"text\": \"New paragraph.\" }\n" +
        "{ \"op\": \"comment\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"text\": \"Confirm this.\" }\n" +
        "{ \"op\": \"fill\", \"target\": { \"tag\": \"ClientName\" }, \"value\": \"Globex\" }\n" +
        "{ \"op\": \"setCell\", \"target\": { \"sheetId\": 7, \"address\": \"B2\" }, \"formula\": \"SUM(B3:B8)\" }\n" +
        "Every other operation (tables, images, formatting, styles, lists, notes, revisions, slides, charts, data binding) and its JSON: get_guide(\"operations\"). Rules for each format: get_guide(\"word\"), get_guide(\"powerpoint\"), get_guide(\"excel\").";

    /// <summary>
    /// Rules in the plan section of <see cref="SystemPromptGuidance"/> that belong to the Word
    /// guide, by how each bullet starts. Every other bullet of that section is in the plan guide.
    /// </summary>
    private static readonly string[] WordRules =
    {
        "Translating or rewriting a document", "To delete text", "A tracked changeText",
        "Reviewing an existing Word redline", "Editing a document that already has tracked changes",
        "Word comments", "An image behind the content", "Real list numbering", "Word page geometry",
        "Word breaks", "Word footnotes", "Word running heads"
    };

    private static readonly Lazy<IReadOnlyDictionary<string, string>> Guides = new(BuildGuides);

    private static IReadOnlyDictionary<string, string> BuildGuides()
    {
        var sections = new Dictionary<string, List<string>>(StringComparer.Ordinal);
        string? current = null;
        foreach (var raw in SystemPromptGuidance.Split('\n'))
        {
            var line = raw.TrimEnd('\r');
            if (line.Length == 0) continue;
            if (!line.StartsWith("- ", StringComparison.Ordinal))
            {
                current = line;
                sections[current] = new List<string>();
                continue;
            }
            if (current is not null) sections[current].Add(line);
        }

        var plan = new List<string>();
        var word = new List<string>();
        foreach (var bullet in sections["Plan shape, anchors, safety loop"])
            (WordRules.Any(rule => bullet.StartsWith("- " + rule, StringComparison.Ordinal)) ? word : plan).Add(
                bullet.Replace("(the JSON shape of each is in the preview_plan description)",
                    "(get_guide(\"operations\") gives the JSON shape of each)"));

        static string Join(string title, IEnumerable<string> bullets) =>
            title + "\n" + string.Join("\n", bullets) + "\n";

        return new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
        {
            ["word"] = Join("Working with a Word document", word),
            ["powerpoint"] = Join("Working with a PowerPoint deck", sections["Working with a PowerPoint deck"]),
            ["excel"] = Join("Working with an Excel workbook", sections["Working with an Excel workbook"]),
            ["operations"] = "Plan operations\n" + PlanOperations + "\n",
            ["plan"] = Join("Plan shape, anchors, safety loop", plan)
        };
    }

    private AIFunction GuideFunction(AIJsonSchemaCreateOptions schema) =>
        AIFunctionFactory.Create(GetGuide, Opts(schema,
            "get_guide",
            "Return the guidance for one topic as text. topic is \"word\", \"powerpoint\" or \"excel\" for the rules and verbs of that format, " +
            "\"operations\" for the JSON of every plan operation, or \"plan\" for snapshots, anchors, tables and images, templates, comparison and merge. " +
            "Call it with the document's format before the first plan, and whenever a plan needs an operation or rule you have not seen."));
}

public sealed partial class OfficeAgentTools
{
    /// <summary>
    /// The tools of <see cref="OfficeAgentToolProfile.Edit"/>, in the order they are returned;
    /// <c>render_document</c> and <c>render_preview</c> follow when
    /// <see cref="OfficeAgentToolsOptions.Renderer"/> is set.
    /// </summary>
    public static IReadOnlyList<string> EditTools { get; } = new[]
    {
        "get_guide", "list_documents", "open_document", "find_in_document", "preview_plan", "apply_plan", "edit_document"
    };

    /// <summary>
    /// System-prompt guidance to append to <see cref="CorePromptGuidance"/> for
    /// <see cref="OfficeAgentToolProfile.Edit"/>: how its tools fit together.
    /// </summary>
    public const string EditPromptGuidance = """

        Working with the tools
        - When the user names a file you have no id for, open_document(connectionId, source) registers it and returns its inspection in one call. When the user describes a file instead of naming it, find it with list_documents(connectionId, nameContains, recursive) and ask when several match.
        - When you already know the text to change, edit_document(connectionId, source, planJson) applies the plan in one call; a target may name the text directly, { "find": "Acme Corp" }, instead of a paraId. Text that matches more than once fails with ambiguous-anchor and lists the candidates: re-issue with "match": n from that list, or "match": "all" for every one.
        - Otherwise use the ids from open_document: find_in_document for anchors, preview_plan, then apply_plan.
        """;

    private AIFunction[] EditFunctions(OfficeAgentToolsOptions options)
    {
        if (!options.AllowRegistration || !options.AllowConnectionAddressing)
            throw new InvalidOperationException("The Edit tool profile opens documents by source, so it needs registration on (OfficeAgent:AllowRegistration=true in the MCP server) and AllowConnectionAddressing.");
        var all = AsAIFunctions(new OfficeAgentToolsOptions
        {
            AllowRegistration = true,
            AllowConnectionAddressing = true,
            StrictToolSchemas = options.StrictToolSchemas,
            SourceDescription = options.SourceDescription,
            Guidance = OfficeAgentGuidance.OnDemand,
            Renderer = options.Renderer,
            RenderDpi = options.RenderDpi,
            MaximumRenderedPages = options.MaximumRenderedPages
        });
        return EditTools.Concat(new[] { "render_document", "render_preview" })
            .Select(name => all.SingleOrDefault(f => f.Name == name))
            .Where(function => function is not null)
            .ToArray()!;
    }
}
