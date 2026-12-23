using System.Text.Json;
using System.Text.Json.Nodes;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using Microsoft.Extensions.AI;
using OfficeAgent.Abstractions;
using OfficeAgent.Core;
using OfficeAgent.Core.DocumentProviders;

namespace OfficeAgent.AgentFramework;

/// <summary>
/// Controls which tools <see cref="OfficeAgentTools.AsAIFunctions(OfficeAgentToolsOptions)"/>
/// exposes to the agent.
/// </summary>
public sealed class OfficeAgentToolsOptions
{
    /// <summary>
    /// Gets whether the agent may register documents with provider connections and
    /// remove registrations (<c>register_document</c>, <c>remove_document</c>,
    /// <c>open_document</c>, and <c>edit_document</c>), and find the sources to register
    /// (<c>list_documents</c> and <c>find_templates</c>). The
    /// default is <see langword="false"/>: the host pre-registers documents and the
    /// agent only ever sees opaque ids. Enabling this lets the agent hand
    /// provider-relative sources (a path under a filesystem root, or a SharePoint URL
    /// or <c>driveId/itemId</c> pair) to the configured connections; the connection boundary,
    /// extension allow-list, and size limits still apply, and removing a
    /// registration never deletes the underlying content. Creating new documents is a
    /// separate opt-in; see <see cref="AllowCreation"/>.
    /// </summary>
    public bool AllowRegistration { get; init; }

    /// <summary>
    /// Gets whether <c>create_document</c> is exposed. The default is <see langword="false"/>:
    /// authoring a brand-new, agent-named file at a connection root is a capability the
    /// host should choose deliberately, and upgrading the package must not grant it to a
    /// host that only ever opted into registration. Turning it on adds document creation
    /// only - registration and editing are unchanged.
    /// </summary>
    public bool AllowCreation { get; init; }

    /// <summary>
    /// Gets whether the inline-content tools are exposed: <c>create_document_content</c>,
    /// <c>inspect_document_content</c>, and <c>edit_document_content</c>, which take the
    /// document as base64 and hand the edited document straight back. They need no
    /// provider connection at all, which is the point - a host with no storage to offer,
    /// or one whose documents arrive as attachments, can still create and edit.
    /// </summary>
    /// <remarks>
    /// The default is <see langword="false"/>, and deliberately so. These tools move the
    /// whole package through the model's context in both directions: the document is
    /// spelled out in the request, the edited document in the response. That costs tokens
    /// in proportion to file size and puts the complete file - not just the text the
    /// inspect tools already return - in front of the model provider. A host that
    /// configured a storage connection precisely so that documents never travel that way
    /// should leave this off.
    /// </remarks>
    public bool AllowInlineContent { get; init; }

    /// <summary>
    /// Gets whether the tools that address documents by <c>(connectionId, documentId)</c>
    /// are exposed at all - the seven default tools, and the registration and creation tools
    /// the two options above gate. The default is <see langword="true"/>.
    /// </summary>
    /// <remarks>
    /// A host with no provider connections configured sets this to false, so an agent is
    /// not handed <c>inspect_document</c> and friends when there is no connection any call
    /// to them could name. The same reasoning as the plan's verb map: a tool that can only
    /// fail is worse than no tool, because the agent spends a turn discovering that.
    /// </remarks>
    public bool AllowConnectionAddressing { get; init; } = true;

    /// <summary>
    /// Gets whether <c>import_document_content</c> and <c>export_document_content</c> are
    /// exposed: the two tools that move bytes into and out of a connection whose documents
    /// this process holds for the session.
    /// </summary>
    /// <remarks>
    /// They exist because an ephemeral connection has no path or URL to name a document
    /// by, so content has to enter and leave some other way. Everything between those two
    /// points is the ordinary connection-addressed surface, working on a short opaque id -
    /// which is what makes multi-step editing reliable, where passing the whole document
    /// back and forth is not.
    /// </remarks>
    public bool AllowEphemeralDocuments { get; init; }

    /// <summary>
    /// Gets whether every tool parameter is listed as required, including the parameters
    /// that have a default. The default is <see langword="true"/>: OpenAI and Azure OpenAI
    /// strict function calling refuse a schema that leaves any property out of
    /// <c>required</c>.
    /// </summary>
    /// <remarks>
    /// Set it to <see langword="false"/> for a client that asks its user for every required
    /// input the model leaves out and cannot send an empty string, such as Microsoft Copilot
    /// Studio. There a required <c>newName</c> whose default is empty cannot be satisfied,
    /// so <c>apply_plan</c> never runs. With this off, parameters that have a default are
    /// optional and a call that omits one gets the default. Nothing else in the schemas
    /// changes: properties a tool does not define are still refused.
    /// </remarks>
    public bool StrictToolSchemas { get; init; } = true;

    /// <summary>
    /// Gets the sentence <c>register_document</c> and <c>open_document</c> use to say what a
    /// source is, or <see langword="null"/> for the default, which describes filesystem paths
    /// and SharePoint URLs. A host whose connections use other providers names their sources
    /// here, such as an iManage document id or a Box file URL.
    /// </summary>
    public string? SourceDescription { get; init; }

    /// <summary>
    /// Gets which tools are returned. <see cref="OfficeAgentToolProfile.Full"/> (the default)
    /// is every tool the options above enable. <see cref="OfficeAgentToolProfile.Copilot"/>
    /// is a short list of job-shaped tools with flat arguments for Copilot Studio and Microsoft
    /// 365 Copilot; <see cref="AllowRegistration"/> gates its tools that open a file and
    /// <see cref="AllowCreation"/> those that make one, and the inline and session-content
    /// options do not apply. Pair it with <see cref="OfficeAgentTools.CopilotPromptGuidance"/>.
    /// </summary>
    public OfficeAgentToolProfile Profile { get; init; } = OfficeAgentToolProfile.Full;

    /// <summary>
    /// Gets whether the Copilot profile's <c>revise_document</c> and <c>update_workbook</c>
    /// preview instead of saving. Their result then carries a <c>review</c> block (connection,
    /// document id, the plan with every target bound, and the preview receipt's
    /// <c>inputSha256</c>), and nothing is saved until <see cref="OfficeAgentTools.ApplyReviewedPlan"/>
    /// is called with it, as a review view does when the person chooses Apply. Off by default.
    /// It changes only those two tools: the full profile, <c>fill_template</c>, <c>build_deck</c>
    /// and <c>save_attachment</c> behave as before.
    /// </summary>
    public bool ReviewBeforeSave { get; init; }

    /// <summary>
    /// Gets how much guidance the tool descriptions carry. <see cref="OfficeAgentGuidance.Full"/>
    /// (the default) keeps every operation's example in <c>preview_plan</c>; pair it with
    /// <see cref="OfficeAgentTools.SystemPromptGuidance"/>. <see cref="OfficeAgentGuidance.OnDemand"/>
    /// shortens <c>preview_plan</c> and the inline-content tools to a few examples and adds
    /// <c>get_guide</c>, which returns the rest by topic; pair it with
    /// <see cref="OfficeAgentTools.CorePromptGuidance"/>. The Copilot profile is not affected.
    /// </summary>
    public OfficeAgentGuidance Guidance { get; init; } = OfficeAgentGuidance.Full;

    /// <summary>
    /// Gets the renderer behind <c>render_document</c> and <c>render_preview</c>, or
    /// <see langword="null"/> (the default) for no render tools. The full and Edit profiles
    /// publish them; the Copilot profile does not.
    /// </summary>
    public IDocumentRenderer? Renderer { get; init; }

    /// <summary>Gets the resolution the render tools use, 36 to 300. Defaults to 96 DPI.</summary>
    public int RenderDpi { get; init; } = 96;

    /// <summary>Gets how many page images one render call returns at most, 1 to 10. Defaults to 3.</summary>
    public int MaximumRenderedPages { get; init; } = 3;
}

/// <summary>
/// Projects <see cref="OfficeAgentClient"/> as Microsoft.Extensions.AI tools that
/// address documents by an opaque, provider-assigned id. The host registers documents
/// with a provider connection (<see cref="OfficeAgentClient.RegisterAsync"/>),
/// receives a <see cref="DocumentReference"/>, and the LLM drives inspect /
/// find / preview / apply by <c>(connectionId, documentId)</c>. The agent never
/// sees credentials or absolute storage locations; by default it cannot register
/// documents, escape the connection, or delete content the provider only
/// references. Hosts that want the agent to manage its own registrations opt in
/// via <see cref="OfficeAgentToolsOptions.AllowRegistration"/>; creation is a
/// separate opt-in through <see cref="OfficeAgentToolsOptions.AllowCreation"/>.
/// </summary>
public sealed partial class OfficeAgentTools
{
    private const string RegexTimeoutMessage =
        "The regular expression exceeded the search time limit. Use a simpler pattern or a literal search.";

    /// <summary>
    /// Every tool response is camelCase. Before 1.0 this serializer had no naming policy, so
    /// anonymous wrappers written in camelCase came out camelCase while the typed records nested
    /// inside them came out PascalCase, and one inspect_document payload carried both. Casing is
    /// now a property of the options rather than of how a payload happened to be built. Enums
    /// are written as names for the same reason: a response that happens to carry a typed enum
    /// must not report it as a number.
    /// </summary>
    internal static readonly JsonSerializerOptions Json = new()
    {
        WriteIndented = false,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new JsonStringEnumConverter() }
    };

    /// <summary>
    /// Discovery is read by a model, so its enums are written as names. A format reported
    /// as <c>2</c> tells an agent nothing it can act on. Property names are camelCase, like
    /// every other tool response.
    /// </summary>
    internal static readonly JsonSerializerOptions CapabilityJson = new()
    {
        WriteIndented = false,
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        Converters = { new JsonStringEnumConverter() }
    };

    /// <summary>
    /// The one JSON reader for plans and workflow requests on every agent surface, MCP included.
    /// Internal rather than private so the wire-contract baseline reads these exact options
    /// instead of a copy that could drift from them.
    /// </summary>
    internal static readonly JsonSerializerOptions PlanJson = new()
    {
        PropertyNamingPolicy = JsonNamingPolicy.CamelCase,
        PropertyNameCaseInsensitive = true,
        UnmappedMemberHandling = JsonUnmappedMemberHandling.Disallow,
        Converters = { new JsonStringEnumConverter(allowIntegerValues: false) }
    };

    internal static readonly AIJsonSchemaCreateOptions StrictSchemaOptions = new()
    {
        TransformOptions = new AIJsonSchemaTransformOptions
        {
            RequireAllProperties = true,
            DisallowAdditionalProperties = true
        }
    };

    /// <summary>
    /// The schemas <see cref="OfficeAgentToolsOptions.StrictToolSchemas"/> selects when it is
    /// off: identical except that a parameter with a default is not listed as required.
    /// </summary>
    internal static readonly AIJsonSchemaCreateOptions RelaxedSchemaOptions = new()
    {
        TransformOptions = new AIJsonSchemaTransformOptions
        {
            DisallowAdditionalProperties = true
        }
    };

    private readonly OfficeAgentClient _client;
    private readonly IConnectionAccessPolicy _connectionAccess;
    private readonly ITrustedPrincipalAccessor _principalAccessor;

    /// <summary>Initializes the tool projection over an <see cref="OfficeAgentClient"/>.</summary>
    public OfficeAgentTools(
        OfficeAgentClient client,
        IConnectionAccessPolicy? connectionAccess = null,
        ITrustedPrincipalAccessor? principalAccessor = null)
    {
        _client = client ?? throw new ArgumentNullException(nameof(client));
        _connectionAccess = connectionAccess ?? new AllowAllConnectionAccessPolicy();
        _principalAccessor = principalAccessor ?? new AnonymousPrincipalAccessor();
    }

    /// <summary>
    /// Gets where the Copilot profile's <c>revise_document</c> and <c>update_workbook</c>
    /// remember their saves for <see cref="RecentSaveWindow"/>. A call identical to one saved in
    /// that window, made by the same user on the same source, while the document is still as that
    /// save left it, is a retry: it is answered with the first result, marked
    /// <c>alreadySaved</c>, and nothing is applied again. The default keeps them in this process;
    /// give every instance the same shared store when several run behind a load balancer.
    /// </summary>
    /// <remarks>Set to <see langword="null"/> for the default.</remarks>
    public IRecentSaveStore? RecentSaves
    {
        get => _recentSaves;
        init => _recentSaves = value ?? new InMemoryRecentSaveStore();
    }

    private readonly IRecentSaveStore _recentSaves = new InMemoryRecentSaveStore();

    /// <summary>How long a save is remembered for <see cref="RecentSaves"/>.</summary>
    public static readonly TimeSpan RecentSaveWindow = TimeSpan.FromMinutes(15);

    /// <summary>
    /// Gets whether <c>preview_plan</c>, <c>apply_plan</c> and <c>edit_document</c> refuse a
    /// plan that does not carry the snapshot from inspection. The default is
    /// <see langword="false"/>.
    /// </summary>
    /// <remarks>
    /// <para>
    /// A plan that carries the snapshot it was built against is refused with
    /// <c>stale-snapshot</c> once the document has changed, which covers two cases an agent
    /// cannot tell apart from the inside: a colleague edited the document after it was
    /// inspected, and the same plan was already applied - for example, when a timed-out call
    /// is retried and the first attempt had in fact been saved. Without the snapshot the
    /// retry is applied again, and an appended row is appended twice.
    /// </para>
    /// <para>
    /// The engine does not add the snapshot for the caller, so this protection holds only
    /// while the model remembers to copy it. Turning this on makes it hold regardless: a plan
    /// without a non-empty <c>snapshot.eTag</c> is refused with <c>snapshot-required</c>
    /// before the document is read, and nothing is written. Tools that create documents or
    /// return edited content inline, rather than editing a stored document in place, are
    /// not affected.
    /// </para>
    /// <para>
    /// The Copilot profile's <c>revise_document</c> and <c>update_workbook</c> build their plan
    /// inside the call, so a retried call would bind a new plan to the new snapshot. Under this
    /// setting they refuse with <c>snapshot-required</c>, unless
    /// <see cref="OfficeAgentToolsOptions.ReviewBeforeSave"/> is on: then they preview, and the
    /// person's Apply carries the previewed snapshot.
    /// </para>
    /// </remarks>
    public bool RequirePlanSnapshot { get; init; }

    /// <summary>
    /// Gets whether a document may be made from a template only when the template carries a
    /// Microsoft Purview sensitivity label. A label is kept on every save, so a document made
    /// from a labelled template is labelled too. A template without one is refused with
    /// <c>sensitivity-label-required</c> before anything is written. Off by default.
    /// </summary>
    public bool RequireSensitivityLabel { get; init; }

    /// <summary>Tests a capability for connection discovery without disclosing a denial.</summary>
    public ValueTask<bool> CanAccessConnectionAsync(
        string connectionId,
        ConnectionCapability capability,
        CancellationToken cancellationToken = default) =>
        _connectionAccess.IsAllowedAsync(
            _principalAccessor.Principal, connectionId, capability, cancellationToken);

    /// <summary>
    /// Describes which connections can be listed and where their templates are, for a host
    /// building its own connection discovery. Like <see cref="OfficeAgentClient.DescribeListings"/>
    /// it applies no access policy; filter with <see cref="CanAccessConnectionAsync"/>.
    /// </summary>
    public IReadOnlyList<ConnectionListing> DescribeListings() => _client.DescribeListings();

    /// <summary>
    /// Describes what this caller can actually do: the engine's formats, verbs, wire
    /// versions and ceilings, plus only the connections this principal may use and only
    /// the capabilities they hold on each.
    /// </summary>
    /// <remarks>
    /// A connection the caller cannot touch at all is dropped rather than listed as
    /// denied, so the result never discloses that it exists. The engine half comes
    /// straight from the client, so discovery and validation cannot disagree.
    /// </remarks>
    public async Task<EngineCapabilities> DescribeCapabilitiesAsync(
        CancellationToken cancellationToken = default)
    {
        var engine = _client.DescribeCapabilities();
        var visible = new List<ConnectionCapabilities>();

        foreach (var connection in engine.Connections)
        {
            var allowed = new List<string>();
            foreach (ConnectionCapability capability in Enum.GetValues(typeof(ConnectionCapability)))
            {
                if (await CanAccessConnectionAsync(connection.ConnectionId, capability, cancellationToken)
                        .ConfigureAwait(false))
                    allowed.Add(capability.ToString());
            }

            if (allowed.Count == 0) continue;

            allowed.Sort(StringComparer.Ordinal);
            visible.Add(new ConnectionCapabilities
            {
                ConnectionId = connection.ConnectionId,
                Provider = connection.Provider,
                Allowed = allowed,
                CalculatesFormulas = connection.CalculatesFormulas
            });
        }

        return new EngineCapabilities
        {
            Contracts = engine.Contracts,
            Formats = engine.Formats,
            Limits = engine.Limits,
            RenderingAvailable = engine.RenderingAvailable,
            RequiresInspection = engine.RequiresInspection,
            FormulaCalculation = engine.FormulaCalculation,
            Connections = visible
        };
    }

    /// <summary>Serializes <see cref="DescribeCapabilitiesAsync"/> for a model-facing tool.</summary>
    public Task<string> DescribeCapabilities(CancellationToken cancellationToken = default)
        => SafeAsync(async () =>
            JsonSerializer.Serialize(
                await DescribeCapabilitiesAsync(cancellationToken).ConfigureAwait(false), CapabilityJson));

    /// <summary>
    /// System-prompt guidance to concatenate into the agent's instructions. Teaches
    /// the model the <c>(connectionId, documentId)</c> contract, the safety loop,
    /// and the structured-error vocabulary the tools surface.
    /// </summary>
    public const string SystemPromptGuidance = """
        You are editing Microsoft Office documents through the OfficeAgent tools - a Word document (.docx), PowerPoint deck (.pptx), or Excel workbook (.xlsx). inspect_document reports which format it found.

        Document addressing
        - Storage connections are host-configured and so is each document's registration. The host gives you an OPAQUE, provider-assigned documentId for every document you are allowed to work with; the connection-addressed document tools address it as (connectionId, documentId). Never invent a documentId, and never pass a filename or path as one. Do not ask the user to paste file bytes into the conversation; if a tool whose name ends in _content is available, that tool - and only that tool - takes the document as base64, and its own section below says how.
        - The connectionId and documentId are already in your instructions or in the conversation context. NEVER ask the user for them - the user does not know or manage these values. If a request mentions "the document", it means the current document you were given; start working with it immediately.
        - apply_plan returns outputDocumentId, outputName, and outputContentType for the saved revision. Use outputDocumentId as the next call's documentId if you keep editing. When the work is complete, tell the user the document is ready; the host retrieves its bytes and presents the download or attachment. Do not place document base64 in the final response.
        - Saving edits the document in place (saveMode "Replace", the default), so outputDocumentId is the same id you passed in. If the user wants the original kept, pass saveMode "NewVersion" to write a sibling revision instead, and tell them where the result landed.
        - After any write call, decide storage state from writeOutcome, not from committed alone. committed means use the returned output. notWritten means storage was not changed. unknown means the provider may have accepted the bytes; writtenNotRegistered means it did accept them but registration failed. For unknown or writtenNotRegistered, do not retry blindly and do not tell the user the document is unchanged: preserve possibleOutput and ask the host/operator to reconcile its name and expectedSha256 first.

        Plan shape, anchors, safety loop
        - Plan body is { "snapshot": { "eTag": "<snapshot from inspect_document>" }, "operations": [ ... ] }. Copy the scalar snapshot string returned by inspect_document into snapshot.eTag to detect drift in Word body/header/footer/footnote/endnote XML, PowerPoint slide/notes XML, or Excel workbook, worksheet, table and note XML. It does not cover properties, Word comments, sections, media/image bytes, masters, layouts, or Excel styles, charts and pivot tables; their anchors and provider version checks still apply. Omit snapshot only deliberately. Omit contractVersion for legacy 0.2 behavior, or set it to exactly "0.2". Other values fail with contract-mismatch.
        - Available operations (the JSON shape of each is in the preview_plan description): Word and PowerPoint use the document operations below; decks additionally support insertChart/updateChart; workbooks support setCell, appendTableRows, comment Add/Remove on a cell, and setProperty on core document properties. These are plan operations inside preview_plan/apply_plan, not separate tools.
        - populate_template_batch resolves named slots and repeating Word rows into plans and saves one independent output per item. compare_documents reads two Word documents and returns a snapshot-bound redline plan only when every detected change is covered; preview that plan before applying it to the original.
        - preview_document_merge assembles ordered whole Word documents in memory and returns a separate merge plan plus compatibility diagnostics. Pass that complete plan to merge_documents when available. A merge creates a new document and never edits its sources. It does not reconcile independently edited versions. Respect unsupported-content diagnostics and do not substitute a text-only copy.
        - Call inspect_document or find_in_document before building a plan to obtain anchor ids; never invent paragraph ids, occurrence numbers, content-control tags, or node paths.
        - Tables and images only appear in inspect_document.nodes, never in the paragraphs list. Copy the path from there rather than composing one: Word uses "table#N"/"image#N", a deck uses "table#{slideId}/{shapeId}"/"image#{slideId}/{shapeId}". To recognise table content, look for paragraphs whose `in` field matches a table path.
        - Preview before you apply. If preview reports stale-snapshot, re-inspect and rebuild. If preview reports expect-mismatch, the document drifted - re-inspect/find that operation. If preview reports revision-overlap, the edit spans somebody else's pending tracked change: resolve that revision first with a revision operation, re-inspect, then reissue the edit, or target a narrower span that lies wholly inside or wholly outside it.
        - Change mode: in a Word document default to "Tracked" unless the user explicitly approves direct edits. "mode" is not only for changeText - it belongs on every verb that changes content (insert, insertParagraphs, removeParagraph, insertTable, removeTable, the table row/column verbs including repeatTableRow, insertImage, removeImage, format, fill, insertBreak, note), and Word tracks all of them when it is omitted. A tracked structural edit is a real redline: an added paragraph and its paragraph mark come back as insertions, a removed row stays in place struck through until someone accepts it, and a format records what it replaced. A PowerPoint deck has no tracked-changes representation and REFUSES mode "Tracked" on any of these, so use "Direct" there and say that edits to a deck cannot be redlined; add a comment if the change needs to be flagged for review.
        - Translating or rewriting a document: work paragraph by paragraph, so headings, lists, tables, headers and footers keep their structure and styles. A paragraph whose words differ in formatting has a markedText in inspect_document, such as "Payment is due within <1>30 days</1> of invoice." Rewrite it keeping each <n>…</n> around the words that should carry that formatting - wherever the translation puts them - and send it as withMarked with expect set to the paragraph's full text: { "op": "changeText", "target": { "paraId": "w14:…", "expect": "Payment is due within 30 days of invoice." }, "withMarked": "Betaling binnen <1>30 dagen</1> na factuurdatum." }. A paragraph without markedText takes a plain "with". Leave paragraphs that are only numbers, codes or names as they are. In a workbook, setCell the text cells and leave formulas alone.
        - To delete text, use changeText with an empty "with": { "op": "changeText", "target": { "paraId": "w14:…", "expect": " unless terminated earlier" }, "with": "", "mode": "Tracked" }. Under Tracked it is one deletion a reviewer can accept or reject. Include the space next to the deleted words in expect so the sentence keeps one space. There is no separate delete verb; to remove a whole paragraph use removeParagraph.
        - A tracked changeText marks the whole expect as deleted and the whole with as inserted. Add "granularity": "Minimal" to mark only the words that differ, so a reviewer sees ~~thirty~~ forty-five rather than a retyped clause, and adding words is a pure insertion. If a change's warning says it fell back to Span, the words to delete carried different formatting and the whole expect was marked.
        - Reviewing an existing Word redline: inspect_document.nodes lists every revision (kind "revision") with its author and date, under paths like "ins#7", "del#7", "markIns#7" (a paragraph split), "rowIns#7"/"rowDel#7", "cellIns#7"/"cellDel#7", and "runFormat#7"/"paraFormat#7" (formatting changes). Resolve them with { "op": "revision", "target": { "kind": "revision", "path": "…" }, "action": "Accept" | "Reject" } - "all" takes every revision in the document and "author:<name>" takes one person's.
        - Editing a document that already has tracked changes: inspect_document and find_in_document show the text as it would read if every pending change were accepted, so pending insertions are visible and pending deletions are not. An edit clear of the existing revisions, or wholly inside one pending insertion, is applied normally. An edit that spans a pending deletion, or reaches out of one revision into ordinary text, is refused with revision-overlap and nothing is written, because the resulting redline would no longer reject back to the original text. Resolving somebody else's revision is always an explicit revision operation, never a side effect of an edit.
        - Word comments are a conversation, not a write-only log: inspect_document.nodes lists each one (kind "comment") with its author, its text, whether it is resolved, and which comment it replies to. Answer one with action "Reply", close it with "Resolve", delete it with "Remove". Read the open comments before editing a document under review - they usually say what the edit should be.
        - Reject operations that need a renderer (pagination, field recalculation); explain the limitation instead.
        - An image behind the content is backgroundImage, not insertImage: { "op": "backgroundImage", "base64Bytes": "iVBORw0KGgo...", "imageType": "png", "opacity": 0.2 }. On a deck a slide target paints one slide and no target paints every slide; in Word there is no target and the image repeats on every page. ALWAYS set opacity for a photograph behind text - at full strength almost any image destroys the contrast the text needs, and 0.1-0.3 is the usable range. Supply no image at all to take an existing background away. A flat colour is format with fillColor instead, and a picture IN the text is still insertImage.
        - Real list numbering (Word only): { "op": "format", "target": {…}, "listStyle": "clause", "listLevel": 0, "listId": 0 }. listStyle is bullet, decimal (1./a./i.), clause (1./1.1/1.1.1) or none. listLevel is 0-8. NEVER type the number into the text as well - Word draws it, and a paragraph reading "1. Connect the drive" in a numbered list comes out as "1. 1. Connect the drive". Paragraphs sharing a listStyle AND a listId are one running sequence; a different listId starts a separate one, which is how a second chapter restarts its steps at 1. This is what makes an inserted clause renumber the rest. To continue a list the document already has - a template's clause numbering - use "numberingId": N from an inspect_document node of kind "list" (path "list#N") instead of listStyle, so the new paragraph joins that sequence rather than starting a look-alike.
        - Word page geometry: { "op": "pageSetup", "paperSize": "A4", "orientation": "Landscape", "marginTopTwips": 720 }. Measurements are twips - 1440 to the inch - matching the indents and spacing on format. paperSize is A3, A4, A5, Letter, Legal, Tabloid or Executive; give pageWidthTwips/pageHeightTwips instead for anything else, never both. No target sets the document's final section - the whole document until something splits it; a paragraph target sets the section that paragraph belongs to. Margins you do not name keep their current value.
        - Word breaks: { "op": "insertBreak", "target": {…}, "kind": "Page", "position": "After" }. kind is Page, Column, SectionNextPage, SectionContinuous, SectionEvenPage or SectionOddPage. The break lands in a paragraph of its own, so removing it later is removing one paragraph. A landscape run of pages in the middle of a portrait report is insertBreak twice and then pageSetup targeting a paragraph between them. Use format's pageBreakBefore instead when the page must keep starting at a given paragraph however the text above it changes.
        - Word footnotes and endnotes: { "op": "note", "target": { "paraId": "w14:…", "expect": "thirty days" }, "kind": "Footnote", "text": "Subject to clause 8.2." } puts the reference right after that text, or at the end of the paragraph when expect is empty. Word owns the numbering, so a note added in the middle renumbers the rest - never type a superscript number into the text yourself. Existing notes appear in inspect_document.nodes as kind "note" with paths "footnote#1"/"endnote#1"; rewrite one with action "Update" or delete it with action "Remove". A note's body is also an ordinary paragraph (location "footnote"/"endnote"), so changeText and format edit it in place.
        - Word running heads: { "op": "headerFooter", "header": "Northwind Traders", "footer": "Confidential", "showPageNumber": true, "alignment": "edges" }. alignment "edges" puts the text left and the page number right on one line; otherwise left/center/right. The page number is a field, so it stays right as the document grows. differentFirstPage:true gives the first page its own header and footer, which is how a cover page keeps the running head off it - then write that page's own with scope "firstPage" (scope is default, firstPage or evenPage). Clear either with an empty string. showSlideNumber/showFooter/dateTime are deck-only and are REFUSED here.

        Working with a PowerPoint deck
        - Each slide is one outline entry. Paragraph ids read "slide{slideId}/shape{shapeId}/p{n}", with "notes/..." for speaker notes and ".../r{row}c{col}/..." inside a table cell.
        - A slide has no text flow, so insertTable, insertImage, and an added comment target the SLIDE - { "kind": "slide", "path": "slide#256" } - not a paragraph. Resolve a comment with { "op": "comment", "action": "Resolve", "target": { "kind": "comment", "path": "comment#256/{id}" } }.
        - Only these verbs work on a deck: setProperty (core document properties only), changeText, insert, format, fill, copyStyles, clearStyles, insertTable, removeTable, insertTableRows, removeTableRows, insertTableColumns, removeTableColumns, insertImage, removeImage, replaceImage, backgroundImage, insertShape, removeShape, insertMedia, insertChart, updateChart, comment, section, headerFooter, transition, animate, insertSlide, removeSlide, moveSlide, duplicateSlide.
        - Native charts: insertChart targets a slide and takes kind ClusteredColumn, Bar, Line, or Pie, categories, numeric series, title, showLegend, description, and pixel placement. It creates an editable chart with an embedded workbook. updateChart targets a chart node and only edits charts OfficeAgent created.
        - Slide transitions: { "op": "transition", "effect": "push", "direction": "up", "durationMs": 700 }. No target applies it to every slide, which is PowerPoint's "Apply To All"; a slide target sets just that one. effect "none" removes it. Set advanceAfterMs for a self-running deck and advanceOnClick:false to stop clicks skipping ahead.
        - Shape animations target a SHAPE node: { "op": "animate", "target": { "kind": "shape", "path": "shape#257/2" }, "effect": "fade", "kind": "Entrance", "trigger": "OnClick", "durationMs": 600 }. trigger is OnClick, WithPrevious or AfterPrevious and decides where the effect lands in the slide's sequence - a new click step, alongside the previous effect, or straight after it. Effects play in the order you send the operations. effect "none" removes that shape's animations.
        - Available animations: appear, fade, wipe, blinds, checkerboard, circle, diamond, dissolve, plus, randomBar, split, wedge, wheel, box. Fly-in, zoom, grow and motion paths are NOT available - they need interpolated properties rather than a filter - and are refused rather than approximated. Say so plainly if the user asks for one.
        - Footer, slide number and date: { "op": "headerFooter", "footer": "Confidential", "showSlideNumber": true, "showDateTime": true }. No target applies it to every slide, which is PowerPoint's "Apply to All"; a slide target changes just that one, which is how you keep the title slide clean. showFooter:false removes the placeholder rather than blanking it. Omitting dateTime gives an auto-updating date; supplying a string pins it. A slide has NO header - PresentationML puts headers on notes and handout pages only, which is why PowerPoint greys that box out on the Slide tab.
        - Embedded video and audio: { "op": "insertMedia", "target": { "kind": "slide", "path": "slide#257" }, "kind": "Video", "base64Bytes": "...", "mediaType": "mp4", "widthPx": 480, "heightPx": 270 }. mediaType is mp4/m4v/mov/wmv/avi for video and mp3/m4a/wav/wma for audio, and must agree with "kind" or the operation is refused. The bytes travel inside the deck so it still plays when mailed on. posterBase64 sets the frame shown before playback. Clips appear in inspect_document.nodes as kind "media"; remove one with removeShape on the matching shape path.
        - Template slots: a deck has no content controls, so a fillable slot is the SHAPE NAME a template sets (PowerPoint's Selection Pane shows them). They arrive in inspect_document.contentControls with kind "shapeName". Fill one by name: { "op": "fill", "target": { "tag": "ClientName" }, "value": "Northwind Traders" }. A name used on more than one slide comes back as ambiguous-anchor; qualify it as "slide256/ClientName".
        - copyStyles makes one line look like another and clearStyles strips direct formatting so the layout's own styling shows again: { "op": "clearStyles", "target": { "paraId": "slide257/shape3/p0", "expect": "" }, "scope": "all" }. scope is "run", "paragraph" or "all". Only direct a:pPr/a:rPr travel - the layout and master are never touched.
        - Sections are the named slide groups in the thumbnail pane: { "op": "section", "action": "Add", "name": "Financials", "target": { "kind": "slide", "path": "slide#257" } } starts one at that slide. "Rename" and "Remove" target a section node from inspect_document.nodes; removing a section keeps its slides. Sections follow the deck automatically as slides are added, moved, copied and removed - you never maintain them by hand.
        - Slides: insertSlide adds one, and several in one plan is how you author a whole deck. { "op": "insertSlide", "slide": { "layout": "titleAndContent", "title": "FY27 Priorities", "body": ["Finish the migration", "Rebuild the pipeline"], "notes": "Do not commit to a date." } }. Layouts are title, titleAndContent, sectionHeader, titleOnly, blank, or the name of one of the deck's own layouts as inspect_document lists them under layouts (a company template's "Two Column With Logo"); write "master/layout" when two masters share a name. Omit "layout" and one is chosen from what you supply. A slide on a named layout gets every placeholder the layout has, empty except for the title and the first text placeholder; re-inspect and fill the others with changeText (expect "") after applying. Position defaults to the end of the deck - use "position": "Start"/"Before"/"After" with a slide target to place it elsewhere.
        - removeSlide, moveSlide and duplicateSlide take a slide target: { "op": "moveSlide", "target": { "kind": "slide", "path": "slide#259" }, "position": "After", "relativeTo": "slide#256" }. duplicateSlide defaults to landing right after the original. Removing the deck's only slide is refused, because PowerPoint cannot open a deck with none.
        - A slide added in one plan cannot be edited by a later operation in that SAME plan - its id does not exist until the plan is applied. Set its text through insertSlide's own title/body/notes, or apply, re-inspect, then edit.
        - format on a deck covers bold, italic, underline, sizeHalfPoints, fontFamily, color, highlight and alignment on text; widthPx/heightPx on an image; xPx/yPx/widthPx/heightPx, fillColor, lineColor, lineWidthPx and verticalAlignment on a shape; and fillColor on a slide. Word-only measures (styleId, indents, spacing, borders) are refused rather than ignored. Anchor the span you want styled, or use an empty "expect" to style a whole paragraph.
        - To write into an empty placeholder - the state a newly created deck's title is in - use changeText with an empty expect: { "op": "changeText", "target": { "paraId": "slide256/shape2/p0", "expect": "" }, "with": "Quarterly Review", "mode": "Direct" }. That still verifies the paragraph is blank, so it fails rather than overwriting text that drifted in.
        - Add a bullet or line to text that is already there with insert, targeting the paragraph it goes next to: { "op": "insert", "target": { "paraId": "slide257/shape3/p1", "expect": "Rebuild the pipeline" }, "position": "After", "text": "Hold headcount flat", "level": 1 }. It inherits the neighbour's bullet and run styling; "level" (0-8) makes it a sub-bullet. styleId is Word-only and refused here.
        - IMPORTANT: a slide paragraph id is positional, so inserting renumbers every later paragraph in the SAME shape. A plan that inserts and then addresses that shape at the same or a higher p-index is refused with operation-conflict. Apply the insert, re-inspect, then send the rest as a second plan. Earlier paragraphs, other shapes and other slides are unaffected.
        - Shapes: insertShape adds a free-standing text box to a slide - { "op": "insertShape", "target": { "kind": "slide", "path": "slide#257" }, "text": ["Draft"], "xPx": 40, "yPx": 620, "widthPx": 420, "heightPx": 50 }. Text belonging in the title or body should go through the placeholders instead. removeShape deletes any shape by its { "kind": "shape", "path": "shape#{slideId}/{shapeId}" } node; removing a placeholder is refused because the layout would re-offer it empty and the slide would look unchanged.
        - Move, resize or paint ANY shape - text box, table, picture - with format on its shape node: { "op": "format", "target": { "kind": "shape", "path": "shape#257/4" }, "xPx": 120, "yPx": 560, "widthPx": 700, "heightPx": 44, "fillColor": "FFF2CC", "lineColor": "7F6000" }. Shape formatting does not style the text inside it; target a paragraph for that.

        Working with an Excel workbook
        - inspect_document returns worksheets and up to maximumCells populated cells. Each cell anchor carries a durable sheetId plus an A1 address. Pass sheetId and range to inspect only the needed rectangle.
        - setCell writes a scalar or a formula: { "op": "setCell", "target": { "sheetId": 7, "address": "B2" }, "value": "42" } or use "formula": "SUM(B2:B8)". OfficeAgent clears the cached result and asks Excel to recalculate on open. On a connection that calculates formulas (calculatesFormulas in describe_capabilities), the preview_plan/apply_plan result has a calculation section: each formula's value, the formulas left notCalculated and why, and newErrors. Fix a new #DIV/0!, #REF! or #N/A it lists rather than leaving it; such a plan may be refused with formula-error.
        - appendTableRows targets a spreadsheetTable node from inspection and requires one value per table column. It refuses to overwrite populated cells below the table and preserves other worksheet content.
        - Excel comments are legacy cell notes. Add one with a cell target and action Add; remove one with the cellComment node returned by inspection and action Remove.
        """;

    /// <summary>
    /// System-prompt guidance to append to <see cref="SystemPromptGuidance"/> when the
    /// host turns on <see cref="RequirePlanSnapshot"/>.
    /// </summary>
    public const string SnapshotRequiredPromptGuidance = """

        Required snapshot
        - This host refuses a plan without its snapshot. Call inspect_document first and copy its snapshot into snapshot.eTag in every plan you preview or apply, including a plan you rebuild after stale-snapshot or version-conflict.
        - A plan refused with snapshot-required changed nothing: inspect the document, copy the snapshot into the plan, and send it again.
        - edit_documents is not offered here, because one plan cannot carry each document's snapshot. Edit each document with edit_document instead.
        """;

    /// <summary>
    /// System-prompt guidance to append to <see cref="SystemPromptGuidance"/> when the
    /// host enables <see cref="OfficeAgentToolsOptions.AllowRegistration"/>.
    /// </summary>
    public const string RegistrationPromptGuidance = """

        Document registration
        - register_document(connectionId, source) registers an existing document with a host-configured connection and returns its opaque documentId. The source is connection-specific: a path under a filesystem connection's root, or the document's URL or id in the connection's store, such as a SharePoint/OneDrive URL or "driveId/itemId" pair. The register_document description says what each configured connection accepts. Never pass credentials.
        - remove_document(connectionId, documentId) removes the registration only - the underlying file is never deleted. Remove temporary registrations you made with register_document once the work is done, but keep the final document's output registration until the host has delivered it.
        - Register a document only when the user names a file the host has not already given you an id for; otherwise use the ids you were given.

        Working from a source in one call
        - open_document(connectionId, source) = register_document + inspect_document. Prefer it when the user names a file you have no id for and you need to see the document.
        - edit_document(connectionId, source, planJson) = register_document + find + apply_plan. Prefer it when you already know the text to change; it returns sourceDocumentId for follow-up work.
        - In edit_document a target may name text directly - { "find": "Acme Corp" } - instead of a paraId, so no lookup call is needed. Text matching more than once fails with "ambiguous-anchor" and lists the candidates: re-issue with { "find": "Acme Corp", "match": 2 } (zero-based) or use more surrounding text. Never guess a match index; use the one the error listed.
        - { "find": "Acme Corp", "match": "all" } means every match, including those in headers, footers and notes: the operation is repeated for each one. find ignores case and matches inside words unless the target adds "caseSensitive": true or "wholeWord": true.
        - refresh_document(connectionId, source, workbookSource) updates a report or deck from a workbook through the bindings it carries (nodes and content controls named "xl:<range>"). The first time, link each number, table and chart with bindData in an edit_document or apply_plan call - inspect the workbook first and use its sheet names, defined names (definedNames) or table names. After that, each month is one refresh_document call: preview=true, show the user the bindings, then run it again without preview, with saveMode "NewVersion" if they want last month's copy kept.
        - edit_documents(connectionId, sources, planJson) applies one plan to up to 100 documents: list the folder, preview=true first, show the user the summary, then run it again without preview. Each document saves on its own, so a failure in one leaves the rest done; report the failed and unchanged ones by name.
        - When the user describes a document instead of naming its file ("last quarter's board deck"), find it with list_documents(connectionId, nameContains, recursive) rather than guessing a path, and pass the source it returns to open_document or edit_document. Ask when several match.
        - Reach for the single-purpose tools when the composites do not fit: an id you already hold, a plan you want to preview before applying, or targets that need regex search (find_in_document, then paraId targets).
        """;

    /// <summary>
    /// System-prompt guidance to append when document-creation tools are exposed.
    /// </summary>
    public const string CreationPromptGuidance = """

        Creating a document
        - create_document(connectionId, name, planJson) creates and registers a new document and returns outputDocumentId. name is a bare file name, never a path; an existing name is not overwritten. The extension picks the format: .docx makes Word, .pptx PowerPoint, and .xlsx Excel.
        - populate_template_batch(connectionId, documentId, requestJson) creates bounded, independent outputs from one registered template. Use unique content-control tags or PowerPoint shape names for scalar values; repeating {{Field}} rows are Word-only. Each item returns its own receipt and diagnostics.
        - Pass "" for an empty document. An initial plan is applied in memory before storage. The empty starting anchor differs by format: a Word document has one empty paragraph at { "paraId": "auto-0000", "expect": "" }; a deck has one empty title placeholder at { "paraId": "slide256/shape2/p0", "expect": "" }. When unsure, create with planJson "" and then inspect_document.
        - planJson accepts a bare operations array [ … ] as well as { "operations": [ … ] }.
        - Plan-validation errors mean nothing was written. A provider or cancellation error can occur after storage accepted the file, so do not retry the same name; report the possibly unregistered file name to the host/operator for recovery.

        Start from the organization's template
        - Before creating any document - an invoice, a letter, a proposal, a deck - call find_templates with the format and a word from the request ("invoice"), and again without nameContains if nothing matches. When one fits, pass its connectionId and source to create_document as templateConnectionId and templateSource; the new document starts as a copy of the template and the template itself is never changed. Prefer an organization template, then workgroup, then personal, then one in a connection's templates folder. When several fit equally, ask the user which one; when none fits, say so before creating a blank document.
        - A Word or Excel template already carries the layout, styles and boilerplate. Inspect the new document and fill what is there - content controls and named shapes with fill, existing tables with fillTable, existing text with changeText - and use the template's own style names (styleId) for anything you add, instead of formatting text by hand.

        Building a deck from a template
        - Reuse the template's own slides rather than drawing new ones. Inspect the deck first: each example slide shows a layout and what sits on it - a chart, a table, a picture, a bullet list.
        - For every slide you need, duplicateSlide the example that already looks right, then change what is on the copy: text with changeText or fill, tables with fillTable, charts with setChartData (it keeps the chart's type, colours and layout), pictures with replaceImage (it keeps the frame's position, size and crop). Insert a new chart, table or picture only when the template has nothing similar, and insertSlide with one of the deck's own layout names when no example slide fits.
        - A slide duplicated in one plan cannot be edited in that same plan. Duplicate, move and remove slides in a first plan, apply it, inspect again, then change the copies in a second plan.
        - Remove the template's example slides you did not use, so the finished deck holds only your slides.
        - Some content cannot be changed in place: fillTable refuses a table with merged cells, setChartData refuses scatter and bubble charts, and SmartArt and other diagrams cannot be edited. Tell the user which slide needs a manual touch rather than rebuilding it from scratch.
        """;

    /// <summary>
    /// System-prompt guidance to append when the inline-content tools are exposed. It
    /// carries the exception to the document-addressing rules above, because those rules
    /// assume every document has a connection behind it and these tools have none.
    /// </summary>
    public const string InlineContentPromptGuidance = """

        Working on documents passed in as content
        - create_document_content(name, planJson), inspect_document_content(contentBase64), and edit_document_content(contentBase64, planJson) work on a document you hold the bytes of. They take NO connectionId and NO documentId, and nothing is stored: the base64 they return is the only copy of the result.
        - This is the exception to "never put document bytes in the conversation". It applies to THESE tools only: when a connection-addressed tool would do, use it instead, because it does not spend context on the file.
        - The loop is: create_document_content or the caller's own base64 -> (optional) inspect_document_content for anchors -> edit_document_content -> hand the returned contentBase64 to the host. Keep the newest contentBase64 and pass that one to the next edit; an earlier one is a stale document and editing it silently discards the work in between.
        - Batch the work. Every call spends the whole file twice - once going in, once coming back - so put the operations you know about into one plan rather than one call per edit.
        - Targets may name text directly - { "find": "Acme Corp" } - so inspecting first is optional. Text matching more than once fails with "ambiguous-anchor" and lists the candidates; re-issue with { "find": "Acme Corp", "match": 2 } (zero-based). On a large document prefer fidelity "outline" or "structure" when you do inspect.
        - preview=true on edit_document_content validates a plan and returns contentBase64 null. Use it when a plan is speculative; on a plan you are confident of, skip it, because a preview costs another full copy of the file.
        - contentBase64 comes back null whenever there is no document to hand back - a preview, or a plan that failed. Null means nothing was produced: report the errors rather than looking for a document.
        - Tell the user the document is ready and let the host deliver it. Do not paste contentBase64 into your reply to the user; it is for the host, not for reading.
        """;

    /// <summary>
    /// System-prompt guidance to append when a session connection is configured.
    /// </summary>
    public const string EphemeralPromptGuidance = """

        Session documents (a connection whose documents this server holds for you)
        - A session connection behaves like any other: create_document makes a document in it, and inspect_document / find_in_document / preview_plan / apply_plan address it by (connectionId, documentId). The difference is that the bytes never leave the server, so the id is all you ever pass.
        - import_document_content(connectionId, name, contentBase64) puts a document you were given into the session and returns its documentId. export_document_content(connectionId, documentId) hands the finished bytes back for the host to save.
        - PREFER this over the _content tools whenever more than one edit is coming, and whenever the document is more than a page or two. Passing a document back as base64 means reproducing every character of it exactly; on anything sizeable that fails, and it fails as content that is no longer a readable package rather than as an obvious mistake. An id cannot be got wrong.
        - Import once, edit as many times as you need, export once. Do not export between edits: each export spends the whole document in context for nothing.
        - Documents in a session connection are gone when the server stops, and are written to no storage. Export before you finish, or tell the user the result was not saved anywhere.
        """;

    /// <summary>Returns the seven default AIFunctions the host registers with its agent.</summary>
    public AIFunction[] AsAIFunctions() => AsAIFunctions(new OfficeAgentToolsOptions());

    /// <summary>
    /// Returns the AIFunctions selected by <paramref name="options"/>: the seven default
    /// discovery/inspect/find/preview/apply/comparison/merge-preview tools, plus the source-addressed tools
    /// (<c>register_document</c>, <c>remove_document</c>, <c>open_document</c>,
    /// <c>edit_document</c>) and the listing tools that find a source (<c>list_documents</c>,
    /// <c>find_templates</c>) when registration is allowed, and independently
    /// <c>create_document</c> when creation is allowed. The composites are gated with
    /// registration because they take the same connection-relative source it does.
    /// </summary>
    public AIFunction[] AsAIFunctions(OfficeAgentToolsOptions options)
    {
        if (options is null) throw new ArgumentNullException(nameof(options));

        var schema = options.StrictToolSchemas ? StrictSchemaOptions : RelaxedSchemaOptions;
        if (options.Profile == OfficeAgentToolProfile.Copilot) return CopilotFunctions(schema, options);
        if (options.Profile == OfficeAgentToolProfile.Edit) return EditFunctions(options);
        var functions = new List<AIFunction>();
        if (options.Guidance == OfficeAgentGuidance.OnDemand) functions.Add(GuideFunction(schema));
        if (options.AllowConnectionAddressing)
        {
            functions.AddRange(CoreFunctions(schema, options.Guidance));
            functions.AddRange(RenderFunctions(schema, options));
        }

        if (options.AllowRegistration && options.AllowConnectionAddressing)
        {
            functions.Add(AIFunctionFactory.Create(RegisterDocument, Opts(schema,
                "register_document",
                "Register an existing document with a host-configured provider connection and return its opaque documentId. " +
                (options.SourceDescription is { } registerSource
                    ? registerSource.TrimEnd() + " "
                    : "source is connection-specific: for a filesystem connection, a path under its root; for a SharePoint connection, the document's SharePoint/OneDrive URL (e.g. 'https://contoso.sharepoint.com/:w:/s/…') or a 'driveId/itemId' pair (e.g. 'b!9a3f…/01ABCDEF'). ") +
                "Never pass credentials. Returns {connectionId, documentId, name, contentType, version}.")));
            functions.Add(AIFunctionFactory.Create(ListDocuments, Opts(schema,
                "list_documents",
                "List the documents in a connection without opening them, to find a file the user named. " +
                "folder is a folder in the connection, \"\" for its root; nameContains keeps names containing it, ignoring case; " +
                "extensions is a comma list such as '.docx,.dotx', \"\" for every extension the connection allows; recursive includes subfolders; " +
                "templates=true lists the connection's templates folder instead. " +
                "Returns {connectionId, items: [{source, name, folder, contentType, length, lastModified, isTemplate, webUrl}], continuation}. " +
                "Pass an item's source to open_document or edit_document, or as create_document's template source. " +
                "When continuation is not empty, call again with it and the same arguments for the next page.")));
            functions.Add(AIFunctionFactory.Create(FindTemplates, Opts(schema,
                "find_templates",
                "Find templates in every connection that has a template location: an organization library, a workgroup or personal Office templates folder, or a templates folder in a connection. " +
                "format is word, powerpoint, excel, or \"\" for all; nameContains keeps names containing it, ignoring case. " +
                "Returns {templates: [{connectionId, source, name, folder, format, location}], connectionsSearched, connectionsFailed: [{connectionId, code, message}]}, best match first; " +
                "location is organization, workgroup, personal or connection. " +
                "Pass connectionId and source to open_document, or as create_document's template source.")));
            functions.Add(AIFunctionFactory.Create(RemoveDocument, Opts(schema,
                "remove_document",
                "Remove a document registration from a provider connection by (connectionId, documentId). " +
                "Only the registration is removed - the underlying file is never deleted. Returns {removed, connectionId, documentId}.")));
            functions.Add(AIFunctionFactory.Create(OpenDocument, Opts(schema,
                "open_document",
                "Open a document the user named by source: registers it and returns its inspection in one call - use this instead of register_document followed by inspect_document. " +
                (options.SourceDescription is { } openSource
                    ? openSource.TrimEnd() + " "
                    : "source is connection-specific, exactly as for register_document: a path under a filesystem connection's root, or a SharePoint/OneDrive URL or 'driveId/itemId' pair. ") +
                "Returns {connectionId, documentId, name, contentType, version} followed by the inspect_document payload (snapshot, outline, paragraphs, contentControls, nodes, styles). " +
                "Keep documentId for follow-up calls; paging works as in inspect_document.")));
            functions.Add(AIFunctionFactory.Create(EditDocument, Opts(schema,
                "edit_document",
                "Edit a document the user named by source, in one call: registers it, resolves targets, and applies the operations - use this instead of register_document + find_in_document + apply_plan. " +
                "planJson is an operations array [ … ] or { \"operations\": [ … ] }, the same operations preview_plan documents.\n" +
                "Targets may name text directly instead of a paragraph id, so no lookup call is needed first:\n" +
                "{ \"op\": \"changeText\", \"target\": { \"find\": \"Acme Corp\" }, \"with\": \"Globex Inc.\" }\n" +
                "If that text matches more than once the call fails with 'ambiguous-anchor' and lists each candidate with its context; re-issue with { \"find\": \"Acme Corp\", \"match\": 2 } (zero-based) or use more surrounding text. Text that matches nothing fails with 'anchor-not-found'. " +
                "{ \"find\": \"Acme Corp\", \"match\": \"all\" } repeats the operation for every match - every one in headers, footers and notes too - and skips it where there is none. " +
                "find ignores case and matches inside words unless the target adds \"caseSensitive\": true or \"wholeWord\": true. " +
                "Anchors resolved from inspect_document/find_in_document ({ \"paraId\": …, \"expect\": … }) work here too, and can be mixed in the same plan. " +
                "saveMode and newName behave as in apply_plan. Nothing is written unless every operation validates. " +
                "Returns the apply_plan shape plus sourceDocumentId - the id of the document that was opened, usable for follow-up calls even when the edit failed.")));
            functions.Add(AIFunctionFactory.Create(RefreshDocument, Opts(schema,
                "refresh_document",
                "Update a Word report or PowerPoint deck from an Excel workbook in one call: this month's numbers, tables and charts from this month's workbook. " +
                "source is the document and workbookSource the workbook, both as edit_document takes source; workbookConnectionId defaults to connectionId. " +
                "The document says what to update through markers that name a workbook range, written by the bindData operation or by hand: a Word content control or PowerPoint text shape bound to one cell takes its displayed value, number format applied; a bound table is filled from its range, growing or shrinking by rows; a bound chart takes its range with the series names in the first row and the categories in the first column, and keeps its colours and layout. " +
                "A range is Sheet!B2, 'Sheet name'!A1:D6, a defined name, or an Excel table name. " +
                "Run with preview=true first: it lists every binding and what it will write, and saves nothing. A refresh is all or nothing - if any binding cannot be read, nothing is written and each problem is listed. " +
                "saveMode and newName behave as in apply_plan; NewVersion keeps last month's document beside the new one. " +
                "Returns the edit_document shape plus bindings: [{kind, marker, reference, range, target, summary, errorCode, message}].")));
            // A batch plan cannot carry each document's snapshot, so a host that requires one would
            // refuse every call; offering the tool would only cost the agent a turn to find out.
            if (!RequirePlanSnapshot)
                functions.Add(AIFunctionFactory.Create(EditDocuments, Opts(schema,
                    "edit_documents",
                    "Apply one plan to several documents in one call - rename a company, update a disclaimer, or change a term across a folder. " +
                    $"sources lists up to {MaximumBatchDocuments} documents, each exactly as edit_document takes source; list the folder yourself first. " +
                    "Name text with \"match\": \"all\" so each document changes wherever the text appears: { \"op\": \"changeText\", \"target\": { \"find\": \"Acme Corp\", \"match\": \"all\", \"caseSensitive\": true }, \"with\": \"Globex Inc.\" }. " +
                    "find ignores case and matches inside words unless the target adds \"caseSensitive\": true or \"wholeWord\": true; a rename usually wants both. " +
                    "Each document is edited on its own and atomically: one that fails is left untouched and the others still save. A document in which no \"match\": \"all\" target matched is reported as unchanged and not saved. " +
                    "Run with preview=true first to see every document's changes without writing anything, then again without it. The plan cannot carry a snapshot. " +
                    "saveMode behaves as in apply_plan; NewDocument keeps each source and saves a new copy beside it. " +
                    "Returns {isValid, preview, summary: {total, committed, previewed, unchanged, failed, notAttempted}, items}; each item is {source, status} followed by exactly what edit_document returns for that document, receipt included.")));
        }
        if (options.AllowCreation && options.AllowConnectionAddressing)
        {
            functions.Add(AIFunctionFactory.Create(CreateDocument, Opts(schema,
                "create_document",
                "Create and register a new document in a host-configured connection, optionally applying an initial plan before writing. " +
                "name is a bare file name such as 'quarterly-report.docx'; an existing name is never overwritten. " +
                "The extension picks the format: '.docx' makes Word, '.pptx' PowerPoint, and '.xlsx' Excel. " +
                "Pass planJson \"\" for a minimal document. The starting anchor differs by format: a Word document has one empty paragraph at { \"paraId\": \"auto-0000\", \"expect\": \"\" }; a deck has one empty title placeholder at { \"paraId\": \"slide256/shape2/p0\", \"expect\": \"\" }, and its slide-targeted verbs use { \"kind\": \"slide\", \"path\": \"slide#256\" }. " +
                "To start from the company's template instead, pass templateSource, a source exactly as register_document takes it, in templateConnectionId (default: connectionId). The new document is a copy of the template with planJson applied, and the template is never changed; inspect the template first for its anchors, which the copy keeps. A .dotx, .potx or .xltx becomes a normal .docx, .pptx or .xlsx, so name must use that extension; an ordinary document works as a template too. A macro-enabled template is refused with 'macro-enabled-document'. " +
                "Plan-validation errors guarantee no write. Provider and cancellation errors may occur after storage accepted the file, so do not retry the same name; report the possibly unregistered name to the host for recovery. " +
                "Returns {isValid, committed, receipt, sourceDocumentId, outputConnectionId, outputDocumentId, outputVersion, outputName, outputContentType, changes, errors, calculation}; non-applicable values are null.")));
            functions.Add(AIFunctionFactory.Create(DiscoverTemplate, Opts(schema,
                "discover_template",
                "Read a Word or PowerPoint template (.docx, .dotx, .pptx or .potx) and report what it can be bound to, without writing anything. " +
                "Returns {slots, mediaSlots, repeatingRows, diagnostics, templateSha256}: scalar slots are content-control tags or PowerPoint shape names, mediaSlots are image placements and native charts already in the template, and repeatingRows are Word-only {{Field}} rows. " +
                "Call this before building a batch instead of guessing tag names: a name that does not exist is a binding error at commit time. Diagnostics report ambiguity, such as one tag used twice, which still reads but cannot be bound.")));
            functions.Add(AIFunctionFactory.Create(PreviewTemplateBatch, Opts(schema,
                "preview_template_batch",
                "Validate a whole template batch and write nothing. Same requestJson as populate_template_batch. " +
                "Returns {isValid, items, diagnostics, token, limits}; every item is validated even after an earlier one fails, so one call reports all the problems rather than the first. Each item reports operationCount, rowCount, imageCount and imageBytes so an oversized batch is visible before it is committed. " +
                "token binds this preview to the exact template bytes and the exact normalized batch, including the bytes any image id resolved to. Pass it back as populate_template_batch's expectedTokenJson to refuse a commit if either changed after you reviewed it.")));
            functions.Add(AIFunctionFactory.Create(PopulateTemplateBatch, Opts(schema,
                "populate_template_batch",
                "Populate one Word or PowerPoint template into separate new documents. requestJson contains items with outputName and binding. " +
                "A .dotx or .potx template produces normal .docx or .pptx documents, so every outputName must end in the template format's document extension. " +
                "Scalar values address content-control tags or PowerPoint shape names. Bindings may also place an image or set the data of a native chart the template already contains; discover_template lists those slots. Repeating rows are Word-only and replace {{Field}} placeholders in an explicitly selected row. " +
                "The batch is preflighted whether or not you asked for a preview, so a batch that cannot validate writes nothing rather than leaving part of itself in storage. Pass expectedTokenJson from preview_template_batch to additionally refuse a commit whose template or batch changed since that preview. " +
                "Every output validates and saves atomically and returns its own receipt.")));
            functions.Add(AIFunctionFactory.Create(MergeDocuments, Opts(schema,
                "merge_documents",
                "Commit a Word assembly plan from preview_document_merge. planJson is the complete returned plan, including all source hashes. Revalidates every input and creates one new .docx in destinationConnectionId. Requires read access to every source and create access to the destination. Provider errors can indicate an uncertain write; do not retry blindly.")));
        }
        if (options.AllowInlineContent)
        {
            functions.Add(AIFunctionFactory.Create(CreateDocumentContent, Opts(schema,
                "create_document_content",
                "Create a new document from nothing and get its bytes back, with no storage connection involved. " +
                "name is a bare file name whose extension picks the format: '.docx' makes Word, '.pptx' PowerPoint, and '.xlsx' Excel. " +
                "planJson is optional and authors the document before it is returned; several operations in one call turn nothing into a finished document. " +
                "Pass planJson \"\" for an empty document. The starting anchor differs by format: a Word document has one empty paragraph at { \"paraId\": \"auto-0000\", \"expect\": \"\" }; a deck has one empty title placeholder at { \"paraId\": \"slide256/shape2/p0\", \"expect\": \"\" }. " +
                "Returns {isValid, committed, receipt, name, contentBase64, contentBytes, changes, errors, calculation}. contentBase64 is the finished document - hand it to the host to save, or pass it straight back to edit_document_content to keep working. It is null when the plan failed, and then nothing was created.\n\n" +
                (options.Guidance == OfficeAgentGuidance.OnDemand ? PlanOperationsBrief : PlanOperations))));
            functions.Add(AIFunctionFactory.Create(InspectDocumentContent, Opts(schema,
                "inspect_document_content",
                "Inspect a document supplied inline as base64, with no storage connection involved. " +
                "Returns exactly what inspect_document returns - outline, paragraphs, content controls, nodes, styles, and a snapshot etag - for a document you hold the bytes of rather than one the host registered. " +
                "Use paragraphOffset/paragraphLimit to page; fidelity='outline'|'structure'|'content' to control payload size. " +
                "Prefer fidelity 'outline' or 'structure' on a large document: the bytes already cost you once on the way in.")));
            functions.Add(AIFunctionFactory.Create(EditDocumentContent, Opts(schema,
                "edit_document_content",
                "Edit a document supplied inline as base64 and get the edited document back, with no storage connection involved. " +
                "planJson is an operations array [ … ] or { \"operations\": [ … ] }.\n" +
                "Targets may name text directly instead of a paragraph id, so inspecting first is optional:\n" +
                "{ \"op\": \"changeText\", \"target\": { \"find\": \"Acme Corp\" }, \"with\": \"Globex Inc.\" }\n" +
                "If that text matches more than once the call fails with 'ambiguous-anchor' and lists each candidate; re-issue with { \"find\": \"Acme Corp\", \"match\": 2 } (zero-based) or use more surrounding text. Anchors from inspect_document_content work here too, and can be mixed in the same plan. " +
                "Set preview=true to validate without producing a document - the report comes back with contentBase64 null and nothing is applied. " +
                "Returns {isValid, committed, receipt, name, contentBase64, contentBytes, changes, errors, calculation}. contentBase64 carries the edited document and is null on a preview or a failure. " +
                "Nothing is stored anywhere: the returned document is the only copy, so pass it on or hand it to the host before dropping it. " +
                "Pass back the contentBase64 you were given, complete and unchanged - content that arrives altered or truncated is refused as invalid-argument, because it is no longer a readable package.\n\n" +
                (options.Guidance == OfficeAgentGuidance.OnDemand ? PlanOperationsBrief : PlanOperations))));
        }
        if (options.AllowEphemeralDocuments)
        {
            functions.Add(AIFunctionFactory.Create(ImportDocumentContent, Opts(schema,
                "import_document_content",
                "Put a document you hold the bytes of into a session connection and get back an opaque documentId. " +
                "From then on use that id with the ordinary document tools - inspect_document, find_in_document, preview_plan, apply_plan - and never send the bytes again. " +
                "Prefer this over edit_document_content whenever more than one edit is coming: passing a document back as base64 requires reproducing it exactly, and a long one will not survive that. " +
                "The document is held by the server for this session only and is not written to any storage. " +
                "Returns {connectionId, documentId, name, contentType, version}.")));
            functions.Add(AIFunctionFactory.Create(ExportDocumentContent, Opts(schema,
                "export_document_content",
                "Return the current bytes of a document held in a session connection, as base64, so the host can save or deliver it. " +
                "Do this once, at the end - each call spends the whole document in context. Works only on session connections; a document in real storage is already saved where it belongs. " +
                "Returns {connectionId, documentId, name, contentType, contentBytes, contentBase64}.")));
        }
        return functions.ToArray();
    }

    /// <summary>
    /// The operation vocabulary, shared by every tool that accepts a plan.
    /// </summary>
    /// <remarks>
    /// Stated once because the tool that carries it is not always present. An
    /// inline-content deployment has no preview_plan to refer an agent to, and an agent
    /// that cannot see an operation's shape invents one - which is how a plan ends up
    /// with an insert whose text never arrives.
    /// </remarks>
    public const string PlanOperations =
        "Each operation is one object. Concrete examples:\n\n" +
            "// Replace text:\n" +
            "{ \"op\": \"changeText\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"Acme Corp\", \"occurrence\": 0 }, \"with\": \"Globex Inc.\", \"mode\": \"Tracked\" }\n\n" +
            "// Mark only the words that change (Word, Tracked): \"granularity\": \"Minimal\" keeps the words expect and with share at the start and end, so \"thirty days\" -> \"forty-five days\" marks only thirty -> forty-five, and \"the cap\" -> \"125% of the cap\" is a pure insertion. \"Span\", the default unless the connection sets one, marks the whole expect:\n" +
            "{ \"op\": \"changeText\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"thirty days\" }, \"with\": \"forty-five days\", \"mode\": \"Tracked\", \"granularity\": \"Minimal\" }\n\n" +
            "// Rewrite or translate a whole paragraph and keep its bold, italic, colour and links. inspect_document gives a paragraph whose words differ in formatting a markedText such as\n" +
            "// \"Payment is due within <1>30 days</1> of invoice.\" Keep each <n>…</n> around the words that should carry that formatting, wherever they land; untagged text takes the paragraph's usual formatting.\n" +
            "// expect is the paragraph's complete text. Word and PowerPoint:\n" +
            "{ \"op\": \"changeText\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"Payment is due within 30 days of invoice.\" }, \"withMarked\": \"Betaling binnen <1>30 dagen</1> na factuurdatum.\", \"mode\": \"Direct\" }\n\n" +
            "// Unified formatting (paragraph/run/table/row/cell/image):\n" +
            "{ \"op\": \"format\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"important\", \"occurrence\": 0 }, \"highlight\": \"yellow\", \"bold\": true, \"color\": \"FF0000\" }\n" +
            "{ \"op\": \"format\", \"target\": { \"kind\": \"table\",     \"path\": \"table#0\" }, \"styleId\": \"TableGrid\", \"borderStyle\": \"single\" }\n" +
            "{ \"op\": \"format\", \"target\": { \"kind\": \"image\",     \"path\": \"image#0\" }, \"widthPx\": 320, \"heightPx\": 200 }\n\n" +
            "// Fill / comment / insert paragraph / setProperty:\n" +
            "{ \"op\": \"fill\", \"target\": { \"tag\": \"ClientName\" }, \"value\": \"Globex\" }\n" +
            "{ \"op\": \"comment\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"text\": \"Confirm this.\" }\n" +
            "{ \"op\": \"insert\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"position\": \"After\", \"text\": \"New paragraph.\" }\n" +
            "{ \"op\": \"insertParagraphs\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"position\": \"After\", \"paragraphs\": [{ \"text\": \"First\" }, { \"text\": \"Second\" }] }\n" +
            "{ \"op\": \"removeParagraph\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"Complete paragraph text\" } }\n" +
            "{ \"op\": \"setProperty\", \"target\": { \"kind\": \"docProperty\", \"path\": \"core/title\" }, \"value\": \"My Title\" }\n\n" +
            "// Every verb above that changes Word content also takes \"mode\": \"Tracked\" (the default - the edit lands as a redline a reviewer accepts or rejects) or \"Direct\". A deck refuses \"Tracked\": PresentationML has no revision markup.\n\n" +
            "// Review an existing redline. Revision paths come from inspect_document.nodes (kind \"revision\"): 'ins#7', 'del#7', 'markIns#7', 'rowIns#7', 'cellDel#7', 'runFormat#7', 'paraFormat#7'. 'all' takes every one; 'author:<name>' takes one person's. An edit that spans a pending revision is refused with revision-overlap; resolve it here first, then re-inspect:\n" +
            "{ \"op\": \"revision\", \"target\": { \"kind\": \"revision\", \"path\": \"all\" }, \"action\": \"Accept\" }\n" +
            "{ \"op\": \"revision\", \"target\": { \"kind\": \"revision\", \"path\": \"author:Jane Doe\" }, \"action\": \"Reject\" }\n\n" +
            "// Reply to, resolve, or delete an existing comment (comment paths from inspect_document.nodes, kind \"comment\"):\n" +
            "{ \"op\": \"comment\", \"target\": { \"kind\": \"comment\", \"path\": \"comment#1\" }, \"action\": \"Reply\", \"text\": \"Forty-five, per the MSA.\" }\n" +
            "{ \"op\": \"comment\", \"target\": { \"kind\": \"comment\", \"path\": \"comment#1\" }, \"action\": \"Resolve\" }\n" +
            "{ \"op\": \"comment\", \"target\": { \"kind\": \"comment\", \"path\": \"comment#1\" }, \"action\": \"Remove\" }\n\n" +
            "// Link existing text (Word only, Direct; http, https or mailto):\n" +
            "{ \"op\": \"link\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"the price list\" }, \"url\": \"https://example.com/prices\" }\n" +
            "// Continue a list the document already defines (numbering id from a \"list#N\" node in inspect_document.nodes):\n" +
            "{ \"op\": \"format\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"\" }, \"numberingId\": 42, \"listLevel\": 1 }\n\n" +
            "// Use the document's own styles: styleId takes a style id or the name Word shows (\"Heading 2\", a template's \"Body Text Blue\"), as inspect_document lists them under styles.\n" +
            "// A style the document does not define is refused with the ones it does; Normal, Heading 1-3, List Paragraph and Table Grid are added when missing, as Word adds them. Word only.\n" +
            "{ \"op\": \"format\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"\" }, \"styleId\": \"Clause Heading\" }\n\n" +
            "// Define a style once instead of repeating direct formatting on every paragraph. Word only.\n" +
            "// Define it first, then apply it with format's styleId - both can sit in the same plan:\n" +
            "{ \"op\": \"defineStyle\", \"styleId\": \"Quote\", \"name\": \"Pull Quote\", \"basedOn\": \"Normal\", \"next\": \"Normal\",\n" +
            "  \"fontFamily\": \"Georgia\", \"sizeHalfPoints\": 24, \"italic\": true, \"color\": \"444444\",\n" +
            "  \"alignment\": \"center\", \"indentLeftTwips\": 720, \"spacingBeforeTwips\": 240 }\n" +
            "{ \"op\": \"format\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"\" }, \"styleId\": \"Quote\" }\n" +
            "// type is paragraph (default), character or table. outlineLevel 1-9 puts a heading in the outline.\n" +
            "// Defining a style that exists updates it; properties you leave out keep their values. Styles are\n" +
            "// never deleted. A style cannot carry a highlight - w:highlight belongs to a run, so use color here.\n\n" +
            "// Word page geometry, breaks, and notes. All measurements are twips (1440 to the inch). Word only:\n" +
            "{ \"op\": \"pageSetup\", \"paperSize\": \"A4\", \"orientation\": \"Landscape\", \"marginTopTwips\": 720, \"marginLeftTwips\": 1080 }\n" +
            "{ \"op\": \"insertBreak\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"kind\": \"Page\", \"position\": \"After\" }\n" +
            "{ \"op\": \"insertBreak\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"kind\": \"SectionNextPage\" }   // then pageSetup with a target inside the new section\n" +
            "{ \"op\": \"note\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"thirty days\" }, \"kind\": \"Footnote\", \"text\": \"Subject to clause 8.2.\" }\n" +
            "{ \"op\": \"note\", \"target\": { \"kind\": \"note\", \"path\": \"footnote#1\" }, \"action\": \"Update\", \"text\": \"Revised wording.\" }\n" +
            "{ \"op\": \"note\", \"target\": { \"kind\": \"note\", \"path\": \"footnote#1\" }, \"action\": \"Remove\" }\n\n" +
            "// Insert a whole new table after a paragraph, or remove an entire table (table path from inspect_document.nodes):\n" +
            "{ \"op\": \"insertTable\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"position\": \"After\", \"table\": { \"headers\": [\"Region\", \"Q1\"], \"rows\": [[\"NL\", \"41850\"]] } }\n" +
            "{ \"op\": \"removeTable\",  \"target\": { \"kind\": \"table\", \"path\": \"table#0\" } }\n\n" +
            "// Add or remove table rows / columns; insert or remove image; copy or clear styles. Paths come from inspect_document.nodes:\n" +
            "{ \"op\": \"insertTableRows\", \"target\": { \"kind\": \"table\", \"path\": \"table#0\" }, \"rows\": [[\"NL\",\"17\",\"41850\"]], \"position\": \"End\" }\n" +
            "{ \"op\": \"repeatTableRow\", \"target\": { \"kind\": \"table\", \"path\": \"table#0\" }, \"templateRowIndex\": 1, \"records\": [{ \"Description\": \"Consulting\", \"Amount\": \"1200.00\" }] }\n" +
            "{ \"op\": \"removeTableRows\", \"target\": { \"kind\": \"table\", \"path\": \"table#0\" }, \"onlyIfEmpty\": true }\n" +
            "{ \"op\": \"mergeTableCells\", \"target\": { \"kind\": \"tableCell\", \"path\": \"table#0/cell#0/1\" }, \"columnSpan\": 2 }   // Word only, Direct: merges with the cells to its right\n" +
            "{ \"op\": \"insertImage\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"base64Bytes\": \"iVBORw0KGgo...\", \"imageType\": \"png\", \"widthPx\": 200, \"heightPx\": 80 }\n" +
            "{ \"op\": \"insertImage\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"...\" }, \"imageConnectionId\": \"images\", \"imageDocumentId\": \"<opaque id from a prior add>\", \"imageType\": \"png\", \"widthPx\": 200, \"heightPx\": 80 }\n" +
            "{ \"op\": \"removeImage\", \"target\": { \"kind\": \"image\", \"path\": \"image#0\" } }\n" +
            "{ \"op\": \"replaceImage\", \"target\": { \"kind\": \"image\", \"path\": \"image#0\" }, \"base64Bytes\": \"iVBORw0KGgo...\", \"imageType\": \"png\", \"fit\": \"cover\" }   // keeps the frame, position and effects; fit cover (crop to fill) or contain\n" +
            "{ \"op\": \"backgroundImage\", \"base64Bytes\": \"iVBORw0KGgo...\", \"imageType\": \"png\", \"opacity\": 0.2 }\n" +
            "{ \"op\": \"backgroundImage\", \"target\": { \"kind\": \"slide\", \"path\": \"slide#256\" }, \"base64Bytes\": \"iVBORw0KGgo...\", \"opacity\": 0.15 }\n" +
            "{ \"op\": \"headerFooter\", \"header\": \"Northwind Traders\", \"footer\": \"Confidential\", \"showPageNumber\": true, \"alignment\": \"edges\", \"differentFirstPage\": true }\n\n" +
            "// Refresh data. fillTable replaces every cell of a table row by row, keeping cell formatting; rows must match the table's columns, and the table grows or shrinks by rows.\n" +
            "{ \"op\": \"fillTable\", \"target\": { \"kind\": \"table\", \"path\": \"table#0\" }, \"rows\": [[\"Region\",\"Revenue\"],[\"North\",\"$1.2M\"]] }\n" +
            "// setChartData replaces any chart's data and keeps its type, colours and layout (PowerPoint; not scatter or bubble):\n" +
            "{ \"op\": \"setChartData\", \"target\": { \"kind\": \"chart\", \"path\": \"chart#256/4\" }, \"categories\": [\"Jan\",\"Feb\"], \"series\": [{ \"name\": \"Revenue\", \"values\": [10,12] }] }\n" +
            "// bindData links a Word text span or table, or a PowerPoint shape, table or chart node, to a workbook range so refresh_document can update it next time:\n" +
            "{ \"op\": \"bindData\", \"target\": { \"paraId\": \"w14:...\", \"expect\": \"$4.2M\" }, \"source\": \"Summary!B2\" }\n" +
            "{ \"op\": \"bindData\", \"target\": { \"kind\": \"chart\", \"path\": \"chart#256/4\" }, \"source\": \"'Monthly Sales'!A1:D13\" }\n\n" +
            "// Native PowerPoint chart with an editable embedded workbook:\n" +
            "{ \"op\": \"insertChart\", \"target\": { \"kind\": \"slide\", \"path\": \"slide#256\" }, \"kind\": \"ClusteredColumn\", \"categories\": [\"Q1\",\"Q2\"], \"series\": [{ \"name\": \"Revenue\", \"values\": [10,12] }], \"title\": \"Revenue\", \"description\": \"Quarterly revenue\" }\n\n" +
            "// Excel cells and table rows; sheet ids and table paths come from inspection:\n" +
            "{ \"op\": \"setCell\", \"target\": { \"sheetId\": 7, \"address\": \"B2\" }, \"formula\": \"SUM(B3:B8)\" }\n" +
            "{ \"op\": \"appendTableRows\", \"target\": { \"kind\": \"spreadsheetTable\", \"path\": \"table#7/Sales\" }, \"rows\": [[\"APAC\",\"15\"]] }";

    private AIFunction[] CoreFunctions(AIJsonSchemaCreateOptions schema, OfficeAgentGuidance guidance) => new[]
    {
        AIFunctionFactory.Create(DescribeCapabilities, Opts(schema,
            "describe_capabilities",
            "List what this server actually supports before planning an edit: the accepted edit-plan " +
            "contract version, every registered format with the plan verbs and change modes it takes, " +
            "the host's document size and expansion ceilings, and the connections you may use with the " +
            "capabilities you hold on each. A verb missing from a format is not supported there and will " +
            "be refused. Anchor ids are never listed: they come from inspect_document for the document in hand.")),
        AIFunctionFactory.Create(InspectDocument, Opts(schema,
            "inspect_document",
            "Inspect a Word, PowerPoint, or Excel document. Excel returns worksheets, tables, and a bounded cell list; use sheetId, range, and maximumCells to narrow it. Other formats return their outline, paragraphs, content controls, nodes, and styles. Copy anchors and node paths from this result.")),
        AIFunctionFactory.Create(FindInDocument, Opts(schema,
            "find_in_document",
            "Find content in Word, PowerPoint, or Excel. Excel can search displayed, raw, or both cell representations and returns sheetId plus A1 address anchors.")),
        AIFunctionFactory.Create(PreviewPlan, Opts(schema,
            "preview_plan",
            "Dry-run a DocumentPlan JSON against (connectionId, documentId). Returns {isValid, committed, receipt, sourceDocumentId, outputConnectionId, outputDocumentId, outputVersion, outputName, outputContentType, changes, errors, calculation}; the output fields are null and committed is false. " +
            "Plan shape: { \"snapshot\": { \"eTag\": \"<snapshot string from inspect_document>\" }, \"revision\": { \"author\": \"Review Bot\", \"timestampUtc\": \"2026-09-09T10:00:00Z\" }, \"operations\": [ ... ] }. revision controls Word's displayed revision identity; omit timestampUtc to use one engine timestamp for the whole apply. The snapshot detects drift in Word text-host XML, PowerPoint slide/notes XML, and Excel workbook, worksheet, table and note XML; other parts rely on anchors and provider version checks. Omit it only intentionally. Omit contractVersion for legacy 0.2 behavior, or set it to exactly \"0.2\". Other values fail with contract-mismatch. Unknown properties and enum values fail with invalid-json. " +
            (guidance == OfficeAgentGuidance.OnDemand ? PlanOperationsBrief : PlanOperations))),
        AIFunctionFactory.Create(ApplyPlan, Opts(schema,
            "apply_plan",
            "Apply a DocumentPlan JSON to (connectionId, documentId) and save through the provider. Returns {isValid, committed, writeOutcome, possibleOutput, receipt, sourceDocumentId, outputConnectionId, outputDocumentId, outputVersion, outputName, outputContentType, changes, errors, calculation}; non-applicable values are null. The receipt hashes the effective plan and exact input/output bytes and keeps the host-authenticated actor separate from the plan's display revision author. saveMode: 'Replace' (default, overwrites the source after an optimistic version check), 'NewVersion' (keeps the source and mints a new id under the same connection), 'NewDocument' (mints a fresh id with an optional newName for display). Plan-validation and operation-conflict failures have writeOutcome 'notWritten'. A provider failure after a write began may instead return 'unknown' or 'writtenNotRegistered' with possibleOutput; never retry those blindly or report the document unchanged until the host reconciles the possible output.")),
        AIFunctionFactory.Create(CompareDocuments, Opts(schema,
            "compare_documents",
            "Read two Word documents and return paragraph differences, exact input SHA-256 hashes, coverage diagnostics, and a tracked-change plan bound to the original snapshot. " +
            "Covered: text added, removed or changed in free body paragraphs, and text changed inside a table cell when the table's geometry is unchanged. The same words split differently across equally formatted runs are not a difference, because Word re-segments runs constantly. " +
            "Refused, with a per-area diagnostic and no plan: changed table geometry, a cell whose formatting changed along with its words, paragraph formatting or style changes, and changes in headers, footers, notes, images, numbering or other parts. Differences found in the areas that are covered are still reported when another area blocks the plan, so a refusal tells you what it saw. " +
            "Unsupported changes make isComplete false and plan null. This tool writes nothing; preview and apply the returned plan against the original document.")),
        AIFunctionFactory.Create(PreviewDocumentMerge, Opts(schema,
            "preview_document_merge",
            "Preview ordered whole-document Word assembly without saving. requestJson contains sources [{connectionId, documentId}] in output order and optional options {title, author}. Returns a merge plan bound to exact input hashes, source counts, identifier remapping decisions, and blocking diagnostics. Source formatting is preserved within the documented compatibility scope; each document starts on a new page. This is assembly, not reconciliation of edited versions."))
    };

    /// <summary>Previews assembly after authorizing every source before opening any source.</summary>
    public Task<string> PreviewDocumentMerge(string requestJson, CancellationToken cancellationToken = default) => SafeAsync("a connectionId or documentId in requestJson", async () =>
    {
        var wireRequest = JsonSerializer.Deserialize<MergeToolRequest>(requestJson, PlanJson)
            ?? throw new JsonException("Merge request was null.");
        var request = new DocumentMergeRequest
        {
            Sources = wireRequest.Sources.Select(source =>
                DocumentReference.For(string.Empty, source.ConnectionId, source.DocumentId)).ToArray(),
            Options = wireRequest.Options
        };
        foreach (var source in request.Sources)
            await DemandAccessAsync(source.ConnectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
        var result = await _client.PreviewMergeAsync(request, cancellationToken).ConfigureAwait(false);
        return JsonSerializer.Serialize(result, PlanJson);
    });

    private sealed record MergeToolRequest
    {
        public IReadOnlyList<MergeToolSource> Sources { get; init; } = Array.Empty<MergeToolSource>();

        public DocumentMergeOptions Options { get; init; } = new();
    }

    private sealed record MergeToolSource
    {
        public string ConnectionId { get; init; } = string.Empty;

        public string DocumentId { get; init; } = string.Empty;
    }

    /// <summary>Creates an assembled document after authorizing all input and output connections.</summary>
    public Task<string> MergeDocuments(string planJson, string destinationConnectionId, string outputName,
        CancellationToken cancellationToken = default) => SafeAsync("destinationConnectionId, outputName, or a connectionId or documentId in planJson", async () =>
    {
        var plan = JsonSerializer.Deserialize<DocumentMergePlan>(planJson, PlanJson)
            ?? throw new JsonException("Merge plan was null.");
        foreach (var input in plan.Inputs)
            await DemandAccessAsync(input.Document?.ConnectionId ?? "", ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
        await DemandAccessAsync(destinationConnectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);
        var result = await _client.CommitMergeAsync(plan, destinationConnectionId, outputName, cancellationToken).ConfigureAwait(false);
        return JsonSerializer.Serialize(result, PlanJson);
    });

    /// <summary>
    /// Reports what a template can be bound to, without writing anything.
    /// </summary>
    /// <remarks>
    /// Read access only. Discovery reads a template and reports its shape; it creates no
    /// document, so demanding create here would refuse callers who are entitled to look at
    /// a template they may not populate.
    /// </remarks>
    public Task<string> DiscoverTemplate(
        string connectionId,
        string documentId,
        CancellationToken cancellationToken = default) => SafeAsync("connectionId or documentId", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var result = await _client.DiscoverTemplateAsync(
                connectionId, documentId, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(result, PlanJson);
        });

    /// <summary>
    /// Validates an entire template batch and returns a token binding that validation to
    /// the exact template bytes and the exact batch. Writes nothing.
    /// </summary>
    /// <remarks>
    /// Read access only, for the same reason as discovery: a preflight that writes nothing
    /// should not require the capability to create documents. The commit still demands
    /// create.
    /// </remarks>
    public Task<string> PreviewTemplateBatch(
        string connectionId,
        string documentId,
        string requestJson,
        CancellationToken cancellationToken = default) => SafeAsync("connectionId, documentId, or a name or document in requestJson", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var request = JsonSerializer.Deserialize<TemplateBatchRequest>(requestJson, PlanJson)
                ?? throw new JsonException("Template batch JSON was null.");
            var preview = await _client.PreviewTemplateBatchAsync(
                connectionId, documentId, request, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(preview, PlanJson);
        });

    /// <summary>Populates one template into a bounded set of independent outputs.</summary>
    /// <remarks>
    /// <paramref name="expectedTokenJson"/> is the token from
    /// <c>preview_template_batch</c>. Supplying it makes the commit refuse a template or a
    /// batch that has changed since the preview was reviewed, which is the point of
    /// reviewing one. Omitting it keeps the previous behavior: the batch is still
    /// preflighted internally, but nothing binds this commit to an earlier review.
    /// </remarks>
    public Task<string> PopulateTemplateBatch(
        string connectionId,
        string documentId,
        string requestJson,
        string expectedTokenJson = "",
        CancellationToken cancellationToken = default) => SafeAsync("connectionId, documentId, or a name or document in requestJson", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);
            var request = JsonSerializer.Deserialize<TemplateBatchRequest>(requestJson, PlanJson)
                ?? throw new JsonException("Template batch JSON was null.");
            var expectedToken = string.IsNullOrWhiteSpace(expectedTokenJson)
                ? null
                : JsonSerializer.Deserialize<TemplateBatchToken>(expectedTokenJson, PlanJson)
                    ?? throw new JsonException("Template batch token JSON was null.");
            if (RequireSensitivityLabel &&
                TemplateLabel(await _client.InspectAsync(connectionId, documentId, LabelInspection, cancellationToken).ConfigureAwait(false)) is null)
                return SensitivityLabelRequired(connectionId);
            var result = await _client.PopulateTemplateBatchAsync(
                connectionId, documentId, request, expectedToken, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(result, PlanJson);
        });

    /// <summary>Compares two Word documents without writing either document.</summary>
    public Task<string> CompareDocuments(
        string originalConnectionId,
        string originalDocumentId,
        string revisedConnectionId,
        string revisedDocumentId,
        string revisionAuthor = "OfficeAgent Compare",
        CancellationToken cancellationToken = default) => SafeAsync("originalConnectionId, originalDocumentId, revisedConnectionId, or revisedDocumentId", async () =>
        {
            await DemandAccessAsync(originalConnectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(revisedConnectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var result = await _client.CompareDocumentsAsync(
                originalConnectionId,
                originalDocumentId,
                revisedConnectionId,
                revisedDocumentId,
                new DocumentComparisonOptions
                {
                    Revision = new RevisionMetadata { Author = revisionAuthor }
                },
                cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(result, PlanJson);
        });

    /// <summary>Inspects a document and returns paginated JSON.</summary>
    public Task<string> InspectDocument(
        string connectionId,
        string documentId,
        string fidelity = "content",
        int paragraphOffset = 0,
        int paragraphLimit = 200,
        uint sheetId = 0,
        string range = "",
        int maximumCells = 1000,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or documentId", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var options = new InspectOptions
            {
                Fidelity = ParseFidelity(fidelity),
                SheetId = sheetId == 0 ? null : sheetId,
                Range = string.IsNullOrWhiteSpace(range) ? null : range,
                MaximumCells = maximumCells
            };
            var result = await _client.InspectAsync(connectionId, documentId, options, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(
                InspectPayload(result, paragraphOffset, paragraphLimit), Json);
        });

    /// <summary>
    /// Shapes an inspection for the wire. Ordered so the fields an agent reads first come
    /// first, and shared with <c>open_document</c> so both return the identical structure.
    /// </summary>
    private static Dictionary<string, object?> InspectPayload(
        InspectResult result, int paragraphOffset, int paragraphLimit) => new()
    {
        ["format"] = result.Format.ToString(),
        ["snapshot"] = result.Snapshot.ETag,
        ["outline"] = result.Outline.Select(MapOutline),
        ["paragraphsTotal"] = result.Paragraphs.Count,
        ["paragraphOffset"] = paragraphOffset,
        ["paragraphLimit"] = paragraphLimit,
        // `location` says which part of the document a paragraph lives in - body, header,
        // footer, footnote, endnote, or a deck's speaker notes. Without it an agent
        // editing a Word document cannot tell a footnote from body text, and a caption in
        // a header reads identically to one in the flow.
        ["paragraphs"] = result.Paragraphs
            .Skip(Math.Max(0, paragraphOffset))
            .Take(Math.Max(0, paragraphLimit))
            .Select(p => new ParagraphPayload(p.ParaId, p.StyleId, p.Text, p.In, p.Location, p.MarkedText)),
        ["contentControls"] = result.StructuralAnchors.Select(s => new { s.Tag, s.Kind }),
        ["nodes"] = result.Nodes.Select(n => new NodePayload(n.Kind, n.Path, n.Summary, n.Name)),
        ["styles"] = result.Styles.Styles.Select(s => new { s.Id, s.Name, s.InUseCount }),
        ["worksheets"] = result.Worksheets,
        ["definedNames"] = result.DefinedNames,
        ["layouts"] = result.Layouts,
        ["cells"] = result.Cells
    };

    /// <summary>One inspected node on the wire; <c>name</c> is left out when the node has none.</summary>
    private sealed record NodePayload(
        string Kind,
        string Path,
        string Summary,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Name);

    /// <summary>
    /// One inspected paragraph on the wire. <c>markedText</c> is left out rather than sent as
    /// null, because most paragraphs have one formatting throughout and an inspection lists
    /// hundreds of them.
    /// </summary>
    private sealed record ParagraphPayload(
        string ParaId,
        string? Style,
        string Text,
        string? In,
        string Location,
        [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? MarkedText);

    /// <summary>Finds text in a document and returns content-verified anchors.</summary>
    public Task<string> FindInDocument(
        string connectionId,
        string documentId,
        string pattern,
        bool regex = false,
        bool wholeWord = false,
        bool caseSensitive = false,
        string spreadsheetValueView = "both",
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or documentId", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var query = new FindQuery
            {
                Pattern = pattern,
                Options = new MatchOptions
                {
                    Regex = regex,
                    WholeWord = wholeWord,
                    CaseSensitive = caseSensitive,
                    SpreadsheetValueView = ParseSpreadsheetValueView(spreadsheetValueView)
                }
            };
            var hits = await _client.FindAsync(connectionId, documentId, query, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(hits.Select(h => new
            {
                paraId = (h.Anchor as TextSpanAnchor)?.ParaId,
                expect = h.Text,
                occurrence = (h.Anchor as TextSpanAnchor)?.Occurrence ?? 0,
                context = h.Context,
                location = h.Location,
                sheetId = (h.Anchor as CellAnchor)?.SheetId,
                address = (h.Anchor as CellAnchor)?.Address
            }), Json);
        });

    /// <summary>Dry-runs a plan against the document.</summary>
    public Task<string> PreviewPlan(
        string connectionId,
        string documentId,
        string planJson,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId, documentId, or a document the plan references", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var plan = DeserializePlan(planJson, connectionId);
            if (MissingRequiredSnapshot(plan.Snapshot))
                return SnapshotRequired(connectionId, documentId);
            await DemandReferencedContentAccessAsync(plan, cancellationToken).ConfigureAwait(false);
            using var result = await _client.PreviewWithReceiptAsync(
                connectionId, documentId, plan, cancellationToken).ConfigureAwait(false);
            return SerializeReport(
                result.Report, committed: false, savedReference: null, receipt: result.Receipt);
        });

    /// <summary>Applies a plan and saves through the provider.</summary>
    public Task<string> ApplyPlan(
        string connectionId,
        string documentId,
        string planJson,
        string saveMode = "Replace",
        string newName = "",
        CancellationToken cancellationToken = default)
        => ApplyPlanCore(connectionId, documentId, planJson, saveMode, newName, expectedInputSha256: null, cancellationToken);

    /// <summary>
    /// Applies a plan a person reviewed in a preview, only if the document is still exactly the
    /// one previewed: <paramref name="inputSha256"/> is the <c>inputSha256</c> of that preview's
    /// receipt. A document changed since then is refused with <c>stale-snapshot</c> and nothing is
    /// written. Otherwise as <see cref="ApplyPlan"/>.
    /// </summary>
    public Task<string> ApplyReviewedPlan(
        string connectionId,
        string documentId,
        string planJson,
        string inputSha256,
        string saveMode = "Replace",
        string newName = "",
        CancellationToken cancellationToken = default)
        => string.IsNullOrWhiteSpace(inputSha256)
            ? Task.FromResult(SerializeErrors(
                new[] { (ToolErrorCodes.InvalidArgument, "inputSha256 is required: copy it from the preview's receipt.") },
                connectionId, documentId))
            : ApplyPlanCore(connectionId, documentId, planJson, saveMode, newName, inputSha256, cancellationToken);

    private Task<string> ApplyPlanCore(
        string connectionId,
        string documentId,
        string planJson,
        string saveMode,
        string newName,
        string? expectedInputSha256,
        CancellationToken cancellationToken)
        => SafeAsync("connectionId, documentId, newName, or a document the plan references", async () =>
        {
            var parsedSaveMode = ParseSaveMode(saveMode);
            var outputName = ParseNewName(parsedSaveMode, newName);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(
                connectionId,
                parsedSaveMode == SaveMode.Replace ? ConnectionCapability.Edit : ConnectionCapability.Create,
                cancellationToken).ConfigureAwait(false);
            var plan = DeserializePlan(planJson, connectionId);
            if (MissingRequiredSnapshot(plan.Snapshot))
                return SnapshotRequired(connectionId, documentId);
            await DemandReferencedContentAccessAsync(plan, cancellationToken).ConfigureAwait(false);
            var options = new SaveDocumentOptions
            {
                Mode = parsedSaveMode,
                NewName = outputName,
                ExpectedInputSha256 = expectedInputSha256
            };
            var result = await _client.CommitAsync(connectionId, documentId, plan, options, cancellationToken).ConfigureAwait(false);
            return SerializeReport(
                result.Report, result.Committed, result.Committed ? result.Document : null,
                receipt: result.Receipt);
        });

    /// <summary>Registers a document with a provider connection and returns its opaque id.</summary>
    public Task<string> RegisterDocument(
        string connectionId,
        string source,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or source", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(new
            {
                connectionId = reference.ConnectionId,
                documentId = reference.ItemId,
                name = reference.Name,
                contentType = reference.ContentType,
                version = reference.Version,
                webUrl = reference.WebUrl
            }, Json);
        });

    /// <summary>
    /// Creates a new document in a provider connection, optionally starting from a template
    /// and applying an initial plan to it before anything is written.
    /// </summary>
    /// <remarks>
    /// <paramref name="templateSource"/> names the template exactly as <c>register_document</c>
    /// takes a source, in <paramref name="templateConnectionId"/> (default: the output
    /// connection). The template is registered there and read, never written.
    /// </remarks>
    public Task<string> CreateDocument(
        string connectionId,
        string name,
        string planJson = "",
        string templateConnectionId = "",
        string templateSource = "",
        CancellationToken cancellationToken = default)
        => SafeAsync(
            string.IsNullOrWhiteSpace(templateSource) && string.IsNullOrWhiteSpace(templateConnectionId)
                ? "connectionId, name, or a document the plan references"
                : "connectionId, name, templateConnectionId, templateSource, or a document the plan references",
            async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);
            var fromTemplate = !string.IsNullOrWhiteSpace(templateSource);
            if (!fromTemplate && !string.IsNullOrWhiteSpace(templateConnectionId))
                throw new ArgumentException(
                    "templateConnectionId names where the template is, so templateSource is needed too. " +
                    "Leave both empty to start from a blank document.", nameof(templateSource));
            var templateConnection = string.IsNullOrWhiteSpace(templateConnectionId) ? connectionId : templateConnectionId;
            if (fromTemplate)
            {
                await DemandAccessAsync(templateConnection, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
                await DemandAccessAsync(templateConnection, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
                RefuseMismatchedTemplateName(name, templateSource);
            }

            var plan = string.IsNullOrWhiteSpace(planJson) ? null : DeserializePlan(planJson, connectionId);
            if (plan is not null)
                await DemandReferencedContentAccessAsync(plan, cancellationToken).ConfigureAwait(false);

            ProviderApplyResult result;
            if (fromTemplate)
            {
                var template = await _client.RegisterAsync(templateConnection, templateSource, cancellationToken).ConfigureAwait(false);
                // A URL source has no extension of its own; the registered name does.
                RefuseMismatchedTemplateName(name, template.Name ?? string.Empty);
                var label = TemplateLabel(await _client.InspectAsync(template, LabelInspection, cancellationToken).ConfigureAwait(false));
                if (RequireSensitivityLabel && label is null)
                    return SensitivityLabelRequired(connectionId);
                result = await _client.CreateFromTemplateAsync(connectionId, name, template, plan, cancellationToken).ConfigureAwait(false);
                return WithLabel(SerializeReport(
                    result.Report, result.Committed, result.Committed ? result.Document : null,
                    receipt: result.Receipt), result.Committed ? label : null);
            }

            result = await _client.CreateAsync(connectionId, name, plan, cancellationToken).ConfigureAwait(false);
            return SerializeReport(
                result.Report, result.Committed, result.Committed ? result.Document : null,
                receipt: result.Receipt);
        });

    /// <summary>
    /// Refuses, before the template is registered or read, a name whose format plainly differs
    /// from the template's own extension. The client checks the template's content again, which
    /// also covers a source with no extension, such as a URL.
    /// </summary>
    private static void RefuseMismatchedTemplateName(string name, string templateSource)
    {
        var expected = DocumentExtensionFor(Path.GetExtension(templateSource.Trim()));
        if (expected is null || string.IsNullOrWhiteSpace(name)) return;
        var extension = Path.GetExtension(name.Trim());
        if (!string.Equals(extension, expected, StringComparison.OrdinalIgnoreCase))
            throw new ArgumentException(
                $"A document made from '{Path.GetExtension(templateSource.Trim())}' is a '{expected}' file, so name must " +
                $"end in '{expected}', not '{extension}'. Nothing was written.", nameof(name));
    }

    /// <summary>The document extension an Office template or document extension produces, or null for any other.</summary>
    private static string? DocumentExtensionFor(string extension) => extension.ToLowerInvariant() switch
    {
        ".docx" or ".dotx" or ".docm" or ".dotm" => ".docx",
        ".pptx" or ".potx" or ".ppsx" or ".pptm" or ".potm" or ".ppsm" => ".pptx",
        ".xlsx" or ".xltx" or ".xlsm" or ".xltm" => ".xlsx",
        _ => null
    };

    /// <summary>
    /// Registers a document by its connection-relative source and inspects it in one call,
    /// so the agent reaches a working documentId and the document's structure together.
    /// </summary>
    public Task<string> OpenDocument(
        string connectionId,
        string source,
        string fidelity = "content",
        int paragraphOffset = 0,
        int paragraphLimit = 200,
        uint sheetId = 0,
        string range = "",
        int maximumCells = 1000,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or source", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
            var options = new InspectOptions
            {
                Fidelity = ParseFidelity(fidelity), SheetId = sheetId == 0 ? null : sheetId,
                Range = string.IsNullOrWhiteSpace(range) ? null : range, MaximumCells = maximumCells
            };
            var result = await _client.InspectAsync(
                connectionId, reference.ItemId, options, cancellationToken).ConfigureAwait(false);

            // The registration fields lead, because the documentId is what every follow-up
            // call needs; the inspection then follows in its usual shape.
            var payload = new Dictionary<string, object?>
            {
                ["connectionId"] = reference.ConnectionId,
                ["documentId"] = reference.ItemId,
                ["name"] = reference.Name,
                ["contentType"] = reference.ContentType,
                ["version"] = reference.Version,
                ["webUrl"] = reference.WebUrl
            };
            foreach (var field in InspectPayload(result, paragraphOffset, paragraphLimit))
                payload[field.Key] = field.Value;

            return JsonSerializer.Serialize(payload, Json);
        });

    /// <summary>
    /// Registers a document by source, binds any <c>find</c> targets to live anchors, and
    /// applies the operations - the whole inspect/find/preview/apply loop in one call.
    /// </summary>
    public Task<string> EditDocument(
        string connectionId,
        string source,
        string planJson,
        string saveMode = "Replace",
        string newName = "",
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId, source, newName, or a document the plan references", async () =>
        {
            var parsedSaveMode = ParseSaveMode(saveMode);
            var outputName = ParseNewName(parsedSaveMode, newName);
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(
                connectionId,
                parsedSaveMode == SaveMode.Replace ? ConnectionCapability.Edit : ConnectionCapability.Create,
                cancellationToken).ConfigureAwait(false);

            // Parsed before registration so a plan this server will refuse registers nothing.
            var planObject = ParsePlanObject(planJson);
            if (MissingRequiredSnapshot(planObject))
                return SnapshotRequired(connectionId, sourceDocumentId: null);

            var edit = await EditSourceAsync(
                connectionId, source, planObject, parsedSaveMode, outputName, preview: false, cancellationToken: cancellationToken)
                .ConfigureAwait(false);
            return edit.Payload;
        });

    /// <summary>The most documents one <c>edit_documents</c> call edits.</summary>
    public const int MaximumBatchDocuments = 100;

    /// <summary>
    /// Applies one plan to several documents named by source, each on its own: one document
    /// failing leaves the others committed, and each gets its own result and receipt.
    /// </summary>
    public Task<string> EditDocuments(
        string connectionId,
        string[] sources,
        string planJson,
        bool preview = false,
        string saveMode = "Replace",
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or a document the plan references", async () =>
        {
            var parsedSaveMode = ParseSaveMode(saveMode);
            var names = CheckSources(sources);
            await DemandAccessAsync(connectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            if (!preview)
                await DemandAccessAsync(
                    connectionId,
                    parsedSaveMode == SaveMode.Replace ? ConnectionCapability.Edit : ConnectionCapability.Create,
                    cancellationToken).ConfigureAwait(false);

            var planObject = ParsePlanObject(planJson);

            // A snapshot names one document's state, so no single plan can carry one that holds
            // for several. A server that insists on one cannot run a batch at all.
            if (RequirePlanSnapshot)
                return SerializeErrors(
                    new[]
                    {
                        (ToolErrorCodes.SnapshotRequired,
                         "This server requires every plan to carry the snapshot it was built against, and one plan " +
                         "for several documents cannot. Edit each document with apply_plan and its own snapshot.")
                    },
                    connectionId, sourceDocumentId: null);
            if (Member(planObject, "snapshot") is JsonObject)
                throw new ArgumentException(
                    "A plan for several documents cannot carry a snapshot, because a snapshot describes one document. " +
                    "Leave it out; every operation is still verified against each document's live content.",
                    nameof(planJson));

            var items = new List<JsonObject>();
            foreach (var source in names)
            {
                if (cancellationToken.IsCancellationRequested)
                {
                    items.Add(new JsonObject { ["source"] = source, ["status"] = "notAttempted" });
                    continue;
                }

                var status = "failed";
                var payload = await SafeAsync("source", async () =>
                {
                    var edit = await EditSourceAsync(
                        connectionId, source, (JsonObject)planObject.DeepClone(), parsedSaveMode,
                        outputName: null, preview, cancellationToken: cancellationToken).ConfigureAwait(false);
                    status = edit.Status;
                    return edit.Payload;
                }).ConfigureAwait(false);

                var item = new JsonObject { ["source"] = source, ["status"] = status };
                foreach (var field in JsonNode.Parse(payload)!.AsObject().ToList())
                    item[field.Key] = field.Value?.DeepClone();
                items.Add(item);
            }

            int Count(string status) => items.Count(item => (string?)item["status"] == status);
            var result = new JsonObject
            {
                ["isValid"] = items.All(item => (string?)item["status"] is "committed" or "previewed" or "unchanged"),
                ["preview"] = preview,
                ["summary"] = new JsonObject
                {
                    ["total"] = items.Count,
                    ["committed"] = Count("committed"),
                    ["previewed"] = Count("previewed"),
                    ["unchanged"] = Count("unchanged"),
                    ["failed"] = Count("failed"),
                    ["notAttempted"] = Count("notAttempted")
                },
                ["items"] = new JsonArray(items.Cast<JsonNode?>().ToArray())
            };
            return result.ToJsonString(Json);
        });

    /// <summary>
    /// Updates a Word document or PowerPoint deck from a workbook through the binding markers
    /// it carries, previewing or saving the result with one receipt.
    /// </summary>
    public Task<string> RefreshDocument(
        string connectionId,
        string source,
        string workbookSource,
        bool preview = false,
        string saveMode = "Replace",
        string newName = "",
        string workbookConnectionId = "",
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId, source, workbookSource, workbookConnectionId, or newName", async () =>
        {
            var parsedSaveMode = ParseSaveMode(saveMode);
            var outputName = ParseNewName(parsedSaveMode, newName);
            var bookConnection = string.IsNullOrWhiteSpace(workbookConnectionId) ? connectionId : workbookConnectionId;
            foreach (var connection in new[] { connectionId, bookConnection }.Distinct(StringComparer.Ordinal))
            {
                await DemandAccessAsync(connection, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
                await DemandAccessAsync(connection, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            }
            if (!preview)
                await DemandAccessAsync(
                    connectionId,
                    parsedSaveMode == SaveMode.Replace ? ConnectionCapability.Edit : ConnectionCapability.Create,
                    cancellationToken).ConfigureAwait(false);

            var document = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
            var workbook = await _client.RegisterAsync(bookConnection, workbookSource, cancellationToken).ConfigureAwait(false);
            var refresh = await _client.PlanDataRefreshAsync(document, workbook, cancellationToken).ConfigureAwait(false);

            string report;
            if (!refresh.IsComplete)
            {
                var failures = refresh.Bindings.Count == 0
                    ? new[] { (DataRefreshErrorCodes.NoBindings, NoBindings) }
                    : refresh.Bindings.Where(binding => binding.ErrorCode is not null)
                        .Select(binding => (binding.ErrorCode!, $"{binding.Marker}: {binding.Message}"))
                        .ToArray();
                report = SerializeErrors(failures, connectionId, document.ItemId);
            }
            else if (preview)
            {
                using var previewed = await _client.PreviewWithReceiptAsync(
                    connectionId, document.ItemId, refresh.Plan, cancellationToken).ConfigureAwait(false);
                report = SerializeReport(previewed.Report, committed: false, savedReference: null,
                    sourceDocumentId: document.ItemId, receipt: previewed.Receipt);
            }
            else
            {
                var result = await _client.CommitAsync(connectionId, document.ItemId, refresh.Plan,
                    new SaveDocumentOptions { Mode = parsedSaveMode, NewName = outputName }, cancellationToken).ConfigureAwait(false);
                report = SerializeReport(result.Report, result.Committed, result.Committed ? result.Document : null,
                    sourceDocumentId: document.ItemId, receipt: result.Receipt);
            }

            var payload = JsonNode.Parse(report)!.AsObject();
            payload["bindings"] = JsonSerializer.SerializeToNode(refresh.Bindings.Select(binding => new
            {
                kind = binding.Kind.ToString(),
                binding.Marker,
                binding.Reference,
                binding.Range,
                target = SummariseAnchor(binding.Target),
                binding.Summary,
                binding.ErrorCode,
                binding.Message
            }), Json);
            return payload.ToJsonString(Json);
        });

    /// <summary>What a document with nothing marked for refresh is told.</summary>
    private const string NoBindings =
        "The document has nothing linked to a workbook. Mark what to refresh first: bindData links a Word text span or " +
        "table, or a PowerPoint shape, table or chart, to a range. By hand, name a PowerPoint shape, table or chart " +
        "'xl:Summary!B2' in the Selection Pane, give a Word table the alt-text title 'xl:Sales!A1:D6', or tag a Word " +
        "content control 'xl:Summary!B2'.";

    /// <summary>The sources a batch names, checked before any document is opened.</summary>
    private static IReadOnlyList<string> CheckSources(string[]? sources)
    {
        if (sources is null || sources.Length == 0)
            throw new ArgumentException("sources must list at least one document.", nameof(sources));
        if (sources.Length > MaximumBatchDocuments)
            throw new ArgumentException(
                $"sources lists {sources.Length} documents; one call edits at most {MaximumBatchDocuments}. " +
                "Split the list across several calls.", nameof(sources));
        if (sources.Any(string.IsNullOrWhiteSpace))
            throw new ArgumentException("sources contains an empty entry.", nameof(sources));

        // Exact match only: on case-sensitive storage "Report.docx" and "report.docx" are two files.
        var repeated = sources.GroupBy(source => source, StringComparer.Ordinal)
            .FirstOrDefault(group => group.Count() > 1);
        if (repeated is not null)
            throw new ArgumentException(
                $"sources names '{repeated.Key}' more than once. Each document is edited once per call.", nameof(sources));

        return sources;
    }

    /// <summary>
    /// The body <c>edit_document</c> and <c>edit_documents</c> share: register the source, bind
    /// its <c>find</c> targets against live content, then preview or apply. Returns the
    /// <c>edit_document</c> payload and a status for a batch to count.
    /// </summary>
    /// <remarks>
    /// <paramref name="planObject"/> is changed in place: its <c>find</c> targets are bound to
    /// live anchors, and with <paramref name="bindSnapshot"/> a plan without a snapshot gets the
    /// registered document's, so afterwards it is the exact plan that was previewed or applied.
    /// </remarks>
    private async Task<(string Payload, string Status, DocumentReference Reference)> EditSourceAsync(
        string connectionId,
        string source,
        JsonObject planObject,
        SaveMode saveMode,
        string? outputName,
        bool preview,
        bool bindSnapshot = false,
        CancellationToken cancellationToken = default)
    {
        var reference = await _client.RegisterAsync(connectionId, source, cancellationToken).ConfigureAwait(false);
        return await EditReferenceAsync(reference, planObject, saveMode, outputName, preview, bindSnapshot, cancellationToken)
            .ConfigureAwait(false);
    }

    /// <summary><see cref="EditSourceAsync"/> on a document already registered.</summary>
    private async Task<(string Payload, string Status, DocumentReference Reference)> EditReferenceAsync(
        DocumentReference reference,
        JsonObject planObject,
        SaveMode saveMode,
        string? outputName,
        bool preview,
        bool bindSnapshot,
        CancellationToken cancellationToken)
    {
        var connectionId = reference.ConnectionId;
        var hadOperations = planObject["operations"] is JsonArray { Count: > 0 };

        if (bindSnapshot && Member(planObject, "snapshot") is null)
        {
            var inspected = await _client.InspectAsync(
                connectionId, reference.ItemId, new InspectOptions { Fidelity = Fidelity.Outline }, cancellationToken)
                .ConfigureAwait(false);
            planObject["snapshot"] = new JsonObject { ["eTag"] = inspected.Snapshot.ETag };
        }

        // Anchor binding happens against the freshly registered document, so the text
        // an operation names is verified against live content before anything is applied.
        var failures = await new FindTargetResolver(_client)
            .ResolveAsync(reference, planObject, cancellationToken).ConfigureAwait(false);
        if (failures.Count > 0)
            return (SerializeErrors(
                failures.Select(f => (f.Code, f.Message)).ToArray(),
                connectionId, reference.ItemId), "failed", reference);

        // Every operation said "match": "all" and none of them matched: there is nothing to
        // do, and saving the document unchanged would only mint a new version of it.
        if (hadOperations && planObject["operations"] is JsonArray { Count: 0 })
            return (SerializeErrors(
                new[] { (ValidationErrorCodes.AnchorNotFound, NothingMatched) },
                connectionId, reference.ItemId), "unchanged", reference);

        var plan = DeserializePlan(planObject, connectionId);
        await DemandReferencedContentAccessAsync(plan, cancellationToken).ConfigureAwait(false);

        if (preview)
        {
            using var previewed = await _client.PreviewWithReceiptAsync(
                connectionId, reference.ItemId, plan, cancellationToken).ConfigureAwait(false);
            return (SerializeReport(
                previewed.Report, committed: false, savedReference: null,
                sourceDocumentId: reference.ItemId, receipt: previewed.Receipt),
                previewed.Report.IsValid ? "previewed" : "failed", reference);
        }

        var options = new SaveDocumentOptions
        {
            Mode = saveMode,
            NewName = outputName
        };
        var result = await _client.CommitAsync(
            connectionId, reference.ItemId, plan, options, cancellationToken).ConfigureAwait(false);

        return (SerializeReport(
            result.Report, result.Committed, result.Committed ? result.Document : null,
            sourceDocumentId: reference.ItemId, receipt: result.Receipt),
            result.Committed ? "committed" : "failed", reference);
    }

    /// <summary>Why a plan whose every target said <c>"match": "all"</c> left the document as it was.</summary>
    private const string NothingMatched =
        "Every operation targets \"match\": \"all\" and none of the text they name is in this document, " +
        "so nothing was changed and nothing was saved.";

    // ── Inline content: no connection, no stored document ────────────────

    /// <summary>
    /// Creates a document from nothing and returns its bytes, optionally applying an
    /// initial plan first. No provider is involved and nothing is stored.
    /// </summary>
    public Task<string> CreateDocumentContent(
        string name,
        string planJson = "",
        CancellationToken cancellationToken = default)
        => SafeContentAsync(name, async () =>
        {
            var bytes = _client.CreateBlank(name);
            if (string.IsNullOrWhiteSpace(planJson))
                return SerializeContent(new ChangeReport { IsValid = true }, committed: true, bytes, name);

            return await EditBytesAsync(bytes, name, planJson, preview: false, cancellationToken).ConfigureAwait(false);
        });

    /// <summary>Inspects a document supplied as base64, returning the usual inspection payload.</summary>
    public Task<string> InspectDocumentContent(
        string contentBase64,
        string fidelity = "content",
        int paragraphOffset = 0,
        int paragraphLimit = 200,
        uint sheetId = 0,
        string range = "",
        int maximumCells = 1000,
        CancellationToken cancellationToken = default)
        => SafeContentAsync(name: null, () =>
        {
            var bytes = DecodeContent(contentBase64);
            var handle = new StreamHandle(new MemoryStream(bytes, writable: false));

            var result = ReadingDocument(() =>
                _client.Inspect(handle, new InspectOptions
                {
                    Fidelity = ParseFidelity(fidelity), SheetId = sheetId == 0 ? null : sheetId,
                    Range = string.IsNullOrWhiteSpace(range) ? null : range, MaximumCells = maximumCells
                }));
            return Task.FromResult(JsonSerializer.Serialize(
                InspectPayload(result, paragraphOffset, paragraphLimit), Json));
        });

    /// <summary>
    /// Applies a plan to a document supplied as base64 and returns the edited document the
    /// same way. Nothing is stored; the caller owns the result.
    /// </summary>
    public Task<string> EditDocumentContent(
        string contentBase64,
        string planJson,
        bool preview = false,
        CancellationToken cancellationToken = default)
        => SafeContentAsync(name: null, () =>
            EditBytesAsync(DecodeContent(contentBase64), name: null, planJson, preview, cancellationToken));

    /// <summary>
    /// The shared body of the two inline verbs: bind any <c>find</c> targets against the
    /// content in hand, apply, and hand the bytes back.
    /// </summary>
    private async Task<string> EditBytesAsync(
        byte[] bytes, string? name, string planJson, bool preview, CancellationToken cancellationToken)
    {
        // Read the document once, before anything else touches it. It settles two things
        // at the same time: that the content arrived intact - which is what every later
        // step would otherwise discover as an opaque failure - and which format it is, so
        // the change mode can be resolved without opening the package a second time.
        var format = ReadingDocument(() => _client.Inspect(
            new StreamHandle(new MemoryStream(bytes, writable: false), name),
            new InspectOptions { Fidelity = Fidelity.Outline }).Format);

        var planObject = ParsePlanObject(planJson);
        var hadOperations = planObject["operations"] is JsonArray { Count: > 0 };

        var failures = new FindTargetResolver(_client).Resolve(bytes, name, planObject);
        if (failures.Count > 0)
            return SerializeContent(ReportOf(failures), committed: false, content: null, name);
        if (hadOperations && planObject["operations"] is JsonArray { Count: 0 })
            return SerializeContent(
                ReportOf(new[] { new FindTargetResolver.Failure(ValidationErrorCodes.AnchorNotFound, NothingMatched) }),
                committed: false, content: null, name);

        var plan = DeserializePlan(ApplyInlineChangeMode(planObject, format));
        await DemandReferencedContentAccessAsync(plan, cancellationToken).ConfigureAwait(false);
        var handle = new StreamHandle(new MemoryStream(bytes, writable: false), name);

        if (preview)
        {
            using var previewResult = await _client.ApplyAsync(
                handle, plan, ApplyOptions.Preview, cancellationToken).ConfigureAwait(false);
            return SerializeContent(
                previewResult.Report, committed: false, content: null, name, previewResult.Receipt);
        }

        using var applied = await _client.CommitAsync(handle, plan, cancellationToken).ConfigureAwait(false);
        return SerializeContent(
            applied.Report, applied.Committed, applied.Committed ? applied.ToBytes() : null,
            name, applied.Receipt);
    }

    /// <summary>
    /// Fills in the change mode for a document that has no connection to inherit one from.
    /// </summary>
    /// <remarks>
    /// The provider path takes this from the connection, because the host knows what kind
    /// of documents a connection serves. Inline content has no host to ask - but the bytes
    /// say what the document is, and PresentationML has no revision markup at all, so a
    /// deck's only workable default is <see cref="ChangeMode.Direct"/>. Word keeps the
    /// tracked default. A caller that explicitly asks a deck for <c>Tracked</c> is still
    /// refused, which is the answer they should get.
    /// </remarks>
    private static JsonObject ApplyInlineChangeMode(
        JsonObject planObject, OfficeAgent.Abstractions.DocumentFormat format) =>
        format == OfficeAgent.Abstractions.DocumentFormat.PowerPoint
            ? ApplyDefaultChangeMode(planObject, ChangeMode.Direct)
            : planObject;

    /// <summary>
    /// Reads inline content, turning "these bytes are not a document" into something the
    /// caller can act on.
    /// </summary>
    /// <remarks>
    /// This is the likeliest way an inline call fails, and it used to surface as
    /// <c>internal-error</c>, which tells an agent nothing. The content has to survive
    /// being reproduced in full on the way back in, and a single altered character, or a
    /// truncated tail, leaves valid base64 that is no longer a package. The underlying
    /// message is kept on the end so a genuine engine fault is still diagnosable rather
    /// than being reported as bad input.
    /// </remarks>
    private static T ReadingDocument<T>(Func<T> read)
    {
        try
        {
            return read();
        }
        // A host ingestion ceiling is not a corrupted copy, and saying so would send the
        // caller to re-fetch a document that would breach the same limit again. Those two
        // keep their own stable codes, as does an encrypted file, which no re-fetch can fix;
        // everything else is still reported as bad input.
        catch (Exception ex) when (ex is not OperationCanceledException
                                   and not OutOfMemoryException
                                   and not OpenXmlIngestionLimitException
                                   and not EncryptedDocumentException)
        {
            throw new ArgumentException(
                "contentBase64 decoded, but the bytes are not a readable .docx, .pptx, or .xlsx package. " +
                "The usual cause is a copy of the content that differs from the original by a " +
                "character or two - it does not survive being reproduced by hand. Do NOT re-send " +
                "the same string: a second attempt reproduces the same copy and fails identically. " +
                "Take the contentBase64 from the tool result verbatim, or ask the host for the " +
                "document again. " +
                $"Underlying error: {ex.Message}");
        }
    }

    /// <summary>
    /// Runs an inline tool, reporting a failure in the same shape its success uses.
    /// </summary>
    /// <remarks>
    /// The connection-addressed wrapper answers with <c>outputDocumentId</c> and its
    /// neighbours, which name nothing here and, worse, leave out the one field an agent was
    /// told to read. An inline failure answers with <c>contentBase64: null</c> instead.
    /// </remarks>
    private static async Task<string> SafeContentAsync(string? name, Func<Task<string>> work)
    {
        try { return await work().ConfigureAwait(false); }
        catch (OperationCanceledException) { return ContentError(name, ToolErrorCodes.Cancelled, "Operation was cancelled."); }
        catch (ConnectionForbiddenException ex) { return ContentError(name, ToolErrorCodes.ConnectionForbidden, ex.Message); }
        catch (RegexMatchTimeoutException) { return ContentError(name, ToolErrorCodes.RegexTimeout, RegexTimeoutMessage); }
        catch (OpenXmlIngestionLimitException ex) { return ContentError(name, OpenXmlIngestionLimitException.Code, ex.Message); }
        catch (OpenXmlPackageRejectedException ex) { return ContentError(name, OpenXmlPackageRejectedException.Code, ex.Message); }
        catch (EncryptedDocumentException ex) { return ContentError(name, EncryptedDocumentException.Code, ex.Message); }
        catch (JsonException ex) { return ContentError(name, ToolErrorCodes.InvalidJson, ex.Message); }
        catch (ArgumentException ex) { return ContentError(name, ToolErrorCodes.InvalidArgument, ex.Message); }
        catch (Exception) { return ContentError(name, ToolErrorCodes.InternalError, "An unexpected internal error occurred."); }
    }

    private static string ContentError(string? name, string code, string message) =>
        SerializeContent(
            new ChangeReport
            {
                IsValid = false,
                Errors = new[] { new ValidationError(code, message, target: null) }
            },
            committed: false, content: null, name);

    // ── Ephemeral documents: a handle instead of the bytes ───────────────

    /// <summary>
    /// Puts a document the caller holds the bytes of into an ephemeral connection and
    /// returns its opaque id, so every later call names the id rather than the content.
    /// </summary>
    public Task<string> ImportDocumentContent(
        string connectionId,
        string name,
        string contentBase64,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or name", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);
            var store = Ephemeral(connectionId);
            var bytes = DecodeContent(contentBase64);

            // Import is an ingestion entry point, not an opaque byte cache. Open through
            // the engine before retaining anything so every package ceiling and malformed
            // package check applies with the host's configured policy.
            _client.Inspect(
                new StreamHandle(new MemoryStream(bytes, writable: false), name),
                new InspectOptions { Fidelity = Fidelity.Outline });

            var reference = store.Add(name, bytes);

            return JsonSerializer.Serialize(new
            {
                connectionId = reference.ConnectionId,
                documentId = reference.ItemId,
                name = reference.Name,
                contentType = reference.ContentType,
                version = reference.Version,
                webUrl = reference.WebUrl
            }, Json);
        });

    /// <summary>Returns the bytes of a document held in an ephemeral connection.</summary>
    public Task<string> ExportDocumentContent(
        string connectionId,
        string documentId,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or documentId", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            // Restricted to ephemeral connections on purpose. Exporting from a filesystem
            // or SharePoint connection would turn every readable document into base64 an
            // agent can quote, which is a different capability than editing one in place.
            var store = Ephemeral(connectionId);
            var reference = store.Describe(documentId);
            var bytes = store.Read(documentId);

            return JsonSerializer.Serialize(new
            {
                connectionId,
                documentId,
                name = reference.Name,
                contentType = reference.ContentType,
                contentBytes = bytes.Length,
                contentBase64 = Convert.ToBase64String(bytes)
            }, Json);
        });

    /// <summary>
    /// The ephemeral store behind a connection id, or an error naming the ones that exist.
    /// </summary>
    private MemoryDocumentProvider Ephemeral(string connectionId) =>
        _client.EphemeralConnection(connectionId)
        ?? throw new ArgumentException(
            $"'{connectionId}' is not an in-memory connection. These tools work only on connections whose " +
            "documents this server holds for the session; a document in storage is read and written in place " +
            "by the connection-addressed tools instead.");

    /// <summary>Target-binding failures as a report, so they reach the caller in the shape every other result uses.</summary>
    private static ChangeReport ReportOf(IReadOnlyList<FindTargetResolver.Failure> failures) => new()
    {
        IsValid = false,
        Errors = failures.Select(f => new ValidationError(f.Code, f.Message, target: null)).ToArray()
    };

    /// <summary>Decodes the document a caller supplied inline, naming the fix when it is not base64.</summary>
    private byte[] DecodeContent(string contentBase64)
    {
        if (string.IsNullOrWhiteSpace(contentBase64))
            throw new ArgumentException(
                "contentBase64 is required: pass the document's bytes, base64-encoded.", nameof(contentBase64));

        // 4 base64 characters carry 3 bytes. Refusing on the encoded length means an
        // oversized payload never reaches Convert.FromBase64String, which would allocate
        // the decoded array before anything could inspect it.
        long decoded = (long)contentBase64.Length / 4 * 3;
        long ceiling = _client.DescribeCapabilities().Limits.MaximumCompressedBytes;
        if (decoded > ceiling)
            throw new OpenXmlIngestionLimitException(
                "MaximumCompressedBytes", ceiling, decoded,
                detail: "The inline document was refused from its encoded length; it was not decoded.");

        try
        {
            return Convert.FromBase64String(contentBase64);
        }
        catch (FormatException)
        {
            throw new ArgumentException(
                "contentBase64 is not valid base64. Pass the raw base64 of the .docx, .pptx, or .xlsx package, " +
                "with no data: prefix, quotes, or line wrapping.", nameof(contentBase64));
        }
    }

    /// <summary>Removes a document registration; the underlying content is left untouched.</summary>
    public Task<string> RemoveDocument(
        string connectionId,
        string documentId,
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId or documentId", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Delete, cancellationToken).ConfigureAwait(false);
            await _client.RemoveAsync(connectionId, documentId, cancellationToken).ConfigureAwait(false);
            return JsonSerializer.Serialize(new { removed = true, connectionId, documentId }, Json);
        });

    /// <summary>
    /// Lists documents in a connection without registering them, so the agent can find the
    /// source of a document the user named.
    /// </summary>
    public Task<string> ListDocuments(
        string connectionId,
        string folder = "",
        string nameContains = "",
        string extensions = "",
        bool recursive = false,
        bool templates = false,
        int maximumResults = 100,
        string continuation = "",
        CancellationToken cancellationToken = default)
        => SafeAsync("connectionId, folder, or continuation", async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            if (_client.DescribeListings().FirstOrDefault(c => string.Equals(c.ConnectionId, connectionId, StringComparison.Ordinal))
                is { Listable: false })
                return SerializeError(ToolErrorCodes.ConfigurationError,
                    $"Connection '{connectionId}' cannot list its documents. Register a document by its source instead.",
                    connectionId: connectionId);

            var page = await _client.ListAsync(connectionId, new DocumentListQuery
            {
                Folder = Blank(folder),
                NameContains = Blank(nameContains),
                Extensions = SplitExtensions(extensions),
                Recursive = recursive,
                Templates = templates,
                MaximumResults = maximumResults,
                ContinuationToken = Blank(continuation)
            }, cancellationToken).ConfigureAwait(false);

            return JsonSerializer.Serialize(new
            {
                connectionId,
                items = page.Items.Select(item => new
                {
                    source = item.Source,
                    name = item.Name,
                    folder = item.Folder,
                    contentType = item.ContentType,
                    length = item.Length,
                    lastModified = item.LastModified,
                    isTemplate = item.IsTemplate,
                    webUrl = item.WebUrl
                }),
                continuation = page.ContinuationToken
            }, Json);
        });

    /// <summary>
    /// Searches every connection that has a template location and returns the templates found,
    /// best match first. A connection that fails is reported beside the results rather than
    /// failing the call.
    /// </summary>
    public Task<string> FindTemplates(
        string format = "",
        string nameContains = "",
        int maximumResults = 50,
        CancellationToken cancellationToken = default)
        => SafeAsync(async () =>
        {
            var formatExtensions = TemplateFormatExtensions(format);
            var wanted = Blank(nameContains);
            var limit = Math.Max(1, Math.Min(DocumentListingMaximum, maximumResults));
            var found = new List<(int Quality, int Location, string ConnectionId, DocumentListEntry Entry, TemplateLocationKind Kind)>();
            var failed = new List<object>();
            var searched = 0;

            foreach (var connection in _client.DescribeListings().Where(c => c.HasTemplates))
            {
                // A connection the caller cannot read is passed over without a word, as
                // describe_capabilities drops it: naming it would disclose that it exists.
                if (!await CanAccessConnectionAsync(connection.ConnectionId, ConnectionCapability.Read, cancellationToken)
                        .ConfigureAwait(false))
                    continue;

                searched++;
                try
                {
                    var page = await _client.ListAsync(connection.ConnectionId, new DocumentListQuery
                    {
                        Templates = true,
                        Recursive = true,
                        NameContains = wanted,
                        Extensions = formatExtensions,
                        MaximumResults = DocumentListingMaximum
                    }, cancellationToken).ConfigureAwait(false);

                    foreach (var entry in page.Items)
                    {
                        if (TemplateFormat(entry.Name) is null) continue;
                        found.Add((MatchQuality(entry.Name, wanted), LocationRank(connection.TemplateLocation),
                            connection.ConnectionId, entry, connection.TemplateLocation));
                    }
                }
                catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested)
                {
                    throw;
                }
                catch (DocumentProviderException ex)
                {
                    failed.Add(new
                    {
                        connectionId = connection.ConnectionId,
                        code = ProviderCodeToWire(ex.Code),
                        message = ProviderMessage(ex.Code, storageArguments: null)
                    });
                }
                catch (Exception ex) when (ex is not OperationCanceledException)
                {
                    failed.Add(new
                    {
                        connectionId = connection.ConnectionId,
                        code = ToolErrorCodes.InternalError,
                        message = "The connection could not be searched."
                    });
                }
            }

            return JsonSerializer.Serialize(new
            {
                templates = found
                    .OrderBy(t => t.Quality)
                    .ThenBy(t => t.Location)
                    .ThenBy(t => t.Entry.Name, StringComparer.OrdinalIgnoreCase)
                    .ThenBy(t => t.ConnectionId, StringComparer.Ordinal)
                    .Take(limit)
                    .Select(t => new
                    {
                        connectionId = t.ConnectionId,
                        source = t.Entry.Source,
                        name = t.Entry.Name,
                        folder = t.Entry.Folder,
                        format = TemplateFormat(t.Entry.Name),
                        location = LocationName(t.Kind),
                        webUrl = t.Entry.WebUrl
                    }),
                connectionsSearched = searched,
                connectionsFailed = failed
            }, Json);
        });

    /// <summary>The largest page a listing returns, which is also how many templates one connection contributes.</summary>
    private const int DocumentListingMaximum = 500;

    private static string? Blank(string? value) => string.IsNullOrWhiteSpace(value) ? null : value!.Trim();

    /// <summary>A comma list of extensions, each with its leading dot, or <see langword="null"/> for none.</summary>
    private static IReadOnlyList<string>? SplitExtensions(string? extensions)
    {
        if (string.IsNullOrWhiteSpace(extensions)) return null;
        var list = extensions!
            .Split(new[] { ',', ';', ' ' }, StringSplitOptions.RemoveEmptyEntries)
            .Select(extension => extension.Trim())
            .Where(extension => extension.Length > 0)
            .Select(extension => extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension)
            .ToList();
        return list.Count == 0 ? null : list;
    }

    /// <summary>The template and document extensions a format covers; a templates folder may hold either.</summary>
    private static IReadOnlyList<string>? TemplateFormatExtensions(string format) =>
        format?.Trim().ToLowerInvariant() switch
        {
            null or "" => null,
            "word" => new[] { ".dotx", ".docx" },
            "powerpoint" => new[] { ".potx", ".pptx" },
            "excel" => new[] { ".xltx", ".xlsx" },
            _ => throw new ArgumentException(
                $"Unknown format '{format}'. Expected word, powerpoint, excel, or \"\" for all.", nameof(format))
        };

    private static string? TemplateFormat(string name) =>
        Path.GetExtension(name).ToLowerInvariant() switch
        {
            ".dotx" or ".docx" => "word",
            ".potx" or ".pptx" or ".ppsx" => "powerpoint",
            ".xltx" or ".xlsx" => "excel",
            _ => null
        };

    /// <summary>
    /// How well a name answers the search: the whole name, then its start, then the start of a
    /// word in it, then anywhere. Without a search every name ranks the same.
    /// </summary>
    private static int MatchQuality(string name, string? wanted)
    {
        if (wanted is null) return 0;
        var stem = Path.GetFileNameWithoutExtension(name);
        if (string.Equals(stem, wanted, StringComparison.OrdinalIgnoreCase)) return 0;
        if (stem.StartsWith(wanted, StringComparison.OrdinalIgnoreCase)) return 1;
        var index = stem.IndexOf(wanted, StringComparison.OrdinalIgnoreCase);
        if (index > 0 && !char.IsLetterOrDigit(stem[index - 1])) return 2;
        return 3;
    }

    /// <summary>Organization templates first, then a team's, then the user's own, then any connection's.</summary>
    private static int LocationRank(TemplateLocationKind kind) => kind switch
    {
        TemplateLocationKind.Organization => 0,
        TemplateLocationKind.Workgroup => 1,
        TemplateLocationKind.Personal => 2,
        _ => 3
    };

    private static string LocationName(TemplateLocationKind kind) => kind switch
    {
        TemplateLocationKind.Organization => "organization",
        TemplateLocationKind.Workgroup => "workgroup",
        TemplateLocationKind.Personal => "personal",
        _ => "connection"
    };

    private static Task<string> SafeAsync(Func<Task<string>> work) => SafeAsync(null, work);

    /// <summary>
    /// Runs a tool and turns its failures into the error envelope.
    /// </summary>
    /// <param name="storageArguments">
    /// The tool's own arguments that reach storage, named when the provider refuses one. The
    /// provider's message is not forwarded, because it can carry paths or upstream text, so
    /// without these names the caller learns only that some argument was wrong.
    /// </param>
    /// <param name="work">The tool body.</param>
    private static async Task<string> SafeAsync(string? storageArguments, Func<Task<string>> work)
    {
        try { return await work().ConfigureAwait(false); }
        catch (OperationCanceledException) { return SerializeError(ToolErrorCodes.Cancelled, "Operation was cancelled."); }
        catch (ConnectionForbiddenException ex) { return SerializeError(ToolErrorCodes.ConnectionForbidden, ex.Message); }
        catch (RegexMatchTimeoutException) { return SerializeError(ToolErrorCodes.RegexTimeout, RegexTimeoutMessage); }
        catch (OpenXmlIngestionLimitException ex) { return SerializeError(OpenXmlIngestionLimitException.Code, ex.Message); }
        catch (OpenXmlPackageRejectedException ex) { return SerializeError(OpenXmlPackageRejectedException.Code, ex.Message); }
        catch (EncryptedDocumentException ex) { return SerializeError(EncryptedDocumentException.Code, ex.Message); }
        catch (MacroEnabledDocumentException ex) { return SerializeError(MacroEnabledDocumentException.Code, ex.Message); }
        catch (JsonException ex) { return SerializeError(ToolErrorCodes.InvalidJson, ex.Message); }
        catch (ArgumentException ex) { return SerializeError(ToolErrorCodes.InvalidArgument, ex.Message); }
        catch (DocumentProviderException ex)
        {
            return SerializeError(
                ProviderCodeToWire(ex.Code),
                ProviderMessage(ex.Code, storageArguments),
                ex.Provider, ex.ConnectionId, ex.ItemId,
                WriteOutcome(ex.Code), PossibleOutput(ex));
        }
        catch (Exception) { return SerializeError(ToolErrorCodes.InternalError, "An unexpected internal error occurred."); }
    }

    /// <summary>
    /// What a failed call did to storage. Only three answers are honest after a write call
    /// fails: nothing was written, it was written but not registered, or nobody can know.
    /// </summary>
    private static string WriteOutcome(ProviderErrorCode code) => code switch
    {
        ProviderErrorCode.OutcomeUnknown => "unknown",
        ProviderErrorCode.RegistrationFailed => "writtenNotRegistered",
        _ => "notWritten"
    };

    /// <summary>
    /// Where a possibly written output would be, for the uncertain outcomes only. It carries
    /// what the caller supplied (the connection, the source document id and the output name
    /// they asked for) and the hash of the bytes sent, never a storage path.
    /// </summary>
    private static object? PossibleOutput(DocumentProviderException ex) =>
        ex.Code is not (ProviderErrorCode.OutcomeUnknown or ProviderErrorCode.RegistrationFailed)
            ? null
            : new
            {
                connectionId = ex.ConnectionId,
                sourceDocumentId = ex.ItemId,
                outputName = (ex as DocumentWriteRecoveryException)?.OutputName,
                expectedSha256 = (ex as DocumentWriteRecoveryException)?.OutputSha256
            };

    private async ValueTask DemandAccessAsync(
        string connectionId,
        ConnectionCapability capability,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(connectionId) ||
            !await CanAccessConnectionAsync(connectionId, capability, cancellationToken).ConfigureAwait(false))
            throw new ConnectionForbiddenException();
    }

    private async ValueTask DemandReferencedContentAccessAsync(
        DocumentPlan plan,
        CancellationToken cancellationToken)
    {
        var connections = plan.Operations.Select(operation => operation switch
            {
                InsertImageOp image when !string.IsNullOrWhiteSpace(image.ImageDocumentId) => image.ImageConnectionId,
                ReplaceImageOp replacement when !string.IsNullOrWhiteSpace(replacement.ImageDocumentId) => replacement.ImageConnectionId,
                BackgroundImageOp background when !string.IsNullOrWhiteSpace(background.ImageDocumentId) => background.ImageConnectionId,
                InsertMediaOp media when !string.IsNullOrWhiteSpace(media.MediaDocumentId) => media.MediaConnectionId,
                _ => null
            })
            .Where(connectionId => !string.IsNullOrWhiteSpace(connectionId))
            .Distinct(StringComparer.Ordinal);

        foreach (var connectionId in connections)
            await DemandAccessAsync(connectionId!, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// <c>apply_reviewed_plan</c>, which a review view calls when the person chooses Apply. Not
    /// in <see cref="AsAIFunctions(OfficeAgentToolsOptions)"/>: an MCP host publishes it for its review view only.
    /// </summary>
    internal AIFunction ReviewedApplyFunction(bool strictToolSchemas) =>
        AIFunctionFactory.Create(ApplyReviewedPlan, Opts(strictToolSchemas ? StrictSchemaOptions : RelaxedSchemaOptions,
            "apply_reviewed_plan",
            "Apply a plan the user reviewed in a preview, only if the document is unchanged since: inputSha256 is the " +
            "preview receipt's inputSha256. A changed document is refused with stale-snapshot and nothing is written. " +
            "Returns what apply_plan returns. Called by the review view when the user chooses Apply; use apply_plan otherwise."));

    private static AIFunctionFactoryOptions Opts(AIJsonSchemaCreateOptions schema, string name, string description) => new()
    {
        Name = name,
        Description = description,
        JsonSchemaCreateOptions = schema,
        ConfigureParameterBinding = parameter => parameter.ParameterType == typeof(string)
            ? new AIFunctionFactoryOptions.ParameterBindingOptions { BindParameter = BindString }
            : default
    };

    /// <summary>
    /// Binds a string parameter from whatever JSON the caller sent. Agents often send planJson
    /// as the plan object itself rather than as a string holding it, and the default binder
    /// throws on that before the tool runs, which an MCP client sees only as "An error occurred
    /// invoking" the tool. An object or array is taken as its JSON text, so a plan sent either way
    /// is parsed and validated as usual. A number or boolean is taken as its text, and any value
    /// that is still wrong is then refused by the tool with a diagnostic of its own.
    /// </summary>
    private static object? BindString(System.Reflection.ParameterInfo parameter, AIFunctionArguments arguments)
    {
        if (!arguments.TryGetValue(parameter.Name!, out var value))
        {
            if (parameter.HasDefaultValue) return parameter.DefaultValue;
            throw new ArgumentException($"The arguments dictionary is missing a value for the required parameter '{parameter.Name}'.", parameter.Name);
        }

        return value switch
        {
            null => parameter.HasDefaultValue ? parameter.DefaultValue : null,
            string text => text,
            JsonElement { ValueKind: JsonValueKind.String } element => element.GetString(),
            JsonElement { ValueKind: JsonValueKind.Null or JsonValueKind.Undefined } => parameter.HasDefaultValue ? parameter.DefaultValue : null,
            JsonElement element => element.GetRawText(),
            JsonNode node when node.GetValueKind() == JsonValueKind.String => node.GetValue<string>(),
            JsonNode node => node.ToJsonString(),
            _ => JsonSerializer.Serialize(value, value.GetType())
        };
    }

    private static Fidelity ParseFidelity(string fidelity) => fidelity?.ToLowerInvariant() switch
    {
        "outline" => Fidelity.Outline,
        "structure" => Fidelity.Structure,
        _ => Fidelity.Content
    };

    private static SpreadsheetValueView ParseSpreadsheetValueView(string value) =>
        value?.Trim().ToLowerInvariant() switch
        {
            "displayed" => SpreadsheetValueView.Displayed,
            "raw" => SpreadsheetValueView.Raw,
            "both" or "" or null => SpreadsheetValueView.Both,
            _ => throw new ArgumentException(
                $"Unknown spreadsheetValueView '{value}'. Expected both, displayed, or raw.", nameof(value))
        };

    /// <summary>
    /// Omitted means the default, <see cref="SaveMode.Replace"/>. A value that is present
    /// but unrecognised is refused rather than defaulted: now that the default writes over
    /// the source, silently treating "NewVerison" as the default would destroy the very
    /// document the caller was trying to preserve.
    /// </summary>
    private static SaveMode ParseSaveMode(string mode)
    {
        var value = mode?.Trim();
        if (string.IsNullOrEmpty(value)) return SaveMode.Replace;

        return value switch
        {
            "NewVersion" => SaveMode.NewVersion,
            "NewDocument" => SaveMode.NewDocument,
            "Replace" => SaveMode.Replace,
            _ => throw new ArgumentException(
                $"Unknown saveMode '{mode}'. Expected NewVersion, NewDocument, or Replace.", nameof(mode))
        };
    }

    /// <summary>
    /// The output name to save under, or <see langword="null"/> for the default. Replace
    /// overwrites the document where it is, so there is no name to give it, and a name sent
    /// with Replace is refused here, naming the argument. It used to reach the provider,
    /// whose message the tool layer does not forward, so the caller learned only that an
    /// argument was wrong. A blank name means the default, as it does for the providers.
    /// </summary>
    private static string? ParseNewName(SaveMode mode, string newName)
    {
        if (string.IsNullOrWhiteSpace(newName)) return null;
        if (mode == SaveMode.Replace)
            throw new ArgumentException(
                "newName applies only to saveMode NewVersion or NewDocument. Replace overwrites the " +
                "document in place and keeps its name: send newName empty or leave it out, or use " +
                "NewVersion to save a renamed copy.",
                nameof(newName));
        return newName;
    }

    /// <summary>Whether this server requires a snapshot and the plan does not carry one.</summary>
    private bool MissingRequiredSnapshot(SnapshotToken? snapshot) =>
        RequirePlanSnapshot && string.IsNullOrWhiteSpace(snapshot?.ETag);

    /// <summary>
    /// The same test on a plan still in JSON form. <c>edit_document</c> reads its plan before
    /// registering the document, so a plan it refuses registers nothing. Names are matched
    /// case-insensitively, as the plan reader matches them.
    /// </summary>
    private bool MissingRequiredSnapshot(JsonObject plan) =>
        RequirePlanSnapshot &&
        !(Member(Member(plan, "snapshot") as JsonObject, "eTag") is JsonValue etag
          && etag.TryGetValue<string>(out var value)
          && !string.IsNullOrWhiteSpace(value));

    private static JsonNode? Member(JsonObject? node, string name) =>
        node?.FirstOrDefault(pair => string.Equals(pair.Key, name, StringComparison.OrdinalIgnoreCase)).Value;

    /// <summary>The least a template is read for: labels are listed at every fidelity.</summary>
    private static readonly InspectOptions LabelInspection = new() { Fidelity = Fidelity.Outline };

    /// <summary>
    /// The first active sensitivity label a template carries, as <c>{id, name}</c>, or
    /// <see langword="null"/>. A document made from the template keeps it.
    /// </summary>
    internal static JsonObject? TemplateLabel(InspectResult inspected)
    {
        var node = inspected.Nodes.FirstOrDefault(n => n.Kind == "sensitivityLabel");
        if (node is null) return null;
        var hash = node.Path.IndexOf('#');
        return new JsonObject
        {
            ["id"] = hash >= 0 ? node.Path.Substring(hash + 1) : node.Path,
            ["name"] = node.Name
        };
    }

    /// <summary>Adds <c>sensitivityLabel</c> to a creation result: the label the new document carries, or null.</summary>
    private static string WithLabel(string resultJson, JsonObject? label)
    {
        if (JsonNode.Parse(resultJson) is not JsonObject result) return resultJson;
        result["sensitivityLabel"] = label;
        return result.ToJsonString(Json);
    }

    /// <summary>The refusal <see cref="RequireSensitivityLabel"/> produces. Nothing was written.</summary>
    private static string SensitivityLabelRequired(string connectionId) =>
        SerializeErrors(
            new[]
            {
                (TemplateDiagnosticCodes.SensitivityLabelRequired,
                 "This server makes documents only from templates that carry a sensitivity label, and this template has " +
                 "none. Nothing was written. Ask the template's owner to label it, or pick a labelled template.")
            },
            connectionId, sourceDocumentId: null);

    /// <summary>The refusal <see cref="RequirePlanSnapshot"/> produces. Nothing was read or written.</summary>
    private static string SnapshotRequired(string connectionId, string? sourceDocumentId) =>
        SerializeErrors(
            new[]
            {
                (ToolErrorCodes.SnapshotRequired,
                 "This server requires every plan to carry the snapshot it was built against. Call " +
                 "inspect_document, copy its snapshot into the plan as snapshot.eTag, and send the plan again.")
            },
            connectionId, sourceDocumentId);

    internal static string ProviderCodeToWire(ProviderErrorCode code) => code switch
    {
        ProviderErrorCode.NotFound => ToolErrorCodes.NotFound,
        ProviderErrorCode.AccessDenied => ToolErrorCodes.AccessDenied,
        ProviderErrorCode.ContentTooLarge => ToolErrorCodes.ContentTooLarge,
        ProviderErrorCode.ExtensionNotAllowed => ToolErrorCodes.ExtensionNotAllowed,
        ProviderErrorCode.VersionConflict => ToolErrorCodes.VersionConflict,
        ProviderErrorCode.InvalidArgument => ToolErrorCodes.InvalidArgument,
        ProviderErrorCode.ConfigurationError => ToolErrorCodes.ConfigurationError,
        ProviderErrorCode.IO => ToolErrorCodes.IOError,
        ProviderErrorCode.AlreadyExists => ToolErrorCodes.AlreadyExists,
        ProviderErrorCode.WriteRejected => ToolErrorCodes.WriteRejected,
        ProviderErrorCode.OutcomeUnknown => ToolErrorCodes.OutcomeUnknown,
        ProviderErrorCode.RegistrationFailed => ToolErrorCodes.RegistrationFailed,
        ProviderErrorCode.SignInRequired => ToolErrorCodes.SignInRequired,
        ProviderErrorCode.ConsentRequired => ToolErrorCodes.ConsentRequired,
        _ => ToolErrorCodes.ProviderError
    };

    /// <summary>
    /// Provider exceptions are host diagnostics and may contain absolute paths,
    /// tenant details, or upstream response text. Tool callers receive a stable,
    /// actionable message keyed by the public provider error code. An invalid-argument
    /// refusal adds the names of the tool's own arguments that reach storage, which are
    /// the caller's words rather than the provider's.
    /// </summary>
    private static string ProviderMessage(ProviderErrorCode code, string? storageArguments) => code switch
    {
        ProviderErrorCode.InvalidArgument when storageArguments is not null =>
            $"The document provider rejected an argument. Check {storageArguments}.",
        ProviderErrorCode.NotFound => "The document or registration was not found.",
        ProviderErrorCode.AccessDenied => "The source is outside the connection boundary or access was denied.",
        ProviderErrorCode.ContentTooLarge => "The document exceeds the connection's size limit.",
        ProviderErrorCode.ExtensionNotAllowed => "The document extension is not allowed by this connection.",
        ProviderErrorCode.VersionConflict => "The document changed after it was opened. Inspect it again before retrying.",
        ProviderErrorCode.InvalidArgument => "The document provider rejected an argument.",
        ProviderErrorCode.ConfigurationError => "The document connection is not configured for this operation.",
        ProviderErrorCode.IO => "The document provider operation failed.",
        ProviderErrorCode.AlreadyExists => "A document with that name already exists.",
        ProviderErrorCode.WriteRejected => "The storage refused the write; nothing was changed.",
        ProviderErrorCode.OutcomeUnknown =>
            "The write failed after it began, so the output may or may not exist. Do not retry blindly: " +
            "open the destination and compare it with the intended output before trying again.",
        ProviderErrorCode.RegistrationFailed =>
            "The document was written but could not be registered. Do not create it again; register it by name.",
        ProviderErrorCode.SignInRequired =>
            "Your sign-in could not be used to reach the file: it is missing, has expired, or needs another step " +
            "such as multi-factor authentication. Sign in again, then retry. Nothing was changed.",
        ProviderErrorCode.ConsentRequired =>
            "This app has not been given permission to reach your files. Ask an administrator to grant admin " +
            "consent to the app in Microsoft Entra, then retry. Nothing was changed.",
        _ => "The document provider operation failed."
    };

    /// <summary>
    /// Parses the plan JSON a tool was given. Accepts either the full plan object,
    /// <c>{ "operations": [ … ] }</c>, or a bare operations array, <c>[ … ]</c> - models
    /// reach for the array form constantly, and rejecting it buys nothing.
    /// </summary>
    private static JsonObject ParsePlanObject(string planJson)
    {
        var node = JsonNode.Parse(planJson)
            ?? throw new JsonException("Plan JSON was null.");

        return node switch
        {
            JsonObject plan => plan,
            JsonArray operations => new JsonObject { ["operations"] = operations.DeepClone() },
            _ => throw new JsonException(
                "Plan JSON must be an operations array [ … ] or an object { \"operations\": [ … ] }.")
        };
    }

    /// <summary>
    /// The verbs that carry a <c>mode</c>, read off <see cref="ITrackedOperation"/> rather
    /// than listed here. A verb that grows a mode is covered the moment it implements the
    /// interface, and a verb that never had one cannot inherit this policy by accident.
    /// </summary>
    private static readonly HashSet<string> TrackedVerbs = new(
        PlanOperationJsonConverter.ByVerb
            .Where(pair => typeof(ITrackedOperation).IsAssignableFrom(pair.Value))
            .Select(pair => pair.Key),
        StringComparer.OrdinalIgnoreCase);

    /// <summary>
    /// Writes the connection's default change mode into every operation that did not name
    /// one. This has to happen on the JSON, before deserializing: once a
    /// <see cref="ChangeTextOp"/> exists, its property initializer has already turned an
    /// absent <c>mode</c> into <see cref="ChangeMode.Tracked"/> and the distinction between
    /// "the agent omitted it" and "the agent asked for Tracked" is gone.
    /// </summary>
    private static JsonObject ApplyDefaultChangeMode(JsonObject planObject, ChangeMode connectionDefault)
    {
        if (connectionDefault == ChangeMode.Tracked) return planObject;
        if (planObject["operations"] is not JsonArray operations) return planObject;

        foreach (var operation in operations)
        {
            if (operation is not JsonObject op) continue;
            if (op["op"]?.GetValue<string>() is not { } verb || !TrackedVerbs.Contains(verb)) continue;
            if (op.ContainsKey("mode")) continue;

            op["mode"] = connectionDefault.ToString();
        }

        return planObject;
    }

    /// <summary>
    /// Writes the connection's default granularity into every <c>changeText</c> that did not
    /// name one. On the JSON for the same reason as <see cref="ApplyDefaultChangeMode"/>: once
    /// deserialized, an absent <c>granularity</c> is indistinguishable from an explicit
    /// <c>Span</c>, and an explicit value must always win.
    /// </summary>
    private static JsonObject ApplyDefaultChangeGranularity(JsonObject planObject, ChangeGranularity connectionDefault)
    {
        if (connectionDefault == ChangeGranularity.Span) return planObject;
        if (planObject["operations"] is not JsonArray operations) return planObject;

        foreach (var operation in operations)
        {
            if (operation is not JsonObject op) continue;
            if (op["op"]?.GetValue<string>() is not { } verb ||
                !string.Equals(verb, "changeText", StringComparison.OrdinalIgnoreCase)) continue;
            // Matched as the plan reader matches names, case-insensitively.
            if (op.Any(pair => string.Equals(pair.Key, "granularity", StringComparison.OrdinalIgnoreCase))) continue;

            op["granularity"] = connectionDefault.ToString();
        }

        return planObject;
    }

    private DocumentPlan DeserializePlan(string planJson, string connectionId) =>
        DeserializePlan(ParsePlanObject(planJson), connectionId);

    private DocumentPlan DeserializePlan(JsonObject planObject, string connectionId) =>
        DeserializePlan(ApplyDefaultChangeGranularity(
            ApplyDefaultChangeMode(planObject, _client.DefaultChangeModeFor(connectionId)),
            _client.DefaultChangeGranularityFor(connectionId)));

    private static DocumentPlan DeserializePlan(JsonObject planObject)
    {
        var plan = planObject.Deserialize<DocumentPlan>(PlanJson)
            ?? throw new JsonException("Plan JSON did not deserialize to a DocumentPlan.");

        // An explicit "operations": null overwrites the empty default, and every consumer
        // downstream enumerates the list. Name the fix rather than let it surface as an
        // internal error the model cannot act on.
        if (plan.Operations is null)
            throw new JsonException(
                "Plan \"operations\" was null; supply an array of operation objects, " +
                "for example { \"operations\": [ { \"op\": \"insert\", ... } ] }.");

        return plan;
    }

    /// <summary>
    /// The report for an inline edit, with the edited document in it. <c>contentBase64</c>
    /// is null whenever there is nothing to hand back - a preview, or a plan that failed -
    /// so an agent that finds it null knows not to look for a document.
    /// </summary>
    private static string SerializeContent(
        ChangeReport report,
        bool committed,
        byte[]? content,
        string? name,
        ApplyReceipt? receipt = null) =>
        JsonSerializer.Serialize(new
        {
            isValid = report.IsValid,
            committed,
            receipt = ReceiptPayload(receipt),
            name,
            contentBase64 = content is null ? null : Convert.ToBase64String(content),
            contentBytes = content?.Length,
            changes = report.Changes.Select(c => new
            {
                c.Verb,
                target = SummariseAnchor(c.Target),
                c.Before, c.After, c.Context, c.BlastRadius,
                capability = c.Capability.ToString(),
                c.Warning
            }),
            errors = report.Errors.Select(e => new
            {
                e.Code, e.Message,
                target = SummariseAnchor(e.Target)
            }),
            calculation = CalculationPayload(report.Calculation)
        }, Json);

    private static string SerializeReport(
        ChangeReport report,
        bool committed,
        DocumentReference? savedReference,
        string? sourceDocumentId = null,
        ApplyReceipt? receipt = null) =>
        JsonSerializer.Serialize(new
        {
            isValid = report.IsValid,
            committed,
            writeOutcome = committed ? "committed" : "notWritten",
            possibleOutput = (object?)null,
            receipt = ReceiptPayload(receipt),
            // Present only for the composite tools, which mint the source id themselves:
            // it lets the agent keep working with the document it just named by path.
            sourceDocumentId,
            outputConnectionId = savedReference?.ConnectionId,
            outputDocumentId = savedReference?.ItemId,
            outputVersion = savedReference?.Version,
            outputName = savedReference?.Name,
            outputContentType = savedReference?.ContentType,
            outputWebUrl = savedReference?.WebUrl,
            summary = ChangeSummaries.ForReport(report, committed, savedReference?.Name),
            changes = report.Changes.Select(c => new
            {
                c.Verb,
                target = SummariseAnchor(c.Target),
                c.Before, c.After, c.Context, c.BlastRadius,
                capability = c.Capability.ToString(),
                c.Warning
            }),
            errors = report.Errors.Select(e => new
            {
                e.Code, e.Message,
                target = SummariseAnchor(e.Target)
            }),
            calculation = CalculationPayload(report.Calculation)
        }, Json);

    /// <summary>The most cells one tool result lists; errors and uncalculated cells come first.</summary>
    internal const int MaximumCalculationCells = 50;

    /// <summary>
    /// The formula calculation section of a tool result, or null when the workbook was not
    /// calculated. Lists new errors in full and at most <see cref="MaximumCalculationCells"/>
    /// cells, errors and uncalculated cells first, so a large workbook cannot flood the context.
    /// </summary>
    internal static object? CalculationPayload(FormulaCalculationReport? calculation)
    {
        if (calculation is null) return null;
        var ordered = calculation.Cells
            .OrderBy(c => c.ValueKind == FormulaValueKind.Error ? 0 : c.Outcome == FormulaOutcome.NotCalculated ? 1 : 2)
            .ToList();
        return new
        {
            engine = calculation.Engine,
            calculated = calculation.Cells.Count(c => c.Outcome == FormulaOutcome.Calculated),
            notCalculated = calculation.Cells.Count(c => c.Outcome == FormulaOutcome.NotCalculated),
            notCalculatedReason = calculation.NotCalculatedReason,
            circularReference = calculation.CircularReference,
            newErrors = calculation.NewErrors.Select(c => new { sheetId = c.SheetId, address = c.Address, formula = c.Formula, value = c.Value }),
            cells = ordered.Take(MaximumCalculationCells).Select(c => new
            {
                sheetId = c.SheetId,
                address = c.Address,
                formula = c.Formula,
                outcome = c.Outcome == FormulaOutcome.Calculated ? "calculated" : "notCalculated",
                value = c.Value,
                reason = c.Reason
            }),
            cellsTruncated = ordered.Count > MaximumCalculationCells
        };
    }

    private static string SerializeError(string code, string message, string? provider = null, string? connectionId = null,
        string? itemId = null, string writeOutcome = "notWritten", object? possibleOutput = null) =>
        JsonSerializer.Serialize(new
        {
            isValid = false,
            committed = false,
            writeOutcome,
            possibleOutput,
            receipt = (ApplyReceipt?)null,
            sourceDocumentId = (string?)null,
            outputConnectionId = (string?)null,
            outputDocumentId = (string?)null,
            outputVersion = (string?)null,
            outputName = (string?)null,
            outputContentType = (string?)null,
            outputWebUrl = (string?)null,
            changes = Array.Empty<object>(),
            errors = new[] { new { Code = code, Message = message, target = (object?)null, provider, connectionId, itemId } },
            calculation = (object?)null
        }, Json);

    /// <summary>
    /// Reports every anchor that could not be bound in one result. Carries the source
    /// documentId so a failed <c>edit_document</c> still leaves the agent with a usable
    /// handle - it can inspect, disambiguate, and retry without registering again.
    /// </summary>
    private static string SerializeErrors(
        IReadOnlyList<(string Code, string Message)> failures,
        string connectionId,
        string? sourceDocumentId) =>
        JsonSerializer.Serialize(new
        {
            isValid = false,
            committed = false,
            writeOutcome = "notWritten",
            possibleOutput = (object?)null,
            receipt = (ApplyReceipt?)null,
            sourceDocumentId,
            outputConnectionId = (string?)null,
            outputDocumentId = (string?)null,
            outputVersion = (string?)null,
            outputName = (string?)null,
            outputContentType = (string?)null,
            outputWebUrl = (string?)null,
            changes = Array.Empty<object>(),
            errors = failures.Select(f => new
            {
                f.Code,
                f.Message,
                target = (object?)null,
                connectionId,
                itemId = sourceDocumentId
            }),
            calculation = (object?)null
        }, Json);

    internal static object? SummariseAnchor(Anchor? anchor) => anchor switch
    {
        null => null,
        TextSpanAnchor t => new { kind = "textSpan", paraId = t.ParaId, expect = t.Expect, occurrence = t.Occurrence },
        StructuralAnchor s => new { kind = "structural", tag = s.Tag, structuralKind = s.Kind },
        NodeAnchor n => new { kind = "node", nodeKind = n.Kind, path = n.Path },
        StyleAnchor s => new { kind = "style", styleId = s.StyleId },
        // Before 1.0 these two fell through to the fallback and reported the C# class name
        // ("CellAnchor") without the sheet, cell or slide, so an agent could not tell what changed.
        CellAnchor c => new { kind = "cell", sheetId = c.SheetId, address = c.Address },
        ShapeAnchor sh => new { kind = "shape", slideId = sh.SlideId, shapeId = sh.ShapeId },
        // Reached by no shipped anchor type; AnchorSummaryTests fails if a new one lands here.
        _ => new { kind = anchor.GetType().Name, anchor.Id }
    };

    internal static object? ReceiptPayload(ApplyReceipt? receipt) => receipt is null
        ? null
        : new
        {
            receiptVersion = receipt.ReceiptVersion,
            planSha256 = receipt.PlanSha256,
            inputSha256 = receipt.InputSha256,
            outputSha256 = receipt.OutputSha256,
            timestampUtc = receipt.TimestampUtc,
            outcome = receipt.Outcome.ToString(),
            revision = new
            {
                author = receipt.Revision.Author,
                timestampUtc = receipt.Revision.TimestampUtc
            },
            actor = receipt.Actor is null ? null : new
            {
                subject = receipt.Actor.Subject,
                issuer = receipt.Actor.Issuer,
                displayName = receipt.Actor.DisplayName
            },
            outputDocument = receipt.OutputDocument is null ? null : new
            {
                provider = receipt.OutputDocument.Provider,
                connectionId = receipt.OutputDocument.ConnectionId,
                itemId = receipt.OutputDocument.ItemId,
                version = receipt.OutputDocument.Version,
                name = receipt.OutputDocument.Name,
                contentType = receipt.OutputDocument.ContentType,
                webUrl = receipt.OutputDocument.WebUrl
            }
        };

    private static object MapOutline(OutlineNode node) => new
    {
        node.Level,
        node.Text,
        paraId = (node.Anchor as TextSpanAnchor)?.ParaId,
        children = node.Children.Select(MapOutline)
    };
}
