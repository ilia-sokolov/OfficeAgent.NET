using System.Diagnostics;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using OfficeAgent.Abstractions;
using OfficeAgent.Core.DocumentProviders;

namespace OfficeAgent.Core;

/// <summary>
/// The public entry point. Composes the engine over one or more format modules and
/// offers the inspect → find → preview → commit surface.
/// </summary>
/// <remarks>
/// <para>
/// Documents are addressed by an opaque, provider-assigned id - never by a filesystem
/// path. Register an existing document with a provider connection via
/// <see cref="RegisterAsync"/>, which returns the document's id, then drive
/// inspect/find/preview/commit with <c>(connectionId, documentId)</c>. The provider
/// stores only the reference (path, URL, …); the host owns the underlying file's
/// lifecycle. In-memory <see cref="StreamHandle"/> content remains supported for
/// callers that already hold bytes and don't need provider-backed storage.
/// </para>
/// <para>
/// Instances are safe for concurrent use; share one per host. Inspect/Find/Validate are
/// pure reads; Apply opens a fresh editable package per call so concurrent edits on
/// different documents do not interfere.
/// </para>
/// </remarks>
public sealed partial class OfficeAgentClient
{
    private readonly IDocumentService _service;
    private readonly DocumentProviderRegistry _providers;
    private readonly IReadOnlyList<IBlankDocumentFactory> _blankDocumentFactories;
    private readonly ILogger _logger;
    private readonly IAuditActorProvider? _auditActorProvider;
    private readonly OfficeAgentClientOptions _options;

    /// <summary>
    /// Initializes a client over format modules, for documents passed in as handles or bytes,
    /// with no storage provider. Modules that can create blank documents are used for creation.
    /// </summary>
    /// <param name="modules">The format modules to register, for example a <c>WordModule</c>.</param>
    public OfficeAgentClient(params IFormatModule[] modules)
        : this(
            new OfficeAgentEngine(modules),
            new DocumentProviderRegistry(Array.Empty<IDocumentProvider>()),
            modules.OfType<IBlankDocumentFactory>().ToArray(),
            loggerFactory: null)
    {
    }

    /// <summary>Initializes a client over a custom document service, with no storage provider.</summary>
    /// <param name="service">The engine the client delegates to.</param>
    public OfficeAgentClient(IDocumentService service)
        : this(service, new DocumentProviderRegistry(Array.Empty<IDocumentProvider>()), NullLoggerFactory.Instance)
    {
    }

    /// <summary>Initializes a client over format modules with provider-backed document access.</summary>
    public OfficeAgentClient(DocumentProviderRegistry providers, params IFormatModule[] modules)
        : this(new OfficeAgentEngine(modules), providers, modules.OfType<IBlankDocumentFactory>().ToArray(), loggerFactory: null)
    {
    }

    /// <summary>Initializes a client with provider-backed document access.</summary>
    public OfficeAgentClient(
        IDocumentService service,
        DocumentProviderRegistry providers,
        ILoggerFactory? loggerFactory = null)
        : this(service, providers, Array.Empty<IBlankDocumentFactory>(), loggerFactory)
    {
    }

    /// <summary>
    /// Initializes a client over a custom document service with factories for formats
    /// that support creating blank documents.
    /// </summary>
    public OfficeAgentClient(
        IDocumentService service,
        DocumentProviderRegistry providers,
        ILoggerFactory? loggerFactory,
        IEnumerable<IBlankDocumentFactory> blankDocumentFactories,
        IAuditActorProvider? auditActorProvider = null)
        : this(service, providers, loggerFactory, blankDocumentFactories, auditActorProvider, options: null)
    {
    }

    /// <summary>
    /// Initializes a client over a service, a provider registry and client-wide options.
    /// </summary>
    public OfficeAgentClient(
        IDocumentService service,
        DocumentProviderRegistry providers,
        ILoggerFactory? loggerFactory,
        IEnumerable<IBlankDocumentFactory> blankDocumentFactories,
        IAuditActorProvider? auditActorProvider,
        OfficeAgentClientOptions? options)
        : this(
            service,
            providers,
            (blankDocumentFactories ?? throw new ArgumentNullException(nameof(blankDocumentFactories))).ToArray(),
            loggerFactory,
            auditActorProvider,
            options)
    {
    }

    private OfficeAgentClient(
        IDocumentService service,
        DocumentProviderRegistry providers,
        IReadOnlyList<IBlankDocumentFactory> blankDocumentFactories,
        ILoggerFactory? loggerFactory,
        IAuditActorProvider? auditActorProvider = null,
        OfficeAgentClientOptions? options = null)
    {
        _service = service ?? throw new ArgumentNullException(nameof(service));
        _providers = providers ?? throw new ArgumentNullException(nameof(providers));
        _logger = (loggerFactory ?? NullLoggerFactory.Instance).CreateLogger(OfficeAgentTelemetry.LogCategory);
        _blankDocumentFactories = blankDocumentFactories;
        _auditActorProvider = auditActorProvider;
        _options = options ?? new OfficeAgentClientOptions();
    }

    // ---- Core surface (DocumentHandle) ----

    /// <summary>Reads a document's structure, text and anchors without changing it.</summary>
    /// <param name="handle">The document to read.</param>
    /// <param name="options">What to include; <see langword="null"/> uses the defaults.</param>
    /// <returns>The inspection, including the snapshot a plan can bind to.</returns>
    public InspectResult Inspect(DocumentHandle handle, InspectOptions? options = null) =>
        _service.Inspect(handle, options ?? InspectOptions.Default);

    /// <summary>Finds text in a document and returns content-verified anchors for each match.</summary>
    /// <param name="handle">The document to search.</param>
    /// <param name="query">The text or pattern to find.</param>
    /// <returns>Every match, in document order; empty when nothing matches.</returns>
    public IReadOnlyList<FindHit> Find(DocumentHandle handle, FindQuery query) =>
        _service.Find(handle, query);

    /// <summary>Validates a plan against a document and reports the changes it would make, writing nothing.</summary>
    /// <param name="handle">The document the plan targets.</param>
    /// <param name="plan">The plan to validate.</param>
    /// <returns>The proposed changes, or the validation errors that would stop the plan.</returns>
    public ChangeReport Preview(DocumentHandle handle, DocumentPlan plan) =>
        DocumentPlanCompatibility.InvalidReport(plan) ?? _service.Validate(handle, plan);

    /// <summary>Applies a plan and produces the edited document; nothing is applied if any operation fails.</summary>
    /// <param name="handle">The document the plan targets.</param>
    /// <param name="plan">The plan to apply.</param>
    /// <returns>The result, carrying the edited document when it committed.</returns>
    public ApplyResult Commit(DocumentHandle handle, DocumentPlan plan) =>
        Apply(handle, plan, ApplyOptions.Commit);

    /// <summary>Applies a plan with explicit options, for example to preview or to commit.</summary>
    /// <param name="handle">The document the plan targets.</param>
    /// <param name="plan">The plan to apply.</param>
    /// <param name="options">How to apply; <see langword="null"/> previews without committing.</param>
    /// <returns>The result of the apply.</returns>
    public ApplyResult Apply(DocumentHandle handle, DocumentPlan plan, ApplyOptions? options = null) =>
        DocumentPlanCompatibility.RejectedResult(plan) ??
        _service.Apply(handle, plan, options ?? ApplyOptions.Preview);

    /// <summary>Reads a document's structure, text and anchors without changing it.</summary>
    /// <param name="handle">The document to read.</param>
    /// <param name="options">What to include; <see langword="null"/> uses the defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <returns>The inspection, including the snapshot a plan can bind to.</returns>
    public Task<InspectResult> InspectAsync(DocumentHandle handle, InspectOptions? options = null, CancellationToken cancellationToken = default) =>
        _service.InspectAsync(handle, options ?? InspectOptions.Default, cancellationToken);

    /// <summary>Finds text in a document and returns content-verified anchors for each match.</summary>
    /// <param name="handle">The document to search.</param>
    /// <param name="query">The text or pattern to find.</param>
    /// <param name="cancellationToken">Cancels the search.</param>
    /// <returns>Every match, in document order; empty when nothing matches.</returns>
    public Task<IReadOnlyList<FindHit>> FindAsync(DocumentHandle handle, FindQuery query, CancellationToken cancellationToken = default) =>
        _service.FindAsync(handle, query, cancellationToken);

    /// <summary>Validates a plan against a document and reports the changes it would make, writing nothing.</summary>
    /// <param name="handle">The document the plan targets.</param>
    /// <param name="plan">The plan to validate.</param>
    /// <param name="cancellationToken">Cancels the validation.</param>
    /// <returns>The proposed changes, or the validation errors that would stop the plan.</returns>
    public Task<ChangeReport> PreviewAsync(DocumentHandle handle, DocumentPlan plan, CancellationToken cancellationToken = default) =>
        DocumentPlanCompatibility.InvalidReport(plan) is { } report
            ? Task.FromResult(report)
            : _service.ValidateAsync(handle, plan, cancellationToken);

    /// <summary>Applies a plan and produces the edited document; nothing is applied if any operation fails.</summary>
    /// <param name="handle">The document the plan targets.</param>
    /// <param name="plan">The plan to apply.</param>
    /// <param name="cancellationToken">Cancels the apply.</param>
    /// <returns>The result, carrying the edited document when it committed.</returns>
    public Task<ApplyResult> CommitAsync(DocumentHandle handle, DocumentPlan plan, CancellationToken cancellationToken = default) =>
        ApplyAsync(handle, plan, ApplyOptions.Commit, cancellationToken);

    /// <summary>Applies a plan with explicit options, for example to preview or to commit.</summary>
    /// <param name="handle">The document the plan targets.</param>
    /// <param name="plan">The plan to apply.</param>
    /// <param name="options">How to apply; <see langword="null"/> previews without committing.</param>
    /// <param name="cancellationToken">Cancels the apply.</param>
    /// <returns>The result of the apply.</returns>
    public Task<ApplyResult> ApplyAsync(DocumentHandle handle, DocumentPlan plan, ApplyOptions? options = null, CancellationToken cancellationToken = default) =>
        DocumentPlanCompatibility.RejectedResult(plan) is { } result
            ? Task.FromResult(result)
            : _service.ApplyAsync(handle, plan, options ?? ApplyOptions.Preview, cancellationToken);

    // ---- In-memory byte overload ----

    /// <summary>Reads a document held in memory, without changing it.</summary>
    /// <param name="document">The document's bytes.</param>
    /// <param name="options">What to include; <see langword="null"/> uses the defaults.</param>
    /// <returns>The inspection, including the snapshot a plan can bind to.</returns>
    public InspectResult Inspect(byte[] document, InspectOptions? options = null) =>
        Inspect(new StreamHandle(new MemoryStream(document, writable: false)), options);

    // ---- Provider-backed surface ----

    /// <summary>
    /// Registers an existing document with a configured provider connection and returns
    /// its canonical reference, including the provider-assigned opaque
    /// <see cref="DocumentReference.ItemId"/>. The provider stores only the reference
    /// (path, URL, drive id, …), not the bytes - the host owns the underlying file's
    /// lifecycle. <paramref name="source"/> is provider-specific: a filesystem path for
    /// the filesystem provider, or a SharePoint/OneDrive URL or <c>driveId/itemId</c>
    /// pair for the SharePoint provider. The
    /// connection id alone selects the provider, whatever its type.
    /// </summary>
    public async Task<DocumentReference> RegisterAsync(
        string connectionId,
        string source,
        CancellationToken cancellationToken = default)
    {
        var provider = _providers.ResolveConnection(connectionId);
        var reference = await provider.RegisterAsync(source, cancellationToken).ConfigureAwait(false);
        _logger.LogInformation(
            "Provider register {Provider}:{ConnectionId} → {ItemId}",
            provider.Provider, provider.ConnectionId, reference.ItemId);
        return reference;
    }

    /// <summary>
    /// Creates a new document inside a configured connection: mints an empty but valid
    /// package for the format implied by <paramref name="name"/>'s extension, optionally
    /// applies <paramref name="plan"/> to it, and writes the result through the provider,
    /// which registers it and returns its opaque id.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The plan is applied in memory <em>before</em> anything is written, so a plan that
    /// fails validation leaves no trace: the returned result has
    /// <see cref="ProviderApplyResult.Committed"/> <see langword="false"/>, a
    /// <see langword="null"/> <see cref="ProviderApplyResult.Document"/>, and the errors
    /// to act on. Nothing is ever overwritten - a name already in use fails with
    /// <see cref="ProviderErrorCode.AlreadyExists"/>.
    /// </para>
    /// <para>
    /// On the result, <see cref="ProviderApplyResult.Committed"/> means "the document was
    /// created", and when <paramref name="plan"/> is <see langword="null"/> the
    /// <see cref="ProviderApplyResult.Report"/> is a synthetic empty valid report - the
    /// type is shared with <see cref="CommitAsync(DocumentReference, DocumentPlan, SaveDocumentOptions?, CancellationToken)"/>
    /// so both reach an agent as the same JSON shape.
    /// </para>
    /// <para>
    /// A blank Word document holds a single empty body paragraph, which inspection
    /// addresses as paragraph id <c>auto-0000</c>. A blank PowerPoint deck holds one
    /// slide with an empty title paragraph at <c>slide256/shape2/p0</c>. An initial plan
    /// targets the anchor for the selected format.
    /// </para>
    /// <para>
    /// Only the format-independent part of <paramref name="name"/> is checked before the
    /// package is minted; connection-specific naming rules (the extension allow-list and
    /// bare file name) are the provider's and are applied last, when the result
    /// is written.
    /// </para>
    /// </remarks>
    /// <exception cref="DocumentProviderException">
    /// The connection is unknown, its provider cannot create documents
    /// (<see cref="IDocumentCreatingProvider"/>), no format module can mint the requested
    /// format, or the provider refused the write.
    /// </exception>
    public async Task<ProviderApplyResult> CreateAsync(
        string connectionId,
        string name,
        DocumentPlan? plan = null,
        CancellationToken cancellationToken = default)
    {
        if (plan is not null && DocumentPlanCompatibility.InvalidReport(plan) is { } incompatible)
            return new ProviderApplyResult { Report = incompatible, Committed = false };

        var (provider, creator) = CreatingProvider(connectionId);
        var bytes = CreateBlankDocument(name, provider);
        return await CreateCoreAsync(provider, creator, name, bytes, plan, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Creates a new document inside a configured connection that starts as a copy of
    /// <paramref name="template"/> rather than the built-in blank, optionally applies
    /// <paramref name="plan"/> to it, and writes the result through the provider.
    /// </summary>
    /// <remarks>
    /// <para>
    /// The template may live in any connection the client can read, and is never written to.
    /// A Word, PowerPoint or Excel template (<c>.dotx</c>, <c>.potx</c>, <c>.xltx</c>) becomes an
    /// ordinary document: its main part is retyped as a <c>.docx</c>, <c>.pptx</c> or
    /// <c>.xlsx</c> one, so Office opens the output as a document rather than as a template.
    /// An ordinary document used as a template is copied as it is. A macro-enabled template or
    /// document is refused with <see cref="MacroEnabledDocumentException"/>.
    /// </para>
    /// <para>
    /// <paramref name="name"/>'s extension must be the document extension of the template's
    /// format (<c>.docx</c> for a Word template, and so on), or the call fails with
    /// <see cref="ProviderErrorCode.InvalidArgument"/> before anything is written. Otherwise
    /// the result is that of
    /// <see cref="CreateAsync(string, string, DocumentPlan?, CancellationToken)"/>: the plan is
    /// validated before the write, a name in use fails with
    /// <see cref="ProviderErrorCode.AlreadyExists"/>, and the receipt's input hash is that of
    /// the document the plan was applied to.
    /// </para>
    /// </remarks>
    /// <exception cref="DocumentProviderException">
    /// The connection cannot create documents, the template cannot be read, the name does not
    /// match the template's format, or the provider refused the write.
    /// </exception>
    /// <exception cref="MacroEnabledDocumentException">The template is macro-enabled.</exception>
    public async Task<ProviderApplyResult> CreateFromTemplateAsync(
        string connectionId,
        string name,
        DocumentReference template,
        DocumentPlan? plan = null,
        CancellationToken cancellationToken = default)
    {
        if (template is null) throw new ArgumentNullException(nameof(template));
        if (plan is not null && DocumentPlanCompatibility.InvalidReport(plan) is { } incompatible)
            return new ProviderApplyResult { Report = incompatible, Committed = false };

        var (provider, creator) = CreatingProvider(connectionId);
        try
        {
            ValidateDocumentName(name);
        }
        catch (ArgumentException ex)
        {
            throw new DocumentProviderException(
                ProviderErrorCode.InvalidArgument, ex.Message, provider.Provider, provider.ConnectionId, itemId: null);
        }

        var converted = await ReadTemplateAsync(template, cancellationToken).ConfigureAwait(false);
        var extension = Path.GetExtension(name);
        if (!string.Equals(extension, converted.DocumentExtension, StringComparison.OrdinalIgnoreCase))
            throw new DocumentProviderException(
                ProviderErrorCode.InvalidArgument,
                $"The template is a {converted.Format} file, so the new document's name must end in " +
                $"'{converted.DocumentExtension}', not '{extension}'. Nothing was written.",
                provider.Provider, provider.ConnectionId, itemId: null);

        return await CreateCoreAsync(provider, creator, name, converted.Bytes, plan, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Saves a document the caller holds the bytes of, such as a file attached to a chat, as a
    /// new document inside a configured connection, optionally applying <paramref name="plan"/>
    /// first, and returns the stored document.
    /// </summary>
    /// <remarks>
    /// The content gets the checks a template gets: it is held to the ingestion limits, an
    /// encrypted or macro-enabled file is refused, and a Word, PowerPoint or Excel template is
    /// saved as an ordinary document. <paramref name="name"/>'s extension must be the document
    /// extension of the content's format, or the call fails with
    /// <see cref="ProviderErrorCode.InvalidArgument"/> before anything is written. The provider
    /// decides where the document goes, as for
    /// <see cref="CreateAsync(string, string, DocumentPlan?, CancellationToken)"/>; a name in
    /// use fails with <see cref="ProviderErrorCode.AlreadyExists"/>.
    /// </remarks>
    /// <exception cref="DocumentProviderException">
    /// The connection cannot create documents, the name does not match the content's format,
    /// or the provider refused the write.
    /// </exception>
    /// <exception cref="MacroEnabledDocumentException">The content is macro-enabled.</exception>
    public async Task<ProviderApplyResult> CreateFromContentAsync(
        string connectionId,
        string name,
        Stream content,
        DocumentPlan? plan = null,
        CancellationToken cancellationToken = default)
    {
        if (content is null) throw new ArgumentNullException(nameof(content));
        if (plan is not null && DocumentPlanCompatibility.InvalidReport(plan) is { } incompatible)
            return new ProviderApplyResult { Report = incompatible, Committed = false };

        var (provider, creator) = CreatingProvider(connectionId);
        try
        {
            ValidateDocumentName(name);
        }
        catch (ArgumentException ex)
        {
            throw new DocumentProviderException(
                ProviderErrorCode.InvalidArgument, ex.Message, provider.Provider, provider.ConnectionId, itemId: null);
        }

        var bytes = await OpenXmlPackageService.ReadBoundedAsync(
            content, IngestionLimits.MaximumCompressedBytes, cancellationToken).ConfigureAwait(false);
        var converted = TemplatePackages.AsDocument(bytes, IngestionLimits);
        var extension = Path.GetExtension(name);
        if (!string.Equals(extension, converted.DocumentExtension, StringComparison.OrdinalIgnoreCase))
            throw new DocumentProviderException(
                ProviderErrorCode.InvalidArgument,
                $"The content is a {converted.Format} file, so its name must end in " +
                $"'{converted.DocumentExtension}', not '{extension}'. Nothing was written.",
                provider.Provider, provider.ConnectionId, itemId: null);

        return await CreateCoreAsync(provider, creator, name, converted.Bytes, plan, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>The provider behind a connection, which must be able to create documents.</summary>
    private (IDocumentProvider Provider, IDocumentCreatingProvider Creator) CreatingProvider(string connectionId)
    {
        var provider = _providers.ResolveConnection(connectionId);
        if (provider is not IDocumentCreatingProvider creator)
            throw new DocumentProviderException(
                ProviderErrorCode.ConfigurationError,
                $"The '{provider.Provider}' connection '{connectionId}' does not support creating documents; " +
                "register an existing document instead.",
                provider.Provider, connectionId, itemId: null);
        return (provider, creator);
    }

    /// <summary>
    /// Reads a template and returns the document bytes a new file or a batch output starts
    /// from. Creation and the template workflows share it, so every path that makes a
    /// document from a template refuses and retypes in the same way.
    /// </summary>
    internal async Task<TemplatePackages.Converted> ReadTemplateAsync(
        DocumentReference template, CancellationToken cancellationToken)
    {
        byte[] bytes;
        using (var content = await OpenWithTelemetryAsync(template, cancellationToken).ConfigureAwait(false))
            bytes = await OpenXmlPackageService.ReadBoundedAsync(
                content.Stream, IngestionLimits.MaximumCompressedBytes, cancellationToken).ConfigureAwait(false);
        return TemplatePackages.AsDocument(bytes, IngestionLimits);
    }

    /// <summary>The ingestion ceilings of the engine behind this client.</summary>
    private OpenXmlIngestionLimits IngestionLimits =>
        (_service as OfficeAgentEngine)?.Limits ?? OpenXmlIngestionLimits.Default;

    /// <summary>
    /// The shared body of creation: applies the plan to the starting bytes in memory, then
    /// writes the result through the provider. Nothing is written when the plan fails.
    /// </summary>
    private async Task<ProviderApplyResult> CreateCoreAsync(
        IDocumentProvider provider,
        IDocumentCreatingProvider creator,
        string name,
        byte[] bytes,
        DocumentPlan? plan,
        CancellationToken cancellationToken)
    {
        var report = new ChangeReport { IsValid = true };
        ApplyReceipt? receipt = null;

        if (plan is not null)
        {
            // Every supplied plan is validated, including an empty one: its Format and
            // Snapshot are part of the contract, and a plan that disagrees with the
            // document should fail before anything is written rather than after.
            plan = await ResolveImageReferencesAsync(plan, cancellationToken).ConfigureAwait(false);
            using var applied = await ApplyAsync(
                new StreamHandle(new MemoryStream(bytes, writable: false), name),
                plan,
                WithCalculation(Attributed(dryRun: false, explicitActor: null), provider),
                cancellationToken).ConfigureAwait(false);

            if (!applied.Committed)
            {
                // Document names stay out of logs above Debug: they often say what a document is about.
                _logger.LogInformation(
                    "Provider create rejected for {Provider}:{ConnectionId} - initial plan invalid",
                    provider.Provider, provider.ConnectionId);
                _logger.LogDebug("Rejected create was named '{Name}'", name);
                return new ProviderApplyResult
                {
                    Report = applied.Report,
                    Committed = false,
                    Receipt = applied.Receipt
                };
            }

            bytes = applied.ToBytes();
            report = applied.Report;
            receipt = applied.Receipt;
        }

        using var output = new MemoryStream(bytes, writable: false);
        using var activity = OfficeAgentTelemetry.ActivitySource.StartActivity("OfficeAgent.Provider.Create");
        activity?.SetTag("officeagent.provider", provider.Provider);
        activity?.SetTag("officeagent.connectionId", provider.ConnectionId);
        activity?.SetTag("officeagent.bytes", bytes.Length);

        var sw = Stopwatch.StartNew();
        var created = await StorageWrite.RunAsync(provider, itemId: null, name, bytes,
            token => creator.CreateAsync(name, output, token), cancellationToken).ConfigureAwait(false);

        _logger.LogInformation(
            "Provider create {Provider}:{ConnectionId} → {ItemId} ({Bytes} B, {Operations} initial op(s)) in {Elapsed} ms",
            provider.Provider, provider.ConnectionId, created.ItemId, bytes.Length,
            plan?.Operations.Count ?? 0, sw.ElapsedMilliseconds);
        _logger.LogDebug("Created {ItemId} as '{Name}'", created.ItemId, name);

        return new ProviderApplyResult
        {
            Report = report,
            Committed = true,
            Document = created,
            Receipt = receipt is null ? null : WithOutputDocument(receipt, created)
        };
    }

    /// <summary>
    /// Mints the empty package a new document starts from and returns its bytes, choosing
    /// the format module from the requested file name's extension. No provider is involved
    /// and nothing is stored: this is the starting point for a caller that holds its own
    /// document content, and the first step of the provider-backed
    /// <see cref="CreateAsync(string, string, DocumentPlan?, CancellationToken)"/>.
    /// </summary>
    /// <param name="name">A bare file name whose extension selects the format, such as <c>report.docx</c>.</param>
    /// <returns>The bytes of an empty but valid document with at least one addressable anchor.</returns>
    /// <exception cref="ArgumentException">The name is unusable, or no registered module can create that format.</exception>
    public byte[] CreateBlank(string name)
    {
        ValidateDocumentName(name);

        var extension = Path.GetExtension(name);
        var factory = _blankDocumentFactories.FirstOrDefault(candidate =>
            !string.IsNullOrWhiteSpace(candidate.Extension) &&
            string.Equals(extension, candidate.Extension, StringComparison.OrdinalIgnoreCase));
        if (extension.Length == 0 || factory is null)
            throw new ArgumentException(
                $"No registered format module can create a document named '{name}'. " +
                $"Creatable extensions: {(_blankDocumentFactories.Count == 0 ? "none (register a format module such as AddWordFormat())" : string.Join(", ", _blankDocumentFactories.Select(item => item.Extension)))}.",
                nameof(name));

        return factory.CreateBlank();
    }

    /// <summary>
    /// The format-independent checks on a new document's name, applied before anything is
    /// read or minted.
    /// </summary>
    private static void ValidateDocumentName(string name)
    {
        if (string.IsNullOrWhiteSpace(name))
            throw new ArgumentException(
                "A document name is required, including its extension (for example 'report.docx').",
                nameof(name));

        // Control characters and path separators are refused up front, before the name can
        // reach a log line or an error message: the connection-specific rules run later, at
        // the provider, and by then a name carrying an escape sequence has already been
        // written to the host's log.
        if (name.Any(character => char.IsControl(character)) ||
            name.IndexOfAny(PortableInvalidDocumentNameChars) >= 0)
            throw new ArgumentException(
                "A document name must be a bare file name without path separators, control characters, or other invalid filename characters.",
                nameof(name));

        // Surrounding whitespace and a trailing dot are silently stripped by Windows, so a
        // name carrying them would register under one spelling and land on disk under
        // another. Reject them here rather than let the extension lookup fail obscurely.
        if (!string.Equals(name, name.Trim(), StringComparison.Ordinal) ||
            name.EndsWith(".", StringComparison.Ordinal))
            throw new ArgumentException(
                $"The document name '{name}' must not begin or end with whitespace or end with a dot.",
                nameof(name));
    }

    /// <summary>
    /// Describes what this engine supports as configured: wire versions, registered
    /// formats and their verbs, host ingestion ceilings, and every connection registered
    /// here.
    /// </summary>
    /// <remarks>
    /// This client has no access policy of its own, so it reports every registered
    /// connection and leaves <see cref="ConnectionCapabilities.Allowed"/> empty: it does
    /// not know who is asking. The Agent Framework adapter holds the policy and fills in
    /// the capabilities the caller actually has, dropping connections they cannot use.
    /// </remarks>
    public EngineCapabilities DescribeCapabilities()
    {
        var engine = _service as ICapabilityReportingService
            ?? throw new NotSupportedException(
                "The configured IDocumentService does not report capabilities. " +
                "Implement ICapabilityReportingService to support discovery.");

        var described = engine.Describe();

        return new EngineCapabilities
        {
            Contracts = described.Contracts,
            Formats = described.Formats,
            Limits = described.Limits,
            RenderingAvailable = described.RenderingAvailable,
            FormulaCalculation = described.FormulaCalculation,
            RequiresInspection = described.RequiresInspection,
            Connections = _providers.All
                .Select(provider => new ConnectionCapabilities
                {
                    ConnectionId = provider.ConnectionId,
                    Provider = provider.Provider,
                    CalculatesFormulas = described.FormulaCalculation is not null
                        && provider is IConnectionCalculationDefaults { CalculateFormulas: true }
                })
                .OrderBy(connection => connection.ConnectionId, StringComparer.Ordinal)
                .ToList()
        };
    }

    /// <summary>The extensions a registered module can mint a blank document for.</summary>
    public IReadOnlyList<string> CreatableExtensions =>
        _blankDocumentFactories
            .Select(factory => factory.Extension)
            .Where(extension => !string.IsNullOrWhiteSpace(extension))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();

    /// <summary>
    /// <see cref="CreateBlank"/> for the provider path, where a rejected name is a provider
    /// error carrying the connection it was rejected for, not an argument error.
    /// </summary>
    private byte[] CreateBlankDocument(string name, IDocumentProvider provider)
    {
        try
        {
            return CreateBlank(name);
        }
        catch (ArgumentException ex)
        {
            throw new DocumentProviderException(
                ProviderErrorCode.InvalidArgument, ex.Message,
                provider.Provider, provider.ConnectionId, itemId: null);
        }
    }

    private static readonly char[] PortableInvalidDocumentNameChars =
        { '<', '>', ':', '"', '|', '?', '*', '/', '\\', '\0' };

    /// <summary>Removes a document from a registered provider connection.</summary>
    public Task RemoveAsync(
        DocumentReference reference,
        CancellationToken cancellationToken = default)
    {
        var provider = _providers.Resolve(reference);
        return provider.RemoveAsync(reference, cancellationToken);
    }

    /// <summary>Removes a provider document registration by its opaque id.</summary>
    public Task RemoveAsync(
        string connectionId,
        string documentId,
        CancellationToken cancellationToken = default) =>
        RemoveAsync(ReferenceFor(connectionId, documentId), cancellationToken);

    /// <summary>Opens a document and returns its canonical current reference plus bytes.</summary>
    public Task<DocumentContent> OpenReadAsync(
        DocumentReference reference,
        CancellationToken cancellationToken = default) =>
        OpenWithTelemetryAsync(reference, cancellationToken);

    /// <summary>Opens a provider document by its opaque connection and document ids.</summary>
    public Task<DocumentContent> OpenReadAsync(
        string connectionId,
        string documentId,
        CancellationToken cancellationToken = default) =>
        OpenReadAsync(ReferenceFor(connectionId, documentId), cancellationToken);

    /// <summary>Inspects a provider document.</summary>
    public async Task<InspectResult> InspectAsync(
        DocumentReference reference,
        InspectOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        using var content = await OpenWithTelemetryAsync(reference, cancellationToken).ConfigureAwait(false);
        return await InspectAsync(
            new StreamHandle(content.Stream, content.Reference.Name), options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Finds content in a provider document.</summary>
    public async Task<IReadOnlyList<FindHit>> FindAsync(
        DocumentReference reference,
        FindQuery query,
        CancellationToken cancellationToken = default)
    {
        using var content = await OpenWithTelemetryAsync(reference, cancellationToken).ConfigureAwait(false);
        return await FindAsync(
            new StreamHandle(content.Stream, content.Reference.Name), query, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Previews a plan against a provider document without saving.</summary>
    public async Task<ChangeReport> PreviewAsync(
        DocumentReference reference,
        DocumentPlan plan,
        CancellationToken cancellationToken = default)
    {
        using var result = await PreviewWithReceiptAsync(reference, plan, cancellationToken).ConfigureAwait(false);
        return result.Report;
    }

    /// <summary>
    /// Previews a provider document and returns the audit receipt alongside the change
    /// report. No provider write occurs and the receipt has no output hash or reference.
    /// </summary>
    public async Task<ApplyResult> PreviewWithReceiptAsync(
        DocumentReference reference,
        DocumentPlan plan,
        CancellationToken cancellationToken = default)
    {
        if (DocumentPlanCompatibility.RejectedResult(plan) is { } rejected)
            return rejected;

        plan = await ResolveImageReferencesAsync(plan, cancellationToken).ConfigureAwait(false);
        var provider = _providers.Resolve(reference);
        using var content = await OpenWithTelemetryAsync(provider, reference, cancellationToken).ConfigureAwait(false);
        return await ApplyAsync(
            new StreamHandle(content.Stream, content.Reference.Name),
            plan,
            WithCalculation(Attributed(dryRun: true, explicitActor: null), provider),
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>
    /// Applies a plan to a provider document in memory and returns the edited document in
    /// <see cref="ApplyResult.Output"/> without saving it anywhere, for example to render the
    /// pages a plan would change before anyone applies it. Nothing is written through the
    /// provider and the receipt has no output reference.
    /// </summary>
    public async Task<ApplyResult> ApplyWithoutSavingAsync(
        string connectionId,
        string documentId,
        DocumentPlan plan,
        CancellationToken cancellationToken = default)
    {
        if (DocumentPlanCompatibility.RejectedResult(plan) is { } rejected)
            return rejected;

        var reference = ReferenceFor(connectionId, documentId);
        plan = await ResolveImageReferencesAsync(plan, cancellationToken).ConfigureAwait(false);
        var provider = _providers.Resolve(reference);
        using var content = await OpenWithTelemetryAsync(provider, reference, cancellationToken).ConfigureAwait(false);
        return await ApplyAsync(
            new StreamHandle(content.Stream, content.Reference.Name),
            plan,
            WithCalculation(Attributed(dryRun: false, explicitActor: null), provider),
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Commits a plan and saves the result through the selected provider.</summary>
    public Task<ProviderApplyResult> CommitAsync(
        DocumentReference reference,
        DocumentPlan plan,
        SaveDocumentOptions? options = null,
        CancellationToken cancellationToken = default) =>
        CommitCoreAsync(reference, plan, options, asDocument: false, cancellationToken);

    /// <summary>
    /// The body of a provider commit. With <paramref name="asDocument"/> the source is a
    /// template, and the plan is applied to it retyped as a document; the template itself is
    /// only read, and the output is saved beside it under the requested name.
    /// </summary>
    private async Task<ProviderApplyResult> CommitCoreAsync(
        DocumentReference reference,
        DocumentPlan plan,
        SaveDocumentOptions? options,
        bool asDocument,
        CancellationToken cancellationToken)
    {
        if (DocumentPlanCompatibility.InvalidReport(plan) is { } incompatible)
            return new ProviderApplyResult { Report = incompatible, Committed = false };

        plan = await ResolveImageReferencesAsync(plan, cancellationToken).ConfigureAwait(false);
        var provider = _providers.Resolve(reference);
        var saveOpts = options ?? new SaveDocumentOptions();
        using var content = await OpenWithTelemetryAsync(provider, reference, cancellationToken).ConfigureAwait(false);
        var source = new StreamHandle(content.Stream, content.Reference.Name);
        if (asDocument)
        {
            var original = await OpenXmlPackageService.ReadBoundedAsync(
                content.Stream, IngestionLimits.MaximumCompressedBytes, cancellationToken).ConfigureAwait(false);
            var converted = TemplatePackages.AsDocument(original, IngestionLimits);
            source = new StreamHandle(new MemoryStream(converted.Bytes, writable: false), saveOpts.NewName ?? content.Reference.Name);
        }

        using var result = await ApplyAsync(
            source,
            plan,
            WithCalculation(Attributed(dryRun: false, saveOpts.Actor), provider),
            cancellationToken).ConfigureAwait(false);

        // The bytes just edited are the bytes that would be saved, so this check and the save
        // see the same document.
        if (!string.IsNullOrWhiteSpace(saveOpts.ExpectedInputSha256) && result.Receipt is { } read &&
            !string.Equals(read.InputSha256, saveOpts.ExpectedInputSha256!.Trim(), StringComparison.OrdinalIgnoreCase))
        {
            _logger.LogInformation(
                "Provider commit refused for {Provider}:{ConnectionId}/{ItemId} - the document changed since it was previewed",
                provider.Provider, provider.ConnectionId, reference.ItemId);
            return new ProviderApplyResult
            {
                Report = ChangeReport.Invalid(new ValidationError(
                    ValidationErrorCodes.StaleSnapshot,
                    "The document changed after it was previewed, so the previewed change was not saved. Preview it again.")),
                Committed = false,
                Receipt = new ApplyReceipt
                {
                    ReceiptVersion = read.ReceiptVersion,
                    PlanSha256 = read.PlanSha256,
                    InputSha256 = read.InputSha256,
                    TimestampUtc = read.TimestampUtc,
                    Outcome = ApplyOutcome.Rejected,
                    Revision = read.Revision,
                    Actor = read.Actor
                }
            };
        }

        if (!result.Committed)
        {
            _logger.LogInformation(
                "Provider commit rejected for {Provider}:{ConnectionId}/{ItemId} - plan invalid",
                provider.Provider, provider.ConnectionId, reference.ItemId);
            return new ProviderApplyResult
            {
                Report = result.Report,
                Committed = false,
                Receipt = result.Receipt
            };
        }

        var bytes = result.ToBytes();
        using var output = new MemoryStream(bytes, writable: false);
        using var saveActivity = OfficeAgentTelemetry.ActivitySource.StartActivity("OfficeAgent.Provider.Save");
        saveActivity?.SetTag("officeagent.provider", provider.Provider);
        saveActivity?.SetTag("officeagent.connectionId", provider.ConnectionId);
        saveActivity?.SetTag("officeagent.itemId", reference.ItemId);
        saveActivity?.SetTag("officeagent.save_mode", saveOpts.Mode.ToString());
        saveActivity?.SetTag("officeagent.bytes", bytes.Length);

        var sw = Stopwatch.StartNew();
        var saved = await StorageWrite.RunAsync(provider, reference.ItemId, saveOpts.NewName, bytes,
            token => provider.SaveAsync(content.Reference, output, saveOpts, token), cancellationToken).ConfigureAwait(false);

        _logger.LogInformation(
            "Provider save {Provider}:{ConnectionId} {Source} → {Destination} ({Bytes} B, mode={Mode}) in {Elapsed} ms",
            provider.Provider, provider.ConnectionId, reference.ItemId, saved.ItemId, bytes.Length, saveOpts.Mode, sw.ElapsedMilliseconds);

        return new ProviderApplyResult
        {
            Report = result.Report,
            Committed = true,
            Document = saved,
            Receipt = result.Receipt is null ? null : WithOutputDocument(result.Receipt, saved)
        };
    }

    /// <summary>Adds the connection's calculation settings, when its provider declares any.</summary>
    private static ApplyOptions WithCalculation(ApplyOptions options, IDocumentProvider provider) =>
        provider is IConnectionCalculationDefaults { CalculateFormulas: true } calculation
            ? new ApplyOptions
            {
                DryRun = options.DryRun,
                Actor = options.Actor,
                RevisionAuthor = options.RevisionAuthor,
                CalculateFormulas = true,
                RejectFormulaErrors = calculation.RejectFormulaErrors
            }
            : options;

    // ── Opaque-id overloads (connection id selects the provider) ──────────────

    /// <summary>Inspects a provider document by <c>(connectionId, documentId)</c>, where <paramref name="documentId"/> is the opaque id returned by <see cref="RegisterAsync"/> or a save.</summary>
    public Task<InspectResult> InspectAsync(string connectionId, string documentId, InspectOptions? options = null, CancellationToken cancellationToken = default) =>
        InspectAsync(ReferenceFor(connectionId, documentId), options, cancellationToken);

    /// <summary>Finds content in a provider document by <c>(connectionId, documentId)</c>.</summary>
    public Task<IReadOnlyList<FindHit>> FindAsync(string connectionId, string documentId, FindQuery query, CancellationToken cancellationToken = default) =>
        FindAsync(ReferenceFor(connectionId, documentId), query, cancellationToken);

    /// <summary>Previews a plan against a provider document by <c>(connectionId, documentId)</c>.</summary>
    public Task<ChangeReport> PreviewAsync(string connectionId, string documentId, DocumentPlan plan, CancellationToken cancellationToken = default) =>
        PreviewAsync(ReferenceFor(connectionId, documentId), plan, cancellationToken);

    /// <summary>Previews a provider document and returns its report plus audit receipt.</summary>
    public Task<ApplyResult> PreviewWithReceiptAsync(
        string connectionId,
        string documentId,
        DocumentPlan plan,
        CancellationToken cancellationToken = default) =>
        PreviewWithReceiptAsync(ReferenceFor(connectionId, documentId), plan, cancellationToken);

    /// <summary>Commits a plan against a provider document by <c>(connectionId, documentId)</c>.</summary>
    public Task<ProviderApplyResult> CommitAsync(string connectionId, string documentId, DocumentPlan plan, SaveDocumentOptions? options = null, CancellationToken cancellationToken = default) =>
        CommitAsync(ReferenceFor(connectionId, documentId), plan, options, cancellationToken);

    /// <summary>
    /// Returns the change mode a connection applies to an operation that does not state
    /// one. Hosts that build plans in code set <see cref="ChangeTextOp.Mode"/> themselves;
    /// this is for surfaces that accept a plan from an agent, where an absent <c>mode</c>
    /// should follow the connection's review policy rather than a single global rule.
    /// Unknown connections yield <see cref="ChangeMode.Tracked"/>.
    /// </summary>
    public ChangeMode DefaultChangeModeFor(string connectionId) =>
        _providers.DefaultChangeModeFor(connectionId);

    /// <summary>
    /// Returns the granularity a connection applies to a <c>changeText</c> that does not state
    /// one. Hosts that build plans in code set <see cref="ChangeTextOp.Granularity"/>
    /// themselves; this is for surfaces that accept a plan from an agent. Unknown connections
    /// yield <see cref="ChangeGranularity.Span"/>.
    /// </summary>
    public ChangeGranularity DefaultChangeGranularityFor(string connectionId) =>
        _providers.DefaultChangeGranularityFor(connectionId);

    /// <summary>
    /// Lists documents in a connection without registering them. Each entry's
    /// <see cref="DocumentListEntry.Source"/> is what <see cref="RegisterAsync"/> accepts for
    /// that connection.
    /// </summary>
    /// <exception cref="DocumentProviderException">
    /// The connection is unknown, or its provider does not implement
    /// <see cref="IDocumentListingProvider"/> (<see cref="ProviderErrorCode.ConfigurationError"/>),
    /// or the provider refused the query.
    /// </exception>
    public async Task<DocumentListPage> ListAsync(
        string connectionId,
        DocumentListQuery query,
        CancellationToken cancellationToken = default)
    {
        if (query is null) throw new ArgumentNullException(nameof(query));
        var provider = _providers.ResolveListing(connectionId);
        var page = await provider.ListAsync(query, cancellationToken).ConfigureAwait(false);
        _logger.LogInformation(
            "Provider list {Provider}:{ConnectionId} → {Count} entries",
            provider.Provider, provider.ConnectionId, page.Items.Count);
        return page;
    }

    /// <summary>
    /// Describes, for every configured connection, whether it can be listed and where its
    /// templates are. Like <see cref="DescribeCapabilities"/>, it applies no access policy.
    /// </summary>
    public IReadOnlyList<ConnectionListing> DescribeListings() => _providers.DescribeListings();

    /// <summary>
    /// The in-memory store behind a connection, or <see langword="null"/> when that
    /// connection is backed by real storage.
    /// </summary>
    /// <remarks>
    /// An ephemeral connection has no path or URL to name a document by, so content has to
    /// enter and leave through the store itself. Everything else about it - inspect, find,
    /// preview, apply - goes through the ordinary provider surface, which is the point:
    /// the agent works with an opaque id exactly as it would against storage.
    /// </remarks>
    public MemoryDocumentProvider? EphemeralConnection(string connectionId) =>
        string.IsNullOrWhiteSpace(connectionId)
            ? null
            : _providers.All
                .OfType<MemoryDocumentProvider>()
                .FirstOrDefault(provider =>
                    string.Equals(provider.ConnectionId, connectionId, StringComparison.Ordinal));

    // ── Internal helpers ──────────────────────────────────────────────────────

    private DocumentReference ReferenceFor(string connectionId, string documentId)
    {
        var provider = _providers.ResolveConnection(connectionId);
        return DocumentReference.For(provider.Provider, connectionId, documentId);
    }

    private Task<DocumentContent> OpenWithTelemetryAsync(DocumentReference reference, CancellationToken cancellationToken) =>
        OpenWithTelemetryAsync(_providers.Resolve(reference), reference, cancellationToken);

    private async Task<DocumentContent> OpenWithTelemetryAsync(IDocumentProvider provider, DocumentReference reference, CancellationToken cancellationToken)
    {
        using var activity = OfficeAgentTelemetry.ActivitySource.StartActivity("OfficeAgent.Provider.Open");
        activity?.SetTag("officeagent.provider", provider.Provider);
        activity?.SetTag("officeagent.connectionId", provider.ConnectionId);
        activity?.SetTag("officeagent.itemId", reference.ItemId);

        var sw = Stopwatch.StartNew();
        try
        {
            var content = await provider.OpenReadAsync(reference, cancellationToken).ConfigureAwait(false);
            _logger.LogDebug(
                "Provider open {Provider}:{ConnectionId}/{ItemId} → {Bytes} B, version={Version} in {Elapsed} ms",
                provider.Provider, provider.ConnectionId, reference.ItemId,
                content.Stream.CanSeek ? content.Stream.Length : -1,
                content.Reference.Version, sw.ElapsedMilliseconds);
            return content;
        }
        catch (DocumentProviderException ex)
        {
            activity?.SetStatus(ActivityStatusCode.Error, ex.Code.ToString());
            _logger.LogWarning(
                "Provider open failed for {Provider}:{ConnectionId}/{ItemId}: {Code} - {Message}",
                provider.Provider, provider.ConnectionId, reference.ItemId, ex.Code, ex.Message);
            throw;
        }
    }

    // ---- Plan preprocessing ----

    /// <summary>
    /// Walks the plan and resolves any operation that references an image by
    /// <c>(ImageConnectionId, ImageDocumentId)</c> into its base64 form by reading the
    /// bytes from the configured provider. The original plan is returned unchanged when no
    /// operation references a provider id.
    /// </summary>
    private async Task<DocumentPlan> ResolveImageReferencesAsync(DocumentPlan plan, CancellationToken cancellationToken)
    {
        if (plan.Operations.Count == 0) return plan;

        static bool NeedsResolving(PlanOperation op) => op switch
        {
            InsertImageOp i => !string.IsNullOrEmpty(i.ImageDocumentId),
            ReplaceImageOp r => !string.IsNullOrEmpty(r.ImageDocumentId),
            BackgroundImageOp b => !string.IsNullOrEmpty(b.ImageDocumentId),
            _ => false
        };

        if (!plan.Operations.Any(NeedsResolving)) return plan;

        var rewritten = new List<PlanOperation>(plan.Operations.Count);
        foreach (var op in plan.Operations)
        {
            if (op is InsertImageOp image && !string.IsNullOrEmpty(image.ImageDocumentId))
            {
                var bytes = await OpenImageBytesAsync(image.ImageConnectionId!, image.ImageDocumentId!, cancellationToken).ConfigureAwait(false);
                // Every field is carried across, the change mode included: this rewrite
                // exists to substitute the bytes, and an operation that came back with a
                // different mode than it was sent with would be a redline the caller did
                // not ask for - or the loss of one they did.
                rewritten.Add(new InsertImageOp
                {
                    Target = image.Target,
                    Base64Bytes = Convert.ToBase64String(bytes),
                    ImageType = image.ImageType,
                    WidthPx = image.WidthPx,
                    HeightPx = image.HeightPx,
                    Position = image.Position,
                    AltText = image.AltText,
                    Mode = image.Mode
                });
            }
            else if (op is ReplaceImageOp replacement && !string.IsNullOrEmpty(replacement.ImageDocumentId))
            {
                var bytes = await OpenImageBytesAsync(replacement.ImageConnectionId!, replacement.ImageDocumentId!, cancellationToken).ConfigureAwait(false);
                rewritten.Add(new ReplaceImageOp
                {
                    Target = replacement.Target,
                    Base64Bytes = Convert.ToBase64String(bytes),
                    ImageType = replacement.ImageType,
                    Fit = replacement.Fit,
                    Description = replacement.Description,
                    Mode = replacement.Mode
                });
            }
            else if (op is BackgroundImageOp background && !string.IsNullOrEmpty(background.ImageDocumentId))
            {
                var bytes = await OpenImageBytesAsync(background.ImageConnectionId!, background.ImageDocumentId!, cancellationToken).ConfigureAwait(false);
                rewritten.Add(new BackgroundImageOp
                {
                    Target = background.Target,
                    Base64Bytes = Convert.ToBase64String(bytes),
                    ImageType = background.ImageType,
                    Opacity = background.Opacity
                });
            }
            else
            {
                rewritten.Add(op);
            }
        }

        return new DocumentPlan
        {
            ContractVersion = plan.ContractVersion,
            Format = plan.Format,
            Snapshot = plan.Snapshot,
            Revision = plan.Revision,
            Operations = rewritten
        };
    }

    private AuditActor? ResolveActor(AuditActor? explicitActor) =>
        explicitActor ?? _auditActorProvider?.GetCurrentActor();

    /// <summary>The apply options carrying who is acting and, when the host opts in, the author to write.</summary>
    private ApplyOptions Attributed(bool dryRun, AuditActor? explicitActor)
    {
        var actor = ResolveActor(explicitActor);
        return new ApplyOptions
        {
            DryRun = dryRun,
            Actor = actor,
            RevisionAuthor = _options.RevisionAuthorFromActor ? actor?.DisplayName : null
        };
    }

    private static ApplyReceipt WithOutputDocument(ApplyReceipt receipt, DocumentReference document) => new()
    {
        ReceiptVersion = receipt.ReceiptVersion,
        PlanSha256 = receipt.PlanSha256,
        InputSha256 = receipt.InputSha256,
        OutputSha256 = receipt.OutputSha256,
        TimestampUtc = receipt.TimestampUtc,
        Outcome = receipt.Outcome,
        Revision = receipt.Revision,
        Actor = receipt.Actor,
        OutputDocument = document
    };

    private async Task<byte[]> OpenImageBytesAsync(string connectionId, string documentId, CancellationToken cancellationToken)
    {
        var reference = ReferenceFor(connectionId, documentId);
        using var content = await OpenWithTelemetryAsync(reference, cancellationToken).ConfigureAwait(false);
        if (content.Stream is MemoryStream ms)
            return ms.ToArray();
        using var copy = new MemoryStream();
        await content.Stream.CopyToAsync(copy, 81920, cancellationToken).ConfigureAwait(false);
        return copy.ToArray();
    }

    // ---- Back-compat statics (delegate to ApplyResult instance methods) ----

    /// <summary>
    /// Deprecated. Prefer <see cref="ApplyResult.ToBytes"/>.
    /// </summary>
    public static byte[] ToBytes(ApplyResult result) => result.ToBytes();

    /// <summary>
    /// Deprecated. Prefer <see cref="ApplyResult.Save"/>.
    /// </summary>
    public static void Save(ApplyResult result, string path) => result.Save(path);
}
