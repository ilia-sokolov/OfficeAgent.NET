using System.Diagnostics;
using System.Security.Cryptography;
using System.Text.Json;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using OfficeAgent.Abstractions;

namespace OfficeAgent.Core;

/// <summary>
/// Wires the flow: resolve a handle, open a package, route to a format module,
/// and run inspect / find / validate / apply. Apply validates first, then commits
/// on a separate editable package only when valid and not a dry run. The module
/// stabilises anchor ids before apply and each op is re-validated against live
/// state immediately before it is applied; if any op fails, the source document is
/// left untouched and the failure is returned as a structured <see cref="ValidationError"/>.
/// </summary>
internal sealed class FlowOrchestrator
{
    private readonly OpenXmlPackageService _opc;
    private readonly OpenXmlIngestionLimits _limits;
    private readonly IReadOnlyList<IFormatModule> _modules;
    private readonly FormatRouter _router;
    private readonly PlanValidator _validator = new();
    private readonly TransactionManager _transaction = new();
    private readonly IReadOnlyList<IHandleResolver> _resolvers;
    private readonly ILogger _logger;

    public FlowOrchestrator(IEnumerable<IFormatModule> modules, IEnumerable<IHandleResolver> resolvers)
        : this(modules, resolvers, NullLogger.Instance)
    {
    }

    public FlowOrchestrator(IEnumerable<IFormatModule> modules, IEnumerable<IHandleResolver> resolvers, ILogger logger)
        : this(modules, resolvers, logger, OpenXmlIngestionLimits.Default)
    {
    }

    public FlowOrchestrator(
        IEnumerable<IFormatModule> modules,
        IEnumerable<IHandleResolver> resolvers,
        ILogger logger,
        OpenXmlIngestionLimits limits)
    {
        _modules = modules.ToList();
        _router = new FormatRouter(_modules);
        _resolvers = resolvers.ToList();
        _logger = logger;
        _limits = limits ?? OpenXmlIngestionLimits.Default;
        _limits.Validate();
        _opc = new OpenXmlPackageService(_limits);
    }

    /// <summary>Describes the engine from the modules and ceilings actually registered.</summary>
    /// <summary>Whether the host registered an optional page renderer; reported by discovery.</summary>
    internal bool RenderingAvailable { get; init; }

    /// <summary>The optional formula evaluator; calculation is off without one.</summary>
    internal IFormulaEvaluator? FormulaEvaluator { get; init; }

    public EngineCapabilities Describe() =>
        CapabilityDiscovery.Describe(_modules, _limits, RenderingAvailable, FormulaEvaluator);

    public InspectResult Inspect(DocumentHandle handle, InspectOptions options) =>
        InspectCore(ReadAll(handle), options);

    public IReadOnlyList<FindHit> Find(DocumentHandle handle, FindQuery query) =>
        FindCore(ReadAll(handle), query);

    public ChangeReport Validate(DocumentHandle handle, DocumentPlan plan) =>
        ValidateBytes(ReadAll(handle), plan).Report;

    public ApplyResult Apply(DocumentHandle handle, DocumentPlan plan, ApplyOptions options) =>
        ApplyCore(ReadAll(handle), plan, options, handle, CancellationToken.None);

    public async Task<InspectResult> InspectAsync(DocumentHandle handle, InspectOptions options, CancellationToken cancellationToken) =>
        InspectCore(await ReadAllAsync(handle, cancellationToken).ConfigureAwait(false), options);

    public async Task<IReadOnlyList<FindHit>> FindAsync(DocumentHandle handle, FindQuery query, CancellationToken cancellationToken) =>
        FindCore(await ReadAllAsync(handle, cancellationToken).ConfigureAwait(false), query);

    public async Task<ChangeReport> ValidateAsync(DocumentHandle handle, DocumentPlan plan, CancellationToken cancellationToken) =>
        ValidateBytes(await ReadAllAsync(handle, cancellationToken).ConfigureAwait(false), plan).Report;

    public async Task<ApplyResult> ApplyAsync(DocumentHandle handle, DocumentPlan plan, ApplyOptions options, CancellationToken cancellationToken)
    {
        var bytes = await ReadAllAsync(handle, cancellationToken).ConfigureAwait(false);
        return ApplyCore(bytes, plan, options, handle, cancellationToken);
    }

    private InspectResult InspectCore(byte[] bytes, InspectOptions options)
    {
        using var activity = OfficeAgentTelemetry.ActivitySource.StartActivity("OfficeAgent.Inspect");
        activity?.SetTag("officeagent.bytes", bytes.Length);
        activity?.SetTag("officeagent.fidelity", options.Fidelity.ToString());

        var sw = Stopwatch.StartNew();
        using var package = _opc.Open(bytes, editable: false);
        var module = _router.Route(package);
        var result = OpenXmlPackageService.Guarded(() => module.Inspect(package, options));

        _logger.LogDebug("Inspect {Format} ({Bytes} B, fidelity={Fidelity}) → {Paragraphs} paragraphs, snapshot={Snapshot} in {Elapsed} ms",
            module.Format, bytes.Length, options.Fidelity, result.Paragraphs.Count, result.Snapshot.ETag, sw.ElapsedMilliseconds);
        return result;
    }

    private IReadOnlyList<FindHit> FindCore(byte[] bytes, FindQuery query)
    {
        using var activity = OfficeAgentTelemetry.ActivitySource.StartActivity("OfficeAgent.Find");
        activity?.SetTag("officeagent.bytes", bytes.Length);

        var sw = Stopwatch.StartNew();
        using var package = _opc.Open(bytes, editable: false);
        var module = _router.Route(package);
        var hits = OpenXmlPackageService.Guarded(() => module.Find(package, query));

        _logger.LogDebug("Find {Format} pattern='{Pattern}' → {Hits} hits in {Elapsed} ms",
            module.Format, query.Pattern, hits.Count, sw.ElapsedMilliseconds);
        return hits;
    }

    private ApplyResult ApplyCore(byte[] bytes, DocumentPlan plan, ApplyOptions options, DocumentHandle handle, CancellationToken cancellationToken)
    {
        using var activity = OfficeAgentTelemetry.ActivitySource.StartActivity("OfficeAgent.Apply");
        activity?.SetTag("officeagent.bytes", bytes.Length);
        activity?.SetTag("officeagent.operations", plan.Operations.Count);
        activity?.SetTag("officeagent.dryrun", options.DryRun);

        var sw = Stopwatch.StartNew();
        var (report, _, attemptedAt, revision) = ValidateForApply(bytes, plan);

        // The document takes the trusted author; the receipt keeps what the plan said.
        var trustedAuthor = RevisionAuthorRules.Usable(options.RevisionAuthor);
        var written = trustedAuthor is not null
            ? new RevisionMetadata { Author = trustedAuthor, TimestampUtc = revision.TimestampUtc }
            : revision;
        var planHash = Hash(JsonSerializer.SerializeToUtf8Bytes(plan));
        var inputHash = Hash(bytes);

        // A preview that asks for calculation applies the plan to a scratch copy, so it can
        // show the results - and any formula errors - that committing would produce.
        if (options.DryRun && report.IsValid && options.CalculateFormulas && FormulaEvaluator is not null)
        {
            using var scratch = _opc.Open(bytes, editable: true);
            var scratchModule = _router.Route(scratch);
            if (scratchModule.Format == DocFormatExcel)
            {
                var scratchAliases = scratchModule.Stabilize(scratch);
                var scratchSnapshot = scratchModule.Inspect(scratch, InspectOptions.Default);
                var scratchContext = new ApplyContext(scratch, scratchSnapshot, scratchAliases, written)
                {
                    TrustedAuthor = trustedAuthor
                };
                if (_transaction.ApplyAtomic(scratchContext, plan, scratchModule, cancellationToken).Success)
                {
                    scratchModule.Stabilize(scratch);
                    report = WithCalculation(report, Calculate(scratch, bytes, cancellationToken), options.RejectFormulaErrors);
                }
            }
        }

        if (options.DryRun || !report.IsValid)
        {
            if (!report.IsValid)
                _logger.LogInformation("Apply rejected: {ErrorCount} validation error(s), first={FirstCode}",
                    report.Errors.Count, report.Errors[0].Code);
            else
                _logger.LogDebug("Apply dry-run produced {ChangeCount} proposed change(s) in {Elapsed} ms",
                    report.Changes.Count, sw.ElapsedMilliseconds);
            return new ApplyResult
            {
                Report = report,
                Committed = false,
                Output = null,
                Receipt = Receipt(
                    planHash, inputHash, outputHash: null, attemptedAt,
                    report.IsValid ? ApplyOutcome.Previewed : ApplyOutcome.Rejected,
                    revision, options.Actor)
            };
        }

        using var commitPackage = _opc.Open(bytes, editable: true);
        var commitModule = _router.Route(commitPackage);

        var aliases = commitModule.Stabilize(commitPackage);
        var commitSnapshot = commitModule.Inspect(commitPackage, InspectOptions.Default);
        var context = new ApplyContext(commitPackage, commitSnapshot, aliases, written)
        {
            TrustedAuthor = trustedAuthor
        };

        var outcome = _transaction.ApplyAtomic(context, plan, commitModule, cancellationToken);
        if (!outcome.Success)
        {
            // The message can quote document text, so it stays at Debug.
            _logger.LogWarning("Apply aborted mid-plan: {Code}", outcome.Error!.Code);
            _logger.LogDebug("Apply aborted mid-plan: {Code}: {Message}", outcome.Error.Code, outcome.Error.Message);
            activity?.SetStatus(ActivityStatusCode.Error, outcome.Error.Code);
            return new ApplyResult
            {
                Report = new ChangeReport
                {
                    IsValid = false,
                    Changes = report.Changes,
                    Errors = new[] { outcome.Error! }
                },
                Committed = false,
                Output = null,
                Receipt = Receipt(
                    planHash, inputHash, outputHash: null, attemptedAt,
                    ApplyOutcome.Rejected, revision, options.Actor)
            };
        }

        // Stabilize again before writing. The first pass could only reach what existed
        // then; anything the plan created - a paragraph from `insert`, a row from
        // `insertTableRows` - carries no stable id yet, and would come back from the next
        // inspect named by its position instead. Positions move as soon as anything is
        // added above them, so a caller that built a document in several passes would find
        // its ids pointing at the wrong lines. The returned alias map is discarded: this
        // pass exists to mint ids, and every anchor in this plan was resolved long ago.
        commitModule.Stabilize(commitPackage);

        if (options.CalculateFormulas && FormulaEvaluator is not null && commitModule.Format == DocFormatExcel)
        {
            report = WithCalculation(report, Calculate(commitPackage, bytes, cancellationToken), options.RejectFormulaErrors);
            if (!report.IsValid)
            {
                _logger.LogInformation("Apply rejected: calculation found formula errors and they were asked to be refused");
                return new ApplyResult
                {
                    Report = report,
                    Committed = false,
                    Output = null,
                    Receipt = Receipt(planHash, inputHash, outputHash: null, attemptedAt, ApplyOutcome.Rejected, revision, options.Actor)
                };
            }
        }

        var outputBytes = commitPackage.ToBytes();
        var output = new StreamHandle(new MemoryStream(outputBytes), OutputName(handle));

        _logger.LogInformation("Apply committed {Operations} op(s), {InputBytes} B → {OutputBytes} B in {Elapsed} ms",
            plan.Operations.Count, bytes.Length, outputBytes.Length, sw.ElapsedMilliseconds);
        return new ApplyResult
        {
            Report = report,
            Committed = true,
            Output = output,
            Receipt = Receipt(
                planHash, inputHash, Hash(outputBytes), attemptedAt,
                ApplyOutcome.Committed, revision, options.Actor)
        };
    }

    private const OfficeAgent.Abstractions.DocumentFormat DocFormatExcel = OfficeAgent.Abstractions.DocumentFormat.Excel;

    /// <summary>
    /// Calculates the edited workbook, writes the results into its cached values, and lists
    /// the errors the plan introduced - those the input did not already carry.
    /// </summary>
    private FormulaCalculationReport Calculate(IOpenXmlPackage edited, byte[] input, CancellationToken cancellationToken)
    {
        var evaluator = FormulaEvaluator!;
        var evaluation = evaluator.Evaluate(edited.ToBytes(), cancellationToken);

        using var original = _opc.Open(input, editable: false);
        var existing = SpreadsheetPartUtility.CachedFormulaErrors(
            (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument)original.Package);
        var newErrors = evaluation.Cells
            .Where(cell => cell.Outcome == FormulaOutcome.Calculated && cell.ValueKind == FormulaValueKind.Error &&
                           !(existing.TryGetValue((cell.SheetId, cell.Address), out var before) && before == cell.Value))
            .ToList();

        var written = SpreadsheetPartUtility.WriteCachedValues(
            (DocumentFormat.OpenXml.Packaging.SpreadsheetDocument)edited.Package, evaluation.Cells);
        _logger.LogDebug("Calculated {Calculated} of {Cells} formula cell(s) with {Engine}; wrote {Written} cached value(s)",
            evaluation.Cells.Count(c => c.Outcome == FormulaOutcome.Calculated), evaluation.Cells.Count, evaluator.Name, written);

        return new FormulaCalculationReport
        {
            Engine = evaluator.Name,
            Cells = evaluation.Cells,
            NotCalculatedReason = evaluation.NotCalculatedReason,
            NewErrors = newErrors,
            CircularReference = evaluation.CircularReference
        };
    }

    /// <summary>
    /// Attaches a calculation to the report. With <paramref name="reject"/>, formula errors
    /// become <see cref="ValidationErrorCodes.FormulaError"/> errors and the report invalid.
    /// </summary>
    private static ChangeReport WithCalculation(ChangeReport report, FormulaCalculationReport calculation, bool reject)
    {
        if (!reject || !calculation.HasFormulaErrors)
            return new ChangeReport { IsValid = report.IsValid, Changes = report.Changes, Errors = report.Errors, Calculation = calculation };

        var errors = calculation.NewErrors
            .Select(cell => new ValidationError(
                ValidationErrorCodes.FormulaError,
                $"Sheet {cell.SheetId} cell {cell.Address}: ={cell.Formula} evaluates to {cell.Value}.",
                new CellAnchor { SheetId = cell.SheetId, Address = cell.Address }))
            .ToList();
        if (calculation.CircularReference)
            errors.Add(new ValidationError(
                ValidationErrorCodes.FormulaError,
                "The workbook contains a circular reference, so its formulas could not be calculated."));

        return new ChangeReport
        {
            IsValid = false,
            Changes = report.Changes,
            Errors = report.Errors.Concat(errors).ToList(),
            Calculation = calculation
        };
    }

    private (ChangeReport Report, IFormatModule Module) ValidateBytes(byte[] bytes, DocumentPlan plan)
    {
        using var package = _opc.Open(bytes, editable: false);
        var module = _router.Route(package);
        var snapshot = OpenXmlPackageService.Guarded(() => module.Inspect(package, InspectOptions.Default));
        var context = new ApplyContext(package, snapshot);
        var report = _validator.Validate(context, plan, module);
        return (report, module);
    }

    private (ChangeReport Report, IFormatModule Module, DateTimeOffset AttemptedAt, RevisionMetadata Revision)
        ValidateForApply(byte[] bytes, DocumentPlan plan)
    {
        using var package = _opc.Open(bytes, editable: false);
        var module = _router.Route(package);
        var clock = module is IApplyTimeProvider provider ? provider.Clock : TimeProvider.System;
        var attemptedAt = clock.GetUtcNow().ToUniversalTime();
        var revision = ResolveRevision(plan.Revision, attemptedAt);
        var snapshot = OpenXmlPackageService.Guarded(() => module.Inspect(package, InspectOptions.Default));
        var context = new ApplyContext(package, snapshot, revision: revision);
        return (_validator.Validate(context, plan, module), module, attemptedAt, revision);
    }

    private static RevisionMetadata ResolveRevision(RevisionMetadata? requested, DateTimeOffset attemptedAt) =>
        new()
        {
            Author = requested?.Author ?? "OfficeAgent",
            TimestampUtc = (requested?.TimestampUtc ?? attemptedAt).ToUniversalTime()
        };

    private static ApplyReceipt Receipt(
        string planHash,
        string inputHash,
        string? outputHash,
        DateTimeOffset timestamp,
        ApplyOutcome outcome,
        RevisionMetadata revision,
        AuditActor? actor) => new()
        {
            PlanSha256 = planHash,
            InputSha256 = inputHash,
            OutputSha256 = outputHash,
            TimestampUtc = timestamp,
            Outcome = outcome,
            Revision = revision,
            Actor = actor
        };

    private static string Hash(byte[] bytes)
    {
        using var sha = SHA256.Create();
        return BitConverter.ToString(sha.ComputeHash(bytes)).Replace("-", string.Empty).ToLowerInvariant();
    }

    private Stream ResolveStream(DocumentHandle handle)
    {
        var resolver = _resolvers.FirstOrDefault(r => r.CanResolve(handle))
            ?? throw new NotSupportedException($"No handle resolver for {handle}.");
        return resolver.Resolve(handle);
    }

    private byte[] ReadAll(DocumentHandle handle)
    {
        using var source = ResolveStream(handle);
        return OpenXmlPackageService.ReadBounded(source, _limits.MaximumCompressedBytes);
    }

    private async Task<byte[]> ReadAllAsync(DocumentHandle handle, CancellationToken cancellationToken)
    {
        if (handle is FileHandle file)
        {
            // Checked before reading: a file's length is known, so an oversized one is
            // refused without being loaded at all.
            var length = new FileInfo(file.Path).Length;
            if (length > _limits.MaximumCompressedBytes)
                throw new OpenXmlIngestionLimitException(
                    nameof(_limits.MaximumCompressedBytes), _limits.MaximumCompressedBytes, length);
#if NET8_0_OR_GREATER
            return await File.ReadAllBytesAsync(file.Path, cancellationToken).ConfigureAwait(false);
#else
            cancellationToken.ThrowIfCancellationRequested();
            return await Task.Run(() => File.ReadAllBytes(file.Path), cancellationToken).ConfigureAwait(false);
#endif
        }

        using var source = ResolveStream(handle);
        return await OpenXmlPackageService.ReadBoundedAsync(
            source, _limits.MaximumCompressedBytes, cancellationToken).ConfigureAwait(false);
    }

    private static string OutputName(DocumentHandle handle) => handle switch
    {
        FileHandle f => Path.GetFileName(f.Path),
        StreamHandle s => s.Name ?? "output.docx",
        _ => "output.docx"
    };
}
