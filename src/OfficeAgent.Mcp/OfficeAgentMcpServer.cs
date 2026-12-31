using OfficeAgent.Rendering;
using System.Text.Json;
using Microsoft.AspNetCore.Http;
using ModelContextProtocol.AspNetCore;
using Microsoft.Extensions.AI;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.DependencyInjection.Extensions;
using ModelContextProtocol.Server;
using OfficeAgent.Abstractions;
using OfficeAgent.AgentFramework;
using OfficeAgent.Core;
using OfficeAgent.Core.DocumentProviders;
using OfficeAgent.SharePoint;
using OfficeAgent.PowerPoint;
using OfficeAgent.Excel;
using OfficeAgent.Excel.Calculation;
using OfficeAgent.Word;

namespace OfficeAgent.Mcp;

/// <summary>
/// Composition root shared by the stdio and HTTP hosts: turns
/// <see cref="OfficeAgentMcpOptions"/> into provider registrations and projects
/// <see cref="OfficeAgentTools"/> as MCP tools.
/// </summary>
public static class OfficeAgentMcpServer
{
    /// <summary>The MCP server name advertised during initialization.</summary>
    public const string ServerName = "officeagent";

    /// <summary>
    /// The version the server reports in <c>serverInfo</c> and <c>/healthz</c>: the package version,
    /// prerelease label included, without the source-control suffix after <c>+</c>.
    /// </summary>
    /// <remarks>
    /// The four-part assembly version cannot carry a prerelease label, so a candidate built as
    /// 1.0.0-rc.1 once reported itself as the final 1.0.0. It is only the fallback now.
    /// </remarks>
    internal static string ReportedVersion(string? informationalVersion, Version? assemblyVersion)
    {
        var informational = informationalVersion?.Split('+')[0].Trim();
        return !string.IsNullOrEmpty(informational)
            ? informational!
            : assemblyVersion?.ToString(3) ?? "0.0.0";
    }

    internal static string CommandLineHelp(string version) => $"""
        officeagent-mcp {version}

        Usage:
          officeagent-mcp [--stdio] [--config FILE]   Start the MCP server (HTTP by default, --stdio for local MCP clients)
          officeagent-mcp cli <command> [options]     Run the OfficeAgent command line
          officeagent-mcp --bridge                    Run the library bridge protocol
          officeagent-mcp --install-pdfium            Install PDFium for local PDF rendering
          officeagent-mcp --version                   Print the version
          officeagent-mcp --help                      Show this help

        Docs: docs/mcp-server.md
        """;

    /// <summary>
    /// Instructions advertised to MCP clients: the same contract the in-process
    /// Microsoft.Extensions.AI tools teach, plus registration guidance when enabled, and
    /// an inventory of the configured connections when registration or creation is
    /// enabled, so the agent knows which connectionIds exist.
    /// </summary>
    public static string InstructionsFor(OfficeAgentMcpOptions options, bool includeConnectionInventory = true)
    {
        var creationEnabled = CreationEnabled(options);
        var hasConnections = HasConnections(options);
        var registrationEnabled = RegistrationEnabled(options);

        if (ParseToolProfile(options.ToolProfile) == OfficeAgentToolProfile.Copilot)
            return OfficeAgentTools.CopilotPromptGuidance
                + (ReviewsBeforeSave(options) && registrationEnabled ? OfficeAgentTools.CopilotReviewPromptGuidance : string.Empty)
                + (includeConnectionInventory
                    ? CopilotInventory(options, registrationEnabled, creationEnabled)
                    : string.Empty);

        if (ParseToolProfile(options.ToolProfile) == OfficeAgentToolProfile.Edit)
            return OfficeAgentTools.CorePromptGuidance + OfficeAgentTools.EditPromptGuidance
                + (options.RequirePlanSnapshot ? OfficeAgentTools.SnapshotRequiredPromptGuidance : string.Empty)
                + (includeConnectionInventory
                    ? ConnectionInventory(options, registrationEnabled, creationEnabled)
                    : string.Empty);

        return (ParseGuidance(options.Guidance) == OfficeAgentGuidance.OnDemand
                ? OfficeAgentTools.CorePromptGuidance
                : OfficeAgentTools.SystemPromptGuidance)
            + (options.RequirePlanSnapshot ? OfficeAgentTools.SnapshotRequiredPromptGuidance : string.Empty)
            + (registrationEnabled ? RegistrationGuidance(options) : string.Empty)
            + (creationEnabled ? OfficeAgentTools.CreationPromptGuidance : string.Empty)
            + (HasEphemeral(options) ? OfficeAgentTools.EphemeralPromptGuidance : string.Empty)
            + (options.AllowInlineContent ? OfficeAgentTools.InlineContentPromptGuidance : string.Empty)
            + (includeConnectionInventory
                ? ConnectionInventory(options, registrationEnabled, creationEnabled)
                : string.Empty);
    }

    /// <summary>
    /// The registration guidance, without its edit_documents line where a plan must carry its
    /// snapshot: that tool is not offered there.
    /// </summary>
    private static string RegistrationGuidance(OfficeAgentMcpOptions options)
    {
        if (!options.RequirePlanSnapshot) return OfficeAgentTools.RegistrationPromptGuidance;
        var lines = OfficeAgentTools.RegistrationPromptGuidance.Split('\n')
            .Where(line => !line.TrimStart().StartsWith("- edit_documents(", StringComparison.Ordinal));
        return string.Join("\n", lines);
    }

    /// <summary>
    /// Lists the host-configured connections and the enabled staging operations so the
    /// agent can address documents without guessing connectionIds.
    /// </summary>
    private static string ConnectionInventory(
        OfficeAgentMcpOptions options,
        bool registrationEnabled,
        bool creationEnabled)
    {
        var session = HasEphemeral(options)
            ? new[]
            {
                $"- \"{EphemeralId(options)}\" (session): documents live here for this run only, " +
                "held by the server rather than in storage; import_document_content puts one in and " +
                "export_document_content takes the result out." +
                (creationEnabled ? " create_document makes a new document in it; the name's extension picks the format." : string.Empty)
            }
            : Array.Empty<string>();

        var lines = session
            .Concat(StorageConnections.Describe(options).Select(c =>
                $"- \"{c.ConnectionId}\" ({c.Kind.Provider}):"
                + (registrationEnabled ? $" a register_document source is {c.Kind.Source}." : string.Empty)
                + (creationEnabled && c.HasCreationTarget && AllowsCreatableExtension(c.AllowedExtensions)
                    ? $" create_document {c.Kind.Creation}; the name's extension picks the format."
                    : creationEnabled && !c.HasCreationTarget
                        ? " create_document is not configured for this connection."
                        : creationEnabled
                            ? " create_document is not available because this connection allows no creatable extension."
                            : string.Empty)))
            .ToList();

        return lines.Count == 0
            ? string.Empty
            : "\n\nConfigured connections (use these connectionId values; never ask the user for them):\n"
                + string.Join("\n", lines);
    }

    /// <summary>
    /// The connection list for the Copilot profile, named in its own tools' terms: what a
    /// source is, and whether new documents can be made there.
    /// </summary>
    private static string CopilotInventory(
        OfficeAgentMcpOptions options,
        bool registrationEnabled,
        bool creationEnabled)
    {
        var session = HasEphemeral(options)
            ? new[]
            {
                $"- \"{EphemeralId(options)}\": files made or saved here last for this conversation only."
            }
            : Array.Empty<string>();

        var lines = session
            .Concat(StorageConnections.Describe(options).Select(c =>
                $"- \"{c.ConnectionId}\" ({c.Kind.Provider}):"
                + (registrationEnabled ? $" a source is {c.Kind.Source}." : string.Empty)
                + (creationEnabled && c.HasCreationTarget && AllowsCreatableExtension(c.AllowedExtensions)
                    ? " New documents can be made here."
                    : creationEnabled ? " New documents cannot be made here." : string.Empty)
                + (c.ReadOnly == true ? " Read-only." : string.Empty)))
            .ToList();

        return lines.Count == 0
            ? string.Empty
            : "\n\nConnections (use these connectionId values; never ask the user for them):\n"
                + string.Join("\n", lines);
    }

    /// <summary>
    /// Registers the OfficeAgent engine, the configured document providers, and the
    /// tool projection with the host's service collection.
    /// </summary>
    public static IServiceCollection AddOfficeAgentMcp(this IServiceCollection services, OfficeAgentMcpOptions options)
    {
        if (options is null) throw new ArgumentNullException(nameof(options));

        // No configuration at all is not an error: EphemeralId supplies a session
        // connection, so the server starts usable rather than exiting. StartupNotice tells
        // the operator that is what happened.
        AddFormats(services);
        services.AddOfficeAgent();
        services.TryAddSingleton(new OfficeAgentClientOptions
        {
            RevisionAuthorFromActor = options.RevisionAuthorFromActor
        });
        services.TryAddSingleton<IAuditActorProvider, OnBehalfOfActorProvider>();
        services.TryAddSingleton<IConnectionAccessPolicy, AllowAllConnectionAccessPolicy>();
        services.TryAddSingleton<ITrustedPrincipalAccessor, AnonymousPrincipalAccessor>();

        // Parsed before anything is registered so a bad value names itself at startup
        // rather than silently leaving the connection on the global default.
        for (var index = 0; index < options.FileSystemConnections.Count; index++)
        {
            var connection = options.FileSystemConnections[index];
            ParseChangeMode(connection.DefaultChangeMode, connection.ConnectionId);
            ParseChangeGranularity(connection.DefaultChangeGranularity, connection.ConnectionId);
            ParseTemplateLocation(connection.TemplateLocation, connection.ConnectionId);
            ValidateFileSystemTemplatesFolder(connection, index);
        }
        for (var index = 0; index < options.SharePointConnections.Count; index++)
        {
            var connection = options.SharePointConnections[index];
            ParseChangeMode(connection.DefaultChangeMode, connection.ConnectionId);
            ParseChangeGranularity(connection.DefaultChangeGranularity, connection.ConnectionId);
            ParseTemplateLocation(connection.TemplateLocation, connection.ConnectionId);
            ValidateSharePointFolder(connection, connection.TemplatesFolder, "TemplatesFolder", index);
            ValidateSharePointFolder(connection, connection.OutputFolder, "OutputFolder", index);
            if (!string.IsNullOrWhiteSpace(connection.ClientSecret) && !string.IsNullOrWhiteSpace(connection.ManagedIdentityClientId))
                throw new InvalidOperationException(
                    $"SharePoint connection '{connection.ConnectionId}' sets both ClientSecret and ManagedIdentityClientId. Set one: " +
                    $"remove OfficeAgent__SharePointConnections__{index}__ClientSecret to use the managed identity.");
            if (!string.IsNullOrWhiteSpace(connection.RegistrationIndexPath) && !string.IsNullOrWhiteSpace(connection.RegistrationStoreUri))
                throw new InvalidOperationException(
                    $"SharePoint connection '{connection.ConnectionId}' sets both RegistrationIndexPath and RegistrationStoreUri. Set one: " +
                    $"remove OfficeAgent__SharePointConnections__{index}__RegistrationIndexPath to share registrations between replicas.");
            if (!string.IsNullOrWhiteSpace(connection.RegistrationStoreUri) &&
                !(Uri.TryCreate(connection.RegistrationStoreUri.Trim(), UriKind.Absolute, out var storeUri) && storeUri.Scheme == Uri.UriSchemeHttps))
                throw new InvalidOperationException(
                    $"SharePoint connection '{connection.ConnectionId}' has OfficeAgent__SharePointConnections__{index}__RegistrationStoreUri " +
                    $"'{connection.RegistrationStoreUri}'. Expected an https:// Azure Blob Storage container URL.");
            if (connection.ReadOnly && !string.IsNullOrWhiteSpace(connection.OutputFolder))
                throw new InvalidOperationException(
                    $"SharePoint connection '{connection.ConnectionId}' is ReadOnly but names an output folder. A read-only " +
                    $"connection saves nothing: remove OfficeAgent__SharePointConnections__{index}__OutputFolder, or turn ReadOnly off.");
            if (connection.ReadOnly &&
                (!string.IsNullOrWhiteSpace(connection.CreationDriveId) || !string.IsNullOrWhiteSpace(connection.CreationFolderItemId)))
                throw new InvalidOperationException(
                    $"SharePoint connection '{connection.ConnectionId}' is ReadOnly but names a creation folder. A read-only " +
                    $"connection creates nothing: remove OfficeAgent__SharePointConnections__{index}__CreationDriveId and " +
                    "CreationFolderItemId, or turn ReadOnly off.");
        }
        var profile = ParseToolProfile(options.ToolProfile);
        if (options.ReviewBeforeSave && profile != OfficeAgentToolProfile.Copilot)
            throw new InvalidOperationException(
                "OfficeAgent:ReviewBeforeSave is on, but OfficeAgent:ToolProfile is not Copilot. ReviewBeforeSave changes the " +
                "Copilot profile's revise_document and update_workbook; the full profile reviews with preview_plan. Set " +
                "ToolProfile to Copilot, or turn ReviewBeforeSave off.");
        if (options.ReviewBeforeSave && !options.ReviewApp)
            throw new InvalidOperationException(
                "OfficeAgent:ReviewBeforeSave is on, but OfficeAgent:ReviewApp is off, so no edit could ever be saved. " +
                "Turn ReviewApp on, or turn ReviewBeforeSave off.");
        StorageConnections.Validate(options);
        if (options.AccessRules is { Count: > 0 } && !options.TrustEasyAuthPrincipal)
            throw new InvalidOperationException(
                "OfficeAgent:AccessRules is set, but OfficeAgent:TrustEasyAuthPrincipal is off, so the server has no signed-in " +
                "user to check the rules against. Run behind Easy Auth that refuses unauthenticated requests and turn " +
                "TrustEasyAuthPrincipal on, or remove the rules.");
        if (options.AccessRules is { Count: > 0 } accessRules) _ = new GroupAccessPolicy(accessRules);
        if (!string.IsNullOrWhiteSpace(options.Receipts?.StoreUri) &&
            !(Uri.TryCreate(options.Receipts!.StoreUri.Trim(), UriKind.Absolute, out var receiptUri) && receiptUri.Scheme == Uri.UriSchemeHttps))
            throw new InvalidOperationException(
                $"OfficeAgent:Receipts:StoreUri is '{options.Receipts.StoreUri}'. Expected an https:// Azure Blob Storage container URL.");
        if (!string.IsNullOrWhiteSpace(options.RecentSaves?.StoreUri) &&
            !(Uri.TryCreate(options.RecentSaves!.StoreUri.Trim(), UriKind.Absolute, out var recentUri) && recentUri.Scheme == Uri.UriSchemeHttps))
            throw new InvalidOperationException(
                $"OfficeAgent:RecentSaves:StoreUri is '{options.RecentSaves.StoreUri}'. Expected an https:// Azure Blob Storage container URL.");
        if (options.StatelessHttp && HasEphemeral(options))
            throw new InvalidOperationException(
                "StatelessHttp is on, but a session connection is configured. A session connection keeps documents for " +
                "one MCP session, and a stateless server has none: remove EphemeralConnectionId or turn StatelessHttp off.");

        if (HasEphemeral(options))
        {
            // Over HTTP one process serves every caller, so each MCP session gets its own
            // partition, keyed by the session id the transport assigned. A stdio host has no
            // HTTP context and keeps the one shared partition its single user owns.
            services.AddHttpContextAccessor();
            var http = new HttpContextAccessor();
            services.AddMemoryDocumentProvider(EphemeralId(options), o =>
            {
                o.Partition = () => SessionPartition(http.HttpContext);
                o.MaximumTotalBytes = options.EphemeralMaximumTotalBytes;
                o.AllowedExtensions = CreatableExtensions.Value.ToList();
                o.CalculateFormulas = options.EphemeralCalculateFormulas;
                o.RejectFormulaErrors = options.EphemeralRejectFormulaErrors;
            });
        }

        foreach (var connection in options.FileSystemConnections)
        {
            services.AddFileSystemDocumentProvider(connection.ConnectionId, connection.RootPath, o =>
            {
                o.MaximumBytes = connection.MaximumBytes;
                o.AllowedExtensions = connection.AllowedExtensions.ToArray();
                o.DefaultChangeMode = ParseChangeMode(connection.DefaultChangeMode, connection.ConnectionId);
                o.DefaultChangeGranularity = ParseChangeGranularity(connection.DefaultChangeGranularity, connection.ConnectionId);
                o.CalculateFormulas = connection.CalculateFormulas;
                o.RejectFormulaErrors = connection.RejectFormulaErrors;
                o.TemplatesFolder = string.IsNullOrWhiteSpace(connection.TemplatesFolder) ? null : connection.TemplatesFolder.Trim();
                o.TemplateLocation = ParseTemplateLocation(connection.TemplateLocation, connection.ConnectionId);
                o.ReadOnly = connection.ReadOnly;
            });
        }

        foreach (var connection in options.SharePointConnections)
        {
            var captured = connection;
            services.AddSingleton<IDocumentProvider>(sp => CreateSharePointProvider(sp, captured));
        }

        StorageConnections.Register(services, options);

        services.AddSingleton(sp => new OfficeAgentTools(
            sp.GetRequiredService<OfficeAgentClient>(),
            sp.GetRequiredService<IConnectionAccessPolicy>(),
            sp.GetRequiredService<ITrustedPrincipalAccessor>())
        {
            RequirePlanSnapshot = options.RequirePlanSnapshot,
            RequireSensitivityLabel = options.RequireSensitivityLabel,
            RecentSaves = CreateRecentSaveStore(options)
        });
        return services;
    }

    /// <summary>Builds the MCP tool list, adding independently enabled staging and connection-discovery tools.</summary>
    public static IList<McpServerTool> CreateTools(OfficeAgentTools tools, OfficeAgentMcpOptions options)
    {
        if (tools is null) throw new ArgumentNullException(nameof(tools));
        if (options is null) throw new ArgumentNullException(nameof(options));
        var creationEnabled = CreationEnabled(options);
        var hasConnections = HasConnections(options);

        var toolList = tools
            .AsAIFunctions(new OfficeAgentToolsOptions
            {
                AllowRegistration = RegistrationEnabled(options),
                AllowCreation = creationEnabled,
                AllowInlineContent = options.AllowInlineContent,
                AllowEphemeralDocuments = HasEphemeral(options),
                // With no connection configured there is no connectionId any of the
                // document tools could be given, so they are left out rather than offered
                // and failed on first use.
                AllowConnectionAddressing = hasConnections,
                StrictToolSchemas = options.StrictToolSchemas,
                // Names only the kinds of storage this server has, so an agent is never told
                // to pass a source no connection accepts.
                SourceDescription = HasStorage(options) ? StorageConnections.SourceDescription(options) : null,
                Profile = ParseToolProfile(options.ToolProfile),
                Renderer = RendererFor(options.Rendering),
                RenderDpi = options.Rendering.Dpi,
                MaximumRenderedPages = options.Rendering.MaximumPages,
                ReviewBeforeSave = ReviewsBeforeSave(options),
                Guidance = ParseGuidance(options.Guidance)
            })
            .Select(function => McpServerTool.Create(function, WithReviewLink(function.Name, ToolAnnotations.For(function.Name), options)))
            .ToList();

        // The review view shows a preview from a linked tool and applies with apply_reviewed_plan.
        if (toolList.Any(tool => ReviewLinked(tool.ProtocolTool.Name, options)))
            toolList.Add(ReviewApp.ApplyReviewedTool(tools, options.StrictToolSchemas));

        // A tool is the reliable discovery channel for either staging capability; unlike
        // server instructions, clients consistently surface it.
        if (hasConnections && (options.AllowRegistration || creationEnabled))
            toolList.Add(ConnectionsTool(tools, options, creationEnabled));

        if (CompactResponsesOn(options))
        {
            var keepSummary = ParseToolProfile(options.ToolProfile) == OfficeAgentToolProfile.Copilot;
            toolList = toolList.Select(tool => CompactResponses.Wrap(tool, keepSummary)).ToList();
        }
        return toolList;
    }

    /// <summary>
    /// Whether results are written in the compact format: as configured, or by profile when
    /// <see cref="OfficeAgentMcpOptions.ResponseFormat"/> is empty, which is compact for the
    /// Copilot and Edit profiles, whose callers are models only, and standard for the full profile.
    /// </summary>
    internal static bool CompactResponsesOn(OfficeAgentMcpOptions options)
    {
        var value = options.ResponseFormat;
        if (string.IsNullOrWhiteSpace(value))
            return ParseToolProfile(options.ToolProfile) != OfficeAgentToolProfile.Full;
        return value.Trim().ToLowerInvariant() switch
        {
            "compact" => true,
            "standard" => false,
            _ => throw new InvalidOperationException($"OfficeAgent:ResponseFormat is '{value}'. Expected Standard or Compact.")
        };
    }

    /// <summary>
    /// Links the tools whose result the review view shows: <c>preview_plan</c> in the full
    /// profile when the view is on, and the Copilot profile's <c>revise_document</c> and
    /// <c>update_workbook</c> under <see cref="OfficeAgentMcpOptions.ReviewBeforeSave"/>. Those
    /// two then save nothing themselves, so they are published as non-destructive writes: they
    /// still register the document they preview.
    /// </summary>
    private static McpServerToolCreateOptions WithReviewLink(string name, McpServerToolCreateOptions created, OfficeAgentMcpOptions options)
    {
        if (!ReviewLinked(name, options)) return created;
        created.Meta = ReviewApp.PreviewMeta();
        if (name != ReviewApp.PreviewTool)
        {
            created.Destructive = false;
            created.Idempotent = false;
        }
        return created;
    }

    /// <summary>The Copilot-profile tools that preview for the review view under <see cref="OfficeAgentMcpOptions.ReviewBeforeSave"/>.</summary>
    internal static readonly IReadOnlyList<string> ReviewedCopilotTools = new[] { "revise_document", "update_workbook" };

    private static bool ReviewsBeforeSave(OfficeAgentMcpOptions options) =>
        options.ReviewBeforeSave && options.ReviewApp &&
        ParseToolProfile(options.ToolProfile) == OfficeAgentToolProfile.Copilot;

    private static bool ReviewLinked(string name, OfficeAgentMcpOptions options) =>
        ParseToolProfile(options.ToolProfile) != OfficeAgentToolProfile.Copilot
            ? options.ReviewApp && name == ReviewApp.PreviewTool
            : ReviewsBeforeSave(options) && ReviewedCopilotTools.Contains(name);

    /// <summary>
    /// The resources the server publishes: the review view, when it is on and a tool that
    /// previews for it is published (<c>preview_plan</c>, or the Copilot profile's
    /// <c>revise_document</c> and <c>update_workbook</c> under
    /// <see cref="OfficeAgentMcpOptions.ReviewBeforeSave"/>).
    /// </summary>
    public static IList<McpServerResource> CreateResources(OfficeAgentMcpOptions options)
    {
        if (options is null) throw new ArgumentNullException(nameof(options));
        var previews = HasConnections(options) &&
            (ParseToolProfile(options.ToolProfile) != OfficeAgentToolProfile.Copilot
                ? options.ReviewApp
                : ReviewsBeforeSave(options) && RegistrationEnabled(options));
        var resources = previews ? new List<McpServerResource> { ReviewApp.Resource() } : new List<McpServerResource>();
        if (ParseToolProfile(options.ToolProfile) == OfficeAgentToolProfile.Edit ||
            (ParseToolProfile(options.ToolProfile) == OfficeAgentToolProfile.Full &&
             ParseGuidance(options.Guidance) == OfficeAgentGuidance.OnDemand))
            resources.AddRange(GuideResources.All());
        return resources;
    }

    /// <summary>
    /// Whether any connection exists for a document tool to name - a session connection
    /// counts, because an agent addresses documents in it exactly as it would in storage.
    /// </summary>
    private static bool HasConnections(OfficeAgentMcpOptions options) =>
        HasStorage(options) || HasEphemeral(options);

    /// <summary>Whether any connection other than the session one is configured.</summary>
    private static bool HasStorage(OfficeAgentMcpOptions options) =>
        StorageConnections.Describe(options).Count > 0;

    /// <summary>The session connection minted when the server is started with no configuration.</summary>
    public const string DefaultSessionConnectionId = "session";

    /// <summary>
    /// Whether the host configured nothing at all - no storage, no session connection, no
    /// inline content.
    /// </summary>
    private static bool IsZeroConfigured(OfficeAgentMcpOptions options) =>
        !HasStorage(options) &&
        !options.AllowInlineContent &&
        string.IsNullOrWhiteSpace(options.EphemeralConnectionId);

    /// <summary>
    /// The session connection the server will actually run with: the configured one, or the
    /// implied one when nothing was configured.
    /// </summary>
    /// <remarks>
    /// A server with no configuration used to refuse to start. Failing loudly was right
    /// while there was nothing it could usefully do, but a session connection needs no
    /// storage, no credentials and no filesystem reach - so there is now something, and
    /// exiting instead is a worse answer than starting. The fallback is exactly equivalent
    /// to setting <c>EphemeralConnectionId=session</c> and <c>AllowCreation=true</c>, and
    /// <see cref="StartupNotice"/> says so on stderr, because a server that quietly does
    /// something other than what the operator believes they configured is the failure this
    /// has to avoid.
    /// </remarks>
    private static string EphemeralId(OfficeAgentMcpOptions options) =>
        IsZeroConfigured(options)
            ? DefaultSessionConnectionId
            : options.EphemeralConnectionId?.Trim() ?? string.Empty;

    /// <summary>
    /// Whether the registration and source-addressed tools are worth offering.
    /// </summary>
    /// <remarks>
    /// They take a source - a path under a root, a SharePoint URL, a file id or link - so
    /// they need a connection that has one. A session connection does not: its documents arrive through
    /// import_document_content, and there is no external item for register_document to name.
    /// Offering them on a session-only server would hand the agent three tools that can only
    /// fail, which costs it a turn to discover.
    /// </remarks>
    private static bool RegistrationEnabled(OfficeAgentMcpOptions options) =>
        options.AllowRegistration && HasStorage(options);

    private static string SessionPartitionName(string sessionId) => "session:" + sessionId;

    /// <summary>
    /// The session connection's partition for the current call: the MCP session id over HTTP,
    /// or <see langword="null"/> (one shared partition) on a host with no HTTP request, such as
    /// stdio. An HTTP request without a session id gets a partition of its own, so it can never
    /// reach another caller's documents.
    /// </summary>
    internal static string? SessionPartition(HttpContext? context)
    {
        if (context is null) return null;
        var session = context.Request.Headers["Mcp-Session-Id"].ToString();
        return string.IsNullOrWhiteSpace(session) ? "request:" + context.TraceIdentifier : SessionPartitionName(session);
    }

    /// <summary>
    /// Frees a session's documents when its MCP session ends, whether the client deletes the
    /// session or the transport expires it after its idle timeout. Uses the transport's
    /// <c>RunSessionHandler</c>, which runs the session and returns once it is over. Stateless
    /// mode has no session id and calls the handler on every request, so it is left alone.
    /// </summary>
    /// <param name="transport">The HTTP transport options being configured.</param>
    /// <param name="sessionStore">The session connection from <see cref="BuildToolsetWithSessionStore"/>, or <see langword="null"/> when there is none.</param>
    internal static void FreeDocumentsWhenSessionEnds(HttpServerTransportOptions transport, MemoryDocumentProvider? sessionStore)
    {
        if (sessionStore is null) return;
#pragma warning disable MCPEXP002 // RunSessionHandler is the SDK's only hook for the end of a session.
        transport.RunSessionHandler = async (context, server, cancellationToken) =>
        {
            var sessionId = server.SessionId;
            try
            {
                await server.RunAsync(cancellationToken).ConfigureAwait(false);
            }
            finally
            {
                if (!string.IsNullOrWhiteSpace(sessionId) && !transport.Stateless)
                    sessionStore.RemovePartition(SessionPartitionName(sessionId));
            }
        };
#pragma warning restore MCPEXP002
    }

    private static bool HasEphemeral(OfficeAgentMcpOptions options) =>
        !string.IsNullOrWhiteSpace(EphemeralId(options));

    /// <summary>
    /// A line for the operator when the server's effective configuration is not the one they
    /// wrote, or <see langword="null"/> when it is. Logged to stderr at startup.
    /// </summary>
    public static string? StartupNotice(OfficeAgentMcpOptions options) =>
        IsZeroConfigured(options)
            ? "No storage is configured, so OfficeAgent started with an in-memory session " +
              $"connection called '{DefaultSessionConnectionId}' and document creation enabled. " +
              "Documents created there last only while this server runs and are written nowhere. " +
              "To edit documents on disk instead, set OfficeAgent__FileSystemConnections__0__ConnectionId " +
              "and OfficeAgent__FileSystemConnections__0__RootPath - see " +
              "https://github.com/ilia-sokolov/OfficeAgent.NET/blob/main/docs/mcp-server.md"
            : null;

    /// <summary>
    /// Builds the <c>list_connections</c> tool from the configured connections, so an
    /// agent can enumerate the connectionIds it may address documents under.
    /// </summary>
    private static McpServerTool ConnectionsTool(
        OfficeAgentTools tools,
        OfficeAgentMcpOptions options,
        bool creationEnabled)
    {
        var addressedTools = options.AllowRegistration && creationEnabled
            ? "register_document, the document tools, and create_document (connections where canCreateDocuments is true)"
            : creationEnabled
                ? "the document tools and create_document (connections where canCreateDocuments is true)"
                : "register_document and the document tools";

        var function = AIFunctionFactory.Create(
            (CancellationToken cancellationToken) =>
                ConnectionsPayloadAsync(tools, options, cancellationToken),
            new AIFunctionFactoryOptions
            {
                Name = "list_connections",
                Description =
                    "List the connections you can address documents under. Returns [{connectionId, provider, canCreateDocuments, " +
                    "allowedExtensions, defaultChangeMode, defaultChangeGranularity, calculatesFormulas, listable, templatesFolder, " +
                    "templateLocation, readOnly}] where provider names the storage, such as \"filesystem\" or \"sharepoint\"; " +
                    "listable says list_documents works on it, templateLocation (organization, workgroup, personal, connection, or null) " +
                    "says it holds templates, and readOnly true means it is never written to. Use a connectionId as the connectionId " +
                    $"for {addressedTools}; never ask the user for it."
            });

        return McpServerTool.Create(function, ToolAnnotations.For(function.Name));
    }

    /// <summary>
    /// One <c>list_connections</c> entry before access is checked. Built from configuration
    /// alone, so it carries ids and capabilities but never a credential, URL, container,
    /// bucket or prefix.
    /// </summary>
    private sealed record ConnectionEntry(
        string ConnectionId,
        string Provider,
        bool Creatable,
        IReadOnlyList<string> AllowedExtensions,
        string DefaultChangeMode,
        string DefaultChangeGranularity,
        bool CalculatesFormulas)
    {
        /// <summary>Whether list_documents works on the connection.</summary>
        public bool Listable { get; init; }

        public string? TemplatesFolder { get; init; }

        public TemplateLocationKind TemplateLocation { get; init; }

        /// <summary>Whether the connection refuses every write, where configuration says; otherwise null.</summary>
        public bool? ReadOnly { get; init; }
    }

    private static List<ConnectionEntry> ConnectionEntries(OfficeAgentMcpOptions options)
    {
        var creationEnabled = CreationEnabled(options);
        var entries = new List<ConnectionEntry>();
        if (HasEphemeral(options))
            entries.Add(new ConnectionEntry(
                EphemeralId(options), "session", creationEnabled, CreatableExtensions.Value,
                nameof(ChangeMode.Tracked), nameof(ChangeGranularity.Span), options.EphemeralCalculateFormulas)
            {
                Listable = true,
                ReadOnly = false
            });

        entries.AddRange(StorageConnections.Describe(options).Select(c =>
        {
            var location = ParseTemplateLocation(c.TemplateLocation ?? string.Empty, c.ConnectionId);
            return new ConnectionEntry(
                c.ConnectionId,
                c.Kind.Provider,
                creationEnabled && c.HasCreationTarget && AllowsCreatableExtension(c.AllowedExtensions),
                c.AllowedExtensions
                    .Where(extension => !string.IsNullOrWhiteSpace(extension))
                    .Select(extension => NormalizeExtension(extension))
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList(),
                ParseChangeMode(c.DefaultChangeMode, c.ConnectionId).ToString(),
                ParseChangeGranularity(c.DefaultChangeGranularity, c.ConnectionId).ToString(),
                c.CalculatesFormulas)
            {
                // Every storage kind this server configures can list; the tool itself asks the
                // live providers, which is what a custom provider is judged by.
                Listable = true,
                TemplatesFolder = c.TemplatesFolder,
                TemplateLocation = location == TemplateLocationKind.None && c.TemplatesFolder is not null
                    ? TemplateLocationKind.Connection
                    : location,
                ReadOnly = c.ReadOnly
            };
        }));
        return entries;
    }

    /// <summary>
    /// Replaces what configuration says about listing and templates with what the connection's
    /// provider reports, which also covers providers this server cannot judge from configuration.
    /// </summary>
    private static ConnectionEntry WithListing(ConnectionEntry entry, IReadOnlyList<ConnectionListing> listings)
    {
        var listing = listings.FirstOrDefault(l => string.Equals(l.ConnectionId, entry.ConnectionId, StringComparison.Ordinal));
        return listing is null
            ? entry
            : entry with
            {
                Listable = listing.Listable,
                TemplatesFolder = listing.TemplatesFolder,
                TemplateLocation = listing.TemplateLocation
            };
    }

    private static string NormalizeExtension(string extension)
    {
        var trimmed = extension.Trim().ToLowerInvariant();
        return trimmed.StartsWith(".", StringComparison.Ordinal) ? trimmed : "." + trimmed;
    }

    private static object Payload(ConnectionEntry entry, bool canCreate) => new
    {
        connectionId = entry.ConnectionId,
        provider = entry.Provider,
        canCreateDocuments = canCreate,
        allowedExtensions = entry.AllowedExtensions,
        defaultChangeMode = entry.DefaultChangeMode,
        defaultChangeGranularity = entry.DefaultChangeGranularity,
        calculatesFormulas = entry.CalculatesFormulas,
        listable = entry.Listable,
        templatesFolder = entry.TemplatesFolder,
        templateLocation = entry.TemplateLocation == TemplateLocationKind.None
            ? null
            : entry.TemplateLocation.ToString().ToLowerInvariant(),
        readOnly = entry.ReadOnly
    };

    internal static async Task<string> ConnectionsPayloadAsync(
        OfficeAgentTools tools,
        OfficeAgentMcpOptions options,
        CancellationToken cancellationToken = default)
    {
        var visible = new List<object>();
        var listings = tools.DescribeListings();
        foreach (var configured in ConnectionEntries(options))
        {
            var entry = WithListing(configured, listings);
            var read = await tools.CanAccessConnectionAsync(
                entry.ConnectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            var register = await tools.CanAccessConnectionAsync(
                entry.ConnectionId, ConnectionCapability.Register, cancellationToken).ConfigureAwait(false);
            var create = entry.Creatable && await tools.CanAccessConnectionAsync(
                entry.ConnectionId, ConnectionCapability.Create, cancellationToken).ConfigureAwait(false);
            var edit = await tools.CanAccessConnectionAsync(
                entry.ConnectionId, ConnectionCapability.Edit, cancellationToken).ConfigureAwait(false);
            var delete = await tools.CanAccessConnectionAsync(
                entry.ConnectionId, ConnectionCapability.Delete, cancellationToken).ConfigureAwait(false);
            if (!read && !register && !create && !edit && !delete) continue;

            visible.Add(Payload(entry, create));
        }

        return JsonSerializer.Serialize(visible);
    }

    internal static string ConnectionsPayload(OfficeAgentMcpOptions options) =>
        JsonSerializer.Serialize(ConnectionEntries(options).Select(entry => Payload(entry, entry.Creatable)).ToArray());

    /// <remarks>
    /// <see cref="OfficeAgentMcpOptions.AllowCreation"/> guards authoring agent-named files
    /// under a host's storage root, which is a decision the host should make. A
    /// zero-configuration server has no root: its session connection starts empty and holds
    /// nothing that outlives the process, so withholding creation there would leave an
    /// agent with a connection it can do nothing with until a document is handed to it.
    /// That is why the implied session comes with creation, and a session the host
    /// configured deliberately still respects the flag.
    /// </remarks>
    private static bool CreationEnabled(OfficeAgentMcpOptions options) =>
        IsZeroConfigured(options) ||
        (options.AllowCreation &&
         (HasEphemeral(options) ||
          StorageConnections.Describe(options).Any(c =>
              c.HasCreationTarget && AllowsCreatableExtension(c.AllowedExtensions))));

    /// <summary>
    /// The format modules this server speaks. The single place they are named, so the
    /// toolset, the connection inventory, and the server instructions cannot drift apart.
    /// </summary>
    private static void AddFormats(IServiceCollection services)
    {
        services.AddWordFormat();
        services.AddPowerPointFormat();
        services.AddExcelFormat();
        // Registered unconditionally: it runs only for a connection that sets CalculateFormulas.
        services.AddExcelFormulaCalculation();
    }

    /// <summary>
    /// The extensions this server can mint a blank document for, derived from the very
    /// modules <see cref="AddFormats"/> registers rather than a hard-coded list - adding
    /// a format module must not silently leave capability reporting behind.
    /// </summary>
    private static readonly Lazy<string[]> CreatableExtensions = new(() =>
    {
        var services = new ServiceCollection();
        AddFormats(services);
        using var provider = services.BuildServiceProvider();
        return provider.GetServices<IFormatModule>()
            .OfType<IBlankDocumentFactory>()
            .Select(factory => factory.Extension)
            .Where(extension => !string.IsNullOrWhiteSpace(extension))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
    });

    /// <summary>
    /// Whether a connection accepts at least one extension the engine can actually mint.
    /// A connection limited to formats no registered module creates cannot create
    /// anything, and advertising it would send the agent into a call that can only fail.
    /// </summary>
    private static bool AllowsCreatableExtension(IEnumerable<string> extensions) =>
        extensions.Any(extension => CreatableExtensions.Value.Contains(
            extension.StartsWith(".", StringComparison.Ordinal) ? extension : "." + extension,
            StringComparer.OrdinalIgnoreCase));

    /// <summary>
    /// Builds the full toolset from configuration alone: composes the engine and
    /// providers in a dedicated container (kept alive for the process lifetime,
    /// since the tools close over it) and projects them as MCP tools.
    /// </summary>
    public static IList<McpServerTool> BuildToolset(
        OfficeAgentMcpOptions options,
        IConnectionAccessPolicy? connectionAccess = null,
        ITrustedPrincipalAccessor? principalAccessor = null,
        IAuditActorProvider? auditActorProvider = null) =>
        BuildToolsetWithSessionStore(options, connectionAccess, principalAccessor, auditActorProvider).Tools;

    /// <summary>
    /// <see cref="BuildToolset"/>, also returning the in-memory session connection the tools
    /// use (or <see langword="null"/> when none is configured), so an HTTP host can free a
    /// session's documents when the session ends.
    /// </summary>
    internal static (IList<McpServerTool> Tools, MemoryDocumentProvider? SessionStore) BuildToolsetWithSessionStore(
        OfficeAgentMcpOptions options,
        IConnectionAccessPolicy? connectionAccess = null,
        ITrustedPrincipalAccessor? principalAccessor = null,
        IAuditActorProvider? auditActorProvider = null)
    {
        var services = new ServiceCollection();
        services.AddSingleton(new HttpClient());
        if (connectionAccess is not null) services.AddSingleton(connectionAccess);
        if (principalAccessor is not null) services.AddSingleton(principalAccessor);
        if (auditActorProvider is not null) services.AddSingleton(auditActorProvider);
        services.AddOfficeAgentMcp(options);
        var provider = services.BuildServiceProvider();
        var sessionStore = HasEphemeral(options)
            ? provider.GetServices<MemoryDocumentProvider>()
                .FirstOrDefault(p => string.Equals(p.ConnectionId, EphemeralId(options), StringComparison.Ordinal))
            : null;
        return (CreateTools(provider.GetRequiredService<OfficeAgentTools>(), options), sessionStore);
    }

    private static SharePointDocumentProvider CreateSharePointProvider(
        IServiceProvider services, SharePointConnectionOptions connection)
    {
        var http = services.GetRequiredService<HttpClient>();
        var tokens = CreateTokenProvider(connection, http);

        var store = CreateRegistrationStore(connection);

        return new SharePointDocumentProvider(new SharePointDocumentProviderOptions
        {
            ConnectionId = connection.ConnectionId,
            GraphBaseUrl = connection.GraphBaseUrl,
            MaximumBytes = connection.MaximumBytes,
            AllowedExtensions = connection.AllowedExtensions.ToArray(),
            CreationDriveId = connection.CreationDriveId,
            CreationFolderItemId = connection.CreationFolderItemId,
            DefaultChangeMode = ParseChangeMode(connection.DefaultChangeMode, connection.ConnectionId),
            DefaultChangeGranularity = ParseChangeGranularity(connection.DefaultChangeGranularity, connection.ConnectionId),
            CalculateFormulas = connection.CalculateFormulas,
            RejectFormulaErrors = connection.RejectFormulaErrors,
            TemplatesFolder = string.IsNullOrWhiteSpace(connection.TemplatesFolder) ? null : connection.TemplatesFolder.Trim(),
            TemplateLocation = ParseTemplateLocation(connection.TemplateLocation, connection.ConnectionId),
            OutputFolder = string.IsNullOrWhiteSpace(connection.OutputFolder) ? null : connection.OutputFolder.Trim(),
            ReadOnly = connection.ReadOnly
        }, http, tokens, store);
    }

    /// <summary>
    /// The renderer <c>OfficeAgent:Rendering:Backend</c> names, or <see langword="null"/> for
    /// <c>None</c>. A backend missing what it needs stops the server at startup.
    /// </summary>
    internal static IDocumentRenderer? RendererFor(OfficeAgentRenderingOptions rendering)
    {
        var backend = (rendering.Backend ?? string.Empty).Trim();
        if (backend.Length == 0 || backend.Equals("none", StringComparison.OrdinalIgnoreCase)) return null;
        if (backend.Equals("local", StringComparison.OrdinalIgnoreCase))
        {
            PdfiumLibrary.Use(rendering.PdfiumPath);
            return new LocalDocumentRenderer(new LibreOfficeDocumentRenderer(new LibreOfficeRendererOptions
            {
                LibreOfficeExecutable = string.IsNullOrWhiteSpace(rendering.LibreOfficePath) ? DefaultLibreOffice() : rendering.LibreOfficePath,
                Rasterizer = PdfRasterizer.Pdfium
            }));
        }
        if (backend.Equals("sandbox", StringComparison.OrdinalIgnoreCase))
            return new SandboxedDocumentRenderer(new SandboxLimits
            {
                DockerExecutable = string.IsNullOrWhiteSpace(rendering.ContainerEngine) ? "docker" : rendering.ContainerEngine,
                Image = string.IsNullOrWhiteSpace(rendering.Image) ? RendererImage.Default : rendering.Image
            });
        if (backend.Equals("remote", StringComparison.OrdinalIgnoreCase))
        {
            if (!Uri.TryCreate(rendering.Endpoint, UriKind.Absolute, out var endpoint))
                throw new InvalidOperationException("OfficeAgent:Rendering:Backend is Remote, so OfficeAgent:Rendering:Endpoint must be the renderer service's https address.");
            if (string.IsNullOrWhiteSpace(rendering.ApiKey))
                throw new InvalidOperationException("OfficeAgent:Rendering:Backend is Remote, so OfficeAgent:Rendering:ApiKey must be the renderer service's key.");
            try
            {
                return new RemoteDocumentRenderer(new RemoteRendererOptions { Endpoint = endpoint, ApiKey = rendering.ApiKey });
            }
            catch (ArgumentException error)
            {
                throw new InvalidOperationException("OfficeAgent:Rendering: " + error.Message, error);
            }
        }
        throw new InvalidOperationException($"OfficeAgent:Rendering:Backend is '{rendering.Backend}'. Expected None, Local, Sandbox or Remote.");
    }

    private static string DefaultLibreOffice()
    {
        var candidates = OperatingSystem.IsWindows()
            ? new[]
            {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "LibreOffice", "program", "soffice.exe"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "LibreOffice", "program", "soffice.exe")
            }
            : OperatingSystem.IsMacOS()
                ? new[] { "/Applications/LibreOffice.app/Contents/MacOS/soffice" }
                : Array.Empty<string>();
        return candidates.FirstOrDefault(File.Exists) ?? "soffice";
    }

    /// <summary>Reads <c>Guidance</c>: <c>OnDemand</c> (or empty) or <c>Full</c>, ignoring case.</summary>
    internal static OfficeAgentGuidance ParseGuidance(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return OfficeAgentGuidance.OnDemand;
        var trimmed = value!.Trim();
        if (!char.IsDigit(trimmed[0]) && trimmed[0] != '-' &&
            Enum.TryParse<OfficeAgentGuidance>(trimmed, ignoreCase: true, out var guidance) &&
            Enum.IsDefined(typeof(OfficeAgentGuidance), guidance))
            return guidance;
        throw new InvalidOperationException($"OfficeAgent:Guidance is '{value}'. Expected OnDemand or Full.");
    }

    /// <summary>Reads <c>ToolProfile</c>: <c>Full</c> (or empty), <c>Copilot</c> or <c>Edit</c>, ignoring case.</summary>
    internal static OfficeAgentToolProfile ParseToolProfile(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return OfficeAgentToolProfile.Full;
        var trimmed = value!.Trim();
        if (!char.IsDigit(trimmed[0]) && trimmed[0] != '-' &&
            Enum.TryParse<OfficeAgentToolProfile>(trimmed, ignoreCase: true, out var profile) &&
            Enum.IsDefined(typeof(OfficeAgentToolProfile), profile))
            return profile;
        throw new InvalidOperationException($"OfficeAgent:ToolProfile is '{value}'. Expected Full, Copilot or Edit.");
    }

    /// <summary>
    /// Reads a connection's <c>TemplateLocation</c>, bound as a string for the same reason as
    /// <see cref="ParseChangeMode"/>. Empty means none, or <c>Connection</c> once a templates
    /// folder is set.
    /// </summary>
    internal static TemplateLocationKind ParseTemplateLocation(string value, string connectionId)
    {
        if (string.IsNullOrWhiteSpace(value)) return TemplateLocationKind.None;
        var trimmed = value.Trim();
        if (!char.IsDigit(trimmed[0]) && trimmed[0] != '-' &&
            Enum.TryParse<TemplateLocationKind>(trimmed, ignoreCase: true, out var location) &&
            Enum.IsDefined(typeof(TemplateLocationKind), location))
            return location;

        throw new InvalidOperationException(
            $"Connection '{connectionId}' has TemplateLocation '{value}'. Expected Connection, Personal, Workgroup or Organization.");
    }

    /// <summary>
    /// A filesystem templates folder is a folder below the root. Checked here so the mistake
    /// names the connection and its setting rather than surfacing as the provider's own refusal.
    /// </summary>
    private static void ValidateFileSystemTemplatesFolder(FileSystemConnectionOptions connection, int index)
    {
        if (string.IsNullOrWhiteSpace(connection.TemplatesFolder)) return;
        var folder = connection.TemplatesFolder.Trim();
        var segments = folder.Split(new[] { '/', '\\' }, StringSplitOptions.RemoveEmptyEntries);
        if (Path.IsPathRooted(folder) || segments.Length == 0 || segments.Any(s => s.Trim() is "." or ".."))
            throw new InvalidOperationException(
                $"Connection '{connection.ConnectionId}' has a TemplatesFolder that is not a folder below its root. " +
                $"Set OfficeAgent__FileSystemConnections__{index}__TemplatesFolder to a relative folder such as Templates.");
    }

    /// <summary>A SharePoint templates or output folder is named the way a folder is registered: by URL or by id pair.</summary>
    private static void ValidateSharePointFolder(SharePointConnectionOptions connection, string value, string setting, int index)
    {
        if (string.IsNullOrWhiteSpace(value)) return;
        var folder = value.Trim();
        var isUrl = Uri.TryCreate(folder, UriKind.Absolute, out var uri) &&
                    (uri.Scheme == Uri.UriSchemeHttps || uri.Scheme == Uri.UriSchemeHttp);
        var trimmed = folder.Trim('/');
        var slash = trimmed.IndexOf('/');
        var isPair = (trimmed.StartsWith("drives/", StringComparison.OrdinalIgnoreCase) &&
                      trimmed.IndexOf("/items/", StringComparison.OrdinalIgnoreCase) > 0) ||
                     (slash > 0 && slash == trimmed.LastIndexOf('/') && slash < trimmed.Length - 1);
        if (!isUrl && !isPair)
            throw new InvalidOperationException(
                $"SharePoint connection '{connection.ConnectionId}' has a {setting} that is neither a folder URL nor a " +
                $"'driveId/itemId' pair. Set OfficeAgent__SharePointConnections__{index}__{setting} to one of them.");
    }

    /// <summary>
    /// Reads a connection's <c>DefaultChangeMode</c>. It is bound as a string rather than
    /// as the enum on purpose: the configuration binder silently skips a collection element
    /// it cannot bind, so a typo in this one optional field would drop the whole connection
    /// and surface as "no connections configured" - a diagnostic pointing nowhere near the
    /// mistake. Parsing it here names the connection and the accepted values instead.
    /// </summary>
    internal static ChangeMode ParseChangeMode(string value, string connectionId)
    {
        if (string.IsNullOrWhiteSpace(value)) return ChangeMode.Tracked;
        if (Enum.TryParse<ChangeMode>(value.Trim(), ignoreCase: true, out var mode)) return mode;

        throw new InvalidOperationException(
            $"Connection '{connectionId}' has DefaultChangeMode '{value}'. Expected Tracked or Direct.");
    }

    /// <summary>
    /// Reads a connection's <c>DefaultChangeGranularity</c>, bound as a string for the same
    /// reason as <see cref="ParseChangeMode"/>. Empty means <c>Span</c>, the 1.x default.
    /// </summary>
    internal static ChangeGranularity ParseChangeGranularity(string value, string connectionId)
    {
        if (string.IsNullOrWhiteSpace(value)) return ChangeGranularity.Span;
        var trimmed = value.Trim();
        // Names only: Enum.TryParse also accepts "0" and "1", which would read as a typo fixed.
        if (!char.IsDigit(trimmed[0]) && trimmed[0] != '-' &&
            Enum.TryParse<ChangeGranularity>(trimmed, ignoreCase: true, out var granularity) &&
            Enum.IsDefined(typeof(ChangeGranularity), granularity))
            return granularity;

        throw new InvalidOperationException(
            $"Connection '{connectionId}' has DefaultChangeGranularity '{value}'. Expected Span or Minimal.");
    }

    private static ISharePointRegistrationStore CreateRegistrationStore(SharePointConnectionOptions connection)
    {
        var file = connection.RegistrationIndexPath?.Trim();
        var container = connection.RegistrationStoreUri?.Trim();
        if (!string.IsNullOrEmpty(file) && !string.IsNullOrEmpty(container))
            throw new InvalidOperationException(
                $"SharePoint connection '{connection.ConnectionId}' sets both RegistrationIndexPath and RegistrationStoreUri. Set one.");
        if (!string.IsNullOrEmpty(container))
        {
            if (!Uri.TryCreate(container, UriKind.Absolute, out var uri) || uri.Scheme != Uri.UriSchemeHttps)
                throw new InvalidOperationException(
                    $"SharePoint connection '{connection.ConnectionId}' has RegistrationStoreUri '{container}'. " +
                    "Expected an https:// Azure Blob Storage container URL.");
            return new BlobRegistrationStore(
                new Azure.Storage.Blobs.BlobContainerClient(uri, AzureCredentialFor(connection.ManagedIdentityClientId)),
                connection.ConnectionId);
        }
        return string.IsNullOrEmpty(file) ? new InMemoryRegistrationStore() : new JsonFileRegistrationStore(file);
    }

    /// <summary>
    /// The credential for Azure Storage: the named user-assigned managed identity, the
    /// system-assigned one for <c>system</c>, or <c>DefaultAzureCredential</c> when empty.
    /// </summary>
    private static Azure.Core.TokenCredential AzureCredentialFor(string? managedIdentityClientId)
    {
        var identity = managedIdentityClientId?.Trim();
        return string.IsNullOrEmpty(identity)
            ? new Azure.Identity.DefaultAzureCredential()
            : string.Equals(identity, "system", StringComparison.OrdinalIgnoreCase)
                ? new Azure.Identity.ManagedIdentityCredential(Azure.Identity.ManagedIdentityId.SystemAssigned)
                : new Azure.Identity.ManagedIdentityCredential(Azure.Identity.ManagedIdentityId.FromUserAssignedClientId(identity));
    }

    /// <summary>The shared recent-save store the options name, or <see langword="null"/> for the in-process one.</summary>
    internal static IRecentSaveStore? CreateRecentSaveStore(OfficeAgentMcpOptions options)
    {
        var store = options.RecentSaves?.StoreUri?.Trim();
        if (string.IsNullOrEmpty(store)) return null;
        return new BlobRecentSaveStore(new Azure.Storage.Blobs.BlobContainerClient(
            new Uri(store), AzureCredentialFor(options.RecentSaves!.ManagedIdentityClientId)));
    }

    /// <summary>The receipt store the options name, or <see langword="null"/> when none is set.</summary>
    internal static ReceiptSink? CreateReceiptSink(OfficeAgentMcpOptions options, Microsoft.Extensions.Logging.ILogger? logger = null)
    {
        var store = options.Receipts?.StoreUri?.Trim();
        if (string.IsNullOrEmpty(store)) return null;
        return new ReceiptSink(
            new Azure.Storage.Blobs.BlobContainerClient(new Uri(store), AzureCredentialFor(options.Receipts!.ManagedIdentityClientId)),
            logger);
    }

    /// <summary>
    /// The access policy and the caller it checks, from <c>AccessRules</c>; both
    /// <see langword="null"/> when no rule is set, which keeps every connection open.
    /// </summary>
    internal static (IConnectionAccessPolicy? Policy, ITrustedPrincipalAccessor? Principal) AccessFor(OfficeAgentMcpOptions options) =>
        options.AccessRules is { Count: > 0 } rules
            ? (new GroupAccessPolicy(rules), new EasyAuthPrincipalAccessor(new HttpContextAccessor()))
            : (null, null);

    private static IAccessTokenProvider CreateTokenProvider(SharePointConnectionOptions connection, HttpClient http)
    {
        var authMode = connection.AuthMode?.Trim().ToLowerInvariant();
        var assertion = ManagedIdentityAssertion.For(connection);
        return authMode switch
        {
            "onbehalfof" or "on-behalf-of" or "obo" => new OnBehalfOfAccessTokenProvider(new OnBehalfOfOptions
            {
                TenantId = connection.TenantId,
                ClientId = connection.ClientId,
                ClientSecret = connection.ClientSecret,
                ClientAssertionProvider = assertion,
                Scope = connection.OnBehalfOfScope,
                Authority = connection.LoginAuthority
            }, http),
            "apponly" or "app-only" or "application" => new AppOnlyAccessTokenProvider(new AppOnlyOptions
            {
                TenantId = connection.TenantId,
                ClientId = connection.ClientId,
                ClientSecret = connection.ClientSecret,
                ClientAssertionProvider = assertion,
                Scope = connection.AppOnlyScope,
                Authority = connection.LoginAuthority
            }, http),
            _ => throw new InvalidOperationException(
                $"SharePoint connection '{connection.ConnectionId}' has AuthMode '{connection.AuthMode}'. " +
                "Expected appOnly or onBehalfOf.")
        };
    }
}
