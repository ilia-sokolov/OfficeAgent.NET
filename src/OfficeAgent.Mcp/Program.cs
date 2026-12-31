// OfficeAgent MCP server. One binary, two MCP transports and the library bridge:
//
//   officeagent-mcp --stdio       local hosting as a child process of an MCP
//                                 client (Claude Desktop, VS Code, an agent SDK)
//   officeagent-mcp               streamable HTTP on ASP.NET Core for cloud or
//                                 shared hosting; MCP endpoint at /, health at /healthz
//   officeagent-mcp --bridge      the library protocol the officeagent Python package
//                                 speaks; not MCP (docs/library-bridge.md)
//   officeagent-mcp cli ...       the officeagent command line on local files; the
//                                 officeagent Python package installs it as `officeagent`
//   officeagent-mcp --install-pdfium
//                                 downloads the PDFium the Local rendering backend needs,
//                                 checks it and exits (docs/rendering.md)
//
// Configuration comes from appsettings.json, an optional JSON file named by --config or
// OFFICEAGENT_CONFIG, environment variables prefixed OfficeAgent__, and the command line,
// in that order of increasing precedence. See docs/mcp-server.md.

using System.Reflection;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.Configuration;
using Microsoft.Extensions.DependencyInjection;
using Azure.Monitor.OpenTelemetry.AspNetCore;
using OpenTelemetry.Trace;
using Microsoft.Extensions.Hosting;
using Microsoft.Extensions.Logging;
using OfficeAgent.Mcp;
using OfficeAgent.SharePoint;

// The library protocol for the Python package: not MCP, and no configuration, connections or
// host. Checked first so nothing else writes to stdout. See docs/library-bridge.md.
if (args.Contains("--bridge", StringComparer.OrdinalIgnoreCase))
{
    Environment.ExitCode = await OfficeAgent.Bridge.BridgeHost.RunAsync(
        Console.OpenStandardInput(), Console.OpenStandardOutput(),
        legacy: !args.Contains("--contract=0.2", StringComparer.Ordinal));
    return;
}

// The command line, checked as early: it prints to stdout itself and runs no host.
if (args.Length > 0 && string.Equals(args[0], "cli", StringComparison.OrdinalIgnoreCase))
{
    Environment.ExitCode = await OfficeAgent.Bridge.CliHost.RunAsync(args.Skip(1).ToArray(), Console.Out, Console.Error);
    return;
}

// Installs PDFium for the Local rendering backend and exits; no server and no configuration.
if (args.Contains(PdfiumLibrary.InstallOption, StringComparer.OrdinalIgnoreCase))
{
    Environment.ExitCode = await PdfiumLibrary.InstallAsync(Console.Out, Console.Error);
    return;
}

var serverAssembly = typeof(OfficeAgentMcpServer).Assembly;
var version = OfficeAgentMcpServer.ReportedVersion(
    serverAssembly.GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion,
    serverAssembly.GetName().Version);

if (args.Contains("--version", StringComparer.OrdinalIgnoreCase))
{
    Console.Out.WriteLine(version);
    return;
}

if (args.Contains("--help", StringComparer.OrdinalIgnoreCase))
{
    Console.Out.WriteLine(OfficeAgentMcpServer.CommandLineHelp(version));
    return;
}

var configurationPath = OfficeAgentConfiguration.ResolvePath(args);

if (UseStdio(args, configurationPath))
{
    var builder = Host.CreateApplicationBuilder(args);
    if (configurationPath is not null)
        OfficeAgentConfiguration.AddFile(builder.Configuration, configurationPath);
    var options = OfficeAgentConfiguration.Bind(builder.Configuration);

    // stdout carries JSON-RPC frames in stdio mode; logs must go to stderr.
    builder.Logging.AddConsole(o => o.LogToStandardErrorThreshold = LogLevel.Trace);

    // Said before the transport starts, so an operator who configured nothing sees why the
    // server is offering a session connection they did not ask for.
    if (OfficeAgentMcpServer.StartupNotice(options) is { } notice)
        Console.Error.WriteLine(notice);

    // Access rules check the signed-in user, and a stdio server has none.
    if (options.AccessRules.Count > 0)
        throw new InvalidOperationException(
            "OfficeAgent:AccessRules needs the HTTP transport behind Easy Auth; a stdio server has no signed-in user.");
    var receipts = OfficeAgentMcpServer.CreateReceiptSink(options, ReceiptLogger());

    builder.Services
        .AddMcpServer(o =>
        {
            o.ServerInfo = new() { Name = OfficeAgentMcpServer.ServerName, Version = version };
            o.ServerInstructions = OfficeAgentMcpServer.InstructionsFor(options);
        })
        .WithStdioServerTransport()
        .WithRequestFilters(filters =>
        {
            filters.AddCallToolFilter(ToolTelemetry.Filter);
            if (receipts is not null) filters.AddCallToolFilter(receipts.Filter);
        })
        .WithTools(OfficeAgentMcpServer.BuildToolset(options))
        .WithResources(OfficeAgentMcpServer.CreateResources(options));

    await builder.Build().RunAsync();
}
else
{
    var builder = WebApplication.CreateBuilder(args);
    if (configurationPath is not null)
        OfficeAgentConfiguration.AddFile(builder.Configuration, configurationPath);
    var options = OfficeAgentConfiguration.Bind(builder.Configuration);

    if (OfficeAgentMcpServer.StartupNotice(options) is { } notice)
        Console.Error.WriteLine(notice);

    // The session connection keeps each MCP session's documents apart, keyed by the session id
    // on the request, so the tools need the current request.
    builder.Services.AddHttpContextAccessor();
    var (policy, principal) = OfficeAgentMcpServer.AccessFor(options);
    var (tools, sessionStore) = OfficeAgentMcpServer.BuildToolsetWithSessionStore(options, policy, principal);
    var receipts = OfficeAgentMcpServer.CreateReceiptSink(options, ReceiptLogger());
    builder.Services
        .AddMcpServer(o =>
        {
            o.ServerInfo = new() { Name = OfficeAgentMcpServer.ServerName, Version = version };
            o.ServerInstructions = OfficeAgentMcpServer.InstructionsFor(options);
        })
        .WithHttpTransport(t =>
        {
            t.Stateless = options.StatelessHttp;
            OfficeAgentMcpServer.FreeDocumentsWhenSessionEnds(t, sessionStore);
        })
        .WithRequestFilters(filters =>
        {
            filters.AddCallToolFilter(ToolTelemetry.Filter);
            if (receipts is not null) filters.AddCallToolFilter(receipts.Filter);
        })
        .WithTools(tools)
        .WithResources(OfficeAgentMcpServer.CreateResources(options));

    // Traces go to Application Insights only when the host names one. Each tool call is one span
    // with no document content; see ToolTelemetry.
    if (!string.IsNullOrWhiteSpace(builder.Configuration["APPLICATIONINSIGHTS_CONNECTION_STRING"]))
    {
        builder.Services.AddOpenTelemetry()
            .UseAzureMonitor()
            .WithTracing(tracing => tracing.AddSource(ToolTelemetry.SourceName));
    }

    var app = builder.Build();

    // Capture the caller's inbound bearer token per request so SharePoint connections
    // configured for the On-Behalf-Of flow can exchange it for a user-scoped Graph
    // token. The token is held only for the duration of the request.
    if (UsesOnBehalfOf(options))
    {
        app.Use(async (context, next) =>
        {
            using (GraphUserContext.Push(BearerToken(context)))
                await next().ConfigureAwait(false);
        });
    }

    app.MapMcp();
    app.MapGet("/healthz", () => Results.Ok(new { status = "ok", server = OfficeAgentMcpServer.ServerName, version }));
    await app.RunAsync();
}

// Logs to stderr, which is safe in both transports: stdout carries JSON-RPC under stdio.
static ILogger ReceiptLogger() =>
    LoggerFactory.Create(b => b.AddConsole(o => o.LogToStandardErrorThreshold = LogLevel.Trace))
        .CreateLogger("OfficeAgent.Receipts");

static bool UsesOnBehalfOf(OfficeAgentMcpOptions options) =>
    options.SharePointConnections.Any(c =>
        c.AuthMode?.Trim().ToLowerInvariant() is "onbehalfof" or "on-behalf-of" or "obo");

static string? BearerToken(HttpContext context)
{
    var header = context.Request.Headers.Authorization.ToString();
    return header.StartsWith("Bearer ", StringComparison.OrdinalIgnoreCase)
        ? header.Substring("Bearer ".Length).Trim()
        : null;
}

static bool UseStdio(string[] args, string? configurationPath)
{
    if (args.Contains("--stdio", StringComparer.OrdinalIgnoreCase)) return true;

    var probe = new ConfigurationBuilder().AddJsonFile("appsettings.json", optional: true);
    if (configurationPath is not null)
        probe.AddJsonFile(configurationPath, optional: false);
    var configuration = probe.AddEnvironmentVariables().AddCommandLine(args).Build();

    return string.Equals(
        configuration[$"{OfficeAgentMcpOptions.SectionName}:Transport"], "stdio", StringComparison.OrdinalIgnoreCase);
}
