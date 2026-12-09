using System.Diagnostics;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeAgent.Abstractions;
using OfficeAgent.SharePoint;

namespace OfficeAgent.Mcp;

/// <summary>
/// One trace span per tool call: the tool, the connection, the outcome and its error code, and
/// the signed-in user's object id once Entra has accepted their token. Never arguments, document
/// names, text or content. Exported only when the host turns on an exporter (Azure Monitor).
/// </summary>
internal static class ToolTelemetry
{
    /// <summary>The activity source the spans come from.</summary>
    internal const string SourceName = "OfficeAgent.Mcp";

    private static readonly ActivitySource Source = new(SourceName);

    /// <summary>The call-tool filter that wraps every call in a span.</summary>
    internal static McpRequestHandler<CallToolRequestParams, CallToolResult> Filter(
        McpRequestHandler<CallToolRequestParams, CallToolResult> next) => async (context, cancellationToken) =>
    {
        using var activity = Source.StartActivity("tools/call " + context.Params?.Name, ActivityKind.Internal);
        if (activity is null) return await next(context, cancellationToken).ConfigureAwait(false);

        activity.SetTag("mcp.tool.name", context.Params?.Name);
        if (ConnectionOf(context.Params) is { } connection) activity.SetTag("officeagent.connection_id", connection);
        try
        {
            var result = await next(context, cancellationToken).ConfigureAwait(false);
            var (outcome, code) = Outcome(result);
            activity.SetTag("officeagent.outcome", outcome);
            if (code is not null) activity.SetTag("officeagent.error_code", code);
            if (outcome != "done") activity.SetStatus(ActivityStatusCode.Error, code ?? outcome);
            return result;
        }
        catch (Exception ex)
        {
            activity.SetTag("officeagent.outcome", "error");
            activity.SetStatus(ActivityStatusCode.Error, ex.GetType().Name);
            throw;
        }
        finally
        {
            if (GraphUserContext.ValidatedActor?.Subject is { Length: > 0 } user) activity.SetTag("enduser.id", user);
        }
    };

    /// <summary>The connection a call names, the only argument recorded.</summary>
    internal static string? ConnectionOf(CallToolRequestParams? request) =>
        request?.Arguments is { } arguments &&
        arguments.TryGetValue("connectionId", out var value) &&
        value.ValueKind == JsonValueKind.String
            ? value.GetString()
            : null;

    /// <summary>
    /// What a result says happened: <c>done</c>; <c>refused</c> when it lists errors or says it is
    /// not done, so nothing was written; <c>unknown</c> when a write may or may not have
    /// happened; <c>error</c> when the call itself failed. With the first error's code.
    /// </summary>
    internal static (string Outcome, string? Code) Outcome(CallToolResult result)
    {
        if (result.IsError == true) return ("error", null);
        var text = result.Content?.OfType<TextContentBlock>().FirstOrDefault()?.Text?.TrimStart();
        if (string.IsNullOrEmpty(text) || (text[0] != '{' && text[0] != '"')) return ("done", null);
        try
        {
            using var outer = JsonDocument.Parse(text);
            // A tool that returns a string reaches the client as a JSON string holding the payload.
            var payload = outer.RootElement.ValueKind == JsonValueKind.String ? outer.RootElement.GetString() : null;
            if (payload is not null && !payload.TrimStart().StartsWith('{')) return ("done", null);
            using var inner = payload is null ? null : JsonDocument.Parse(payload);
            var root = inner?.RootElement ?? outer.RootElement;
            if (root.ValueKind != JsonValueKind.Object) return ("done", null);
            string? code = null;
            if (root.TryGetProperty("errors", out var errors) && errors.ValueKind == JsonValueKind.Array && errors.GetArrayLength() > 0)
            {
                var first = errors[0];
                code = first.ValueKind == JsonValueKind.Object && first.TryGetProperty("code", out var c) && c.ValueKind == JsonValueKind.String
                    ? c.GetString()
                    : null;
                if (code == ToolErrorCodes.OutcomeUnknown) return ("unknown", code);
                return ("refused", code);
            }
            if (root.TryGetProperty("writeOutcome", out var write) && write.ValueKind == JsonValueKind.String && write.GetString() == "unknown")
                return ("unknown", ToolErrorCodes.OutcomeUnknown);
            if (root.TryGetProperty("done", out var done) && done.ValueKind == JsonValueKind.False)
                return ("refused", null);
            return ("done", null);
        }
        catch (JsonException)
        {
            return ("done", null);
        }
    }
}
