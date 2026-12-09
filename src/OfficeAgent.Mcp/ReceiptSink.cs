using System.Text.Json;
using System.Text.Json.Nodes;
using Azure;
using Azure.Storage.Blobs;
using Azure.Storage.Blobs.Models;
using Microsoft.Extensions.Logging;
using Microsoft.Extensions.Logging.Abstractions;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace OfficeAgent.Mcp;

/// <summary>
/// Copies each committed receipt a tool returns into Azure Blob Storage, one blob per receipt,
/// written once and never overwritten. The blob holds the receipt (hashes, outcome, actor, the
/// output reference) with the tool and connection; no document content. A failed copy is
/// logged and does not fail the call, because the document is already saved.
/// </summary>
internal sealed class ReceiptSink
{
    private readonly BlobContainerClient _container;
    private readonly ILogger _logger;
    private readonly Func<DateTimeOffset> _clock;

    internal ReceiptSink(BlobContainerClient container, ILogger? logger = null, Func<DateTimeOffset>? clock = null)
    {
        _container = container ?? throw new ArgumentNullException(nameof(container));
        _logger = logger ?? NullLogger.Instance;
        _clock = clock ?? (() => DateTimeOffset.UtcNow);
    }

    /// <summary>The call-tool filter that copies receipts after the call returns.</summary>
    internal McpRequestHandler<CallToolRequestParams, CallToolResult> Filter(
        McpRequestHandler<CallToolRequestParams, CallToolResult> next) => async (context, cancellationToken) =>
    {
        var result = await next(context, cancellationToken).ConfigureAwait(false);
        await WriteAsync(context.Params?.Name, ToolTelemetry.ConnectionOf(context.Params), result, cancellationToken).ConfigureAwait(false);
        return result;
    };

    /// <summary>Writes every committed receipt in the result. Returns how many were written.</summary>
    internal async Task<int> WriteAsync(string? tool, string? connectionId, CallToolResult result, CancellationToken cancellationToken)
    {
        var written = 0;
        foreach (var receipt in CommittedReceipts(result))
        {
            var now = _clock();
            var record = new JsonObject
            {
                ["recordedUtc"] = now.ToString("O"),
                ["tool"] = tool,
                ["connectionId"] = connectionId,
                ["receipt"] = receipt
            };
            var name = $"receipts/{now:yyyy}/{now:MM}/{now:dd}/{now:HHmmssfff}-{Guid.NewGuid():N}.json";
            try
            {
                await _container.GetBlobClient(name).UploadAsync(BinaryData.FromString(record.ToJsonString()), new BlobUploadOptions
                {
                    Conditions = new BlobRequestConditions { IfNoneMatch = ETag.All },
                    HttpHeaders = new BlobHttpHeaders { ContentType = "application/json" }
                }, cancellationToken).ConfigureAwait(false);
                written++;
            }
            catch (Exception ex) when (ex is RequestFailedException or HttpRequestException or Azure.Identity.AuthenticationFailedException)
            {
                _logger.LogWarning("A receipt from {Tool} on {ConnectionId} was not copied to the receipt store: {Error}",
                    tool, connectionId, ex.GetType().Name + (ex is RequestFailedException r ? " " + r.Status : string.Empty));
            }
        }
        return written;
    }

    /// <summary>
    /// The receipts in a tool result whose outcome is Committed: the top-level <c>receipt</c>
    /// and those of batch <c>items</c> or <c>outputs</c>.
    /// </summary>
    internal static IEnumerable<JsonNode> CommittedReceipts(CallToolResult result)
    {
        if (result.IsError == true) yield break;
        var text = result.Content?.OfType<TextContentBlock>().FirstOrDefault()?.Text;
        if (Payload(text) is not JsonObject root) yield break;
        foreach (var receipt in Receipts(root, depth: 0))
            yield return receipt.DeepClone();
    }

    private static IEnumerable<JsonNode> Receipts(JsonObject node, int depth)
    {
        if (node["receipt"] is JsonObject receipt &&
            receipt["outcome"]?.GetValueKind() == JsonValueKind.String &&
            string.Equals(receipt["outcome"]!.GetValue<string>(), "Committed", StringComparison.OrdinalIgnoreCase))
            yield return receipt;
        if (depth >= 2) yield break;
        foreach (var property in node)
        {
            if (property.Key == "receipt" || property.Value is not JsonArray array) continue;
            foreach (var item in array.OfType<JsonObject>())
            foreach (var nested in Receipts(item, depth + 1))
                yield return nested;
        }
    }

    /// <summary>The result object, unwrapping a tool's string result sent as a JSON string.</summary>
    private static JsonNode? Payload(string? text)
    {
        if (string.IsNullOrWhiteSpace(text)) return null;
        try
        {
            var node = JsonNode.Parse(text);
            if (node?.GetValueKind() == JsonValueKind.String) node = JsonNode.Parse(node.GetValue<string>());
            return node;
        }
        catch (JsonException)
        {
            return null;
        }
    }
}
