using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;

namespace OfficeAgent.Mcp;

/// <summary>
/// The <c>Compact</c> response format: the same results in fewer tokens. A result is encoded
/// once rather than as a JSON string holding JSON, quotes and non-ASCII text are written as
/// themselves rather than as <c>\uXXXX</c>, null values and empty lists are left out, a read
/// leaves out the outline when it returns the paragraphs the outline repeats, and a full-profile
/// result leaves out the Markdown <c>summary</c> that repeats its <c>changes</c>.
/// </summary>
internal static class CompactResponses
{
    private static readonly JsonSerializerOptions Writer = new()
    {
        Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping,
        WriteIndented = false
    };

    /// <summary>Wraps a tool so its text results are written compactly.</summary>
    internal static McpServerTool Wrap(McpServerTool tool, bool keepSummary) => new CompactTool(tool, keepSummary);

    /// <summary>
    /// Rewrites one text result. Text that is not JSON is returned as it is; a JSON string is
    /// unwrapped first, so a guide comes back as plain text and a report as one JSON document.
    /// </summary>
    internal static string Rewrite(string text, bool keepSummary)
    {
        JsonNode? node;
        try { node = JsonNode.Parse(text); }
        catch (JsonException) { return text; }

        if (node is JsonValue value && value.TryGetValue<string>(out var inner))
        {
            try { node = JsonNode.Parse(inner); }
            catch (JsonException) { return inner; }
            if (node is JsonValue) return inner;
        }
        if (node is null) return text;

        Trim(node, keepSummary);
        return node.ToJsonString(Writer);
    }

    private static void Trim(JsonNode node, bool keepSummary)
    {
        switch (node)
        {
            case JsonObject obj:
                if (obj["paragraphs"] is JsonArray { Count: > 0 } && obj.ContainsKey("outline"))
                    obj.Remove("outline");
                if (!keepSummary && obj["summary"] is JsonValue && obj["changes"] is JsonArray)
                    obj.Remove("summary");
                if (obj["location"] is JsonValue location && location.TryGetValue<string>(out var where) && where == "body")
                    obj.Remove("location");
                foreach (var key in obj.Select(p => p.Key).ToArray())
                {
                    var child = obj[key];
                    if (child is null || child is JsonArray { Count: 0 })
                    {
                        obj.Remove(key);
                        continue;
                    }
                    Trim(child, keepSummary);
                }
                break;
            case JsonArray array:
                foreach (var item in array)
                    if (item is not null) Trim(item, keepSummary);
                break;
        }
    }

    private sealed class CompactTool : DelegatingMcpServerTool
    {
        private readonly bool _keepSummary;

        internal CompactTool(McpServerTool inner, bool keepSummary) : base(inner) => _keepSummary = keepSummary;

        public override async ValueTask<CallToolResult> InvokeAsync(
            RequestContext<CallToolRequestParams> request, CancellationToken cancellationToken = default)
        {
            var result = await base.InvokeAsync(request, cancellationToken).ConfigureAwait(false);
            foreach (var block in result.Content.OfType<TextContentBlock>())
                block.Text = Rewrite(block.Text, _keepSummary);
            return result;
        }
    }
}
