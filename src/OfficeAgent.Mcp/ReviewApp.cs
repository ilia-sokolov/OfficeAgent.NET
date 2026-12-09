using System.Reflection;
using System.Text.Json.Nodes;
using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeAgent.AgentFramework;

namespace OfficeAgent.Mcp;

/// <summary>
/// The review view (MCP Apps): a page a host shows beside <c>preview_plan</c>'s result, listing
/// what the plan would change, with Apply and Discard. Apply calls <c>apply_reviewed_plan</c>,
/// which saves only if the document still has the bytes the preview read. Hosts without MCP
/// Apps ignore the link and show the text result as before.
/// </summary>
internal static class ReviewApp
{
    /// <summary>The view's resource URI.</summary>
    internal const string ResourceUri = "ui://officeagent/review";

    /// <summary>The MIME type MCP Apps requires of a view.</summary>
    internal const string MimeType = "text/html;profile=mcp-app";

    /// <summary>The tool whose result the view shows.</summary>
    internal const string PreviewTool = "preview_plan";

    /// <summary>The tool the view calls to apply; hidden from the model where the host supports it.</summary>
    internal const string ApplyTool = "apply_reviewed_plan";

    private static readonly Lazy<string> Page = new(() =>
    {
        using var stream = typeof(ReviewApp).Assembly.GetManifestResourceStream("OfficeAgent.Mcp.ReviewApp.html")
            ?? throw new InvalidOperationException("The review view is missing from the assembly.");
        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    });

    /// <summary>The page, self-contained: no script, style or font is loaded from elsewhere.</summary>
    internal static string Html => Page.Value;

    /// <summary>The <c>_meta</c> that links <c>preview_plan</c> to the view.</summary>
    internal static JsonObject PreviewMeta() => new()
    {
        ["ui"] = new JsonObject { ["resourceUri"] = ResourceUri }
    };

    /// <summary>The <c>_meta</c> that keeps <c>apply_reviewed_plan</c> for the view, not the model.</summary>
    internal static JsonObject ApplyMeta() => new()
    {
        ["ui"] = new JsonObject { ["visibility"] = new JsonArray("app") }
    };

    /// <summary>The view as a resource.</summary>
    internal static McpServerResource Resource() =>
        McpServerResource.Create(
            () => new TextResourceContents
            {
                Uri = ResourceUri,
                MimeType = MimeType,
                Text = Html,
                Meta = new JsonObject { ["ui"] = new JsonObject { ["prefersBorder"] = true } }
            },
            new McpServerResourceCreateOptions
            {
                UriTemplate = ResourceUri,
                Name = "OfficeAgent review",
                Title = "Review a change before it is saved",
                Description = "Shows what a previewed plan would change, with Apply and Discard.",
                MimeType = MimeType
            });

    /// <summary>The tool the view calls to apply the previewed plan.</summary>
    internal static McpServerTool ApplyReviewedTool(OfficeAgentTools tools, bool strictToolSchemas)
    {
        var options = ToolAnnotations.For(ApplyTool);
        options.Meta = ApplyMeta();
        return McpServerTool.Create(tools.ReviewedApplyFunction(strictToolSchemas), options);
    }
}
