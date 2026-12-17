using ModelContextProtocol.Protocol;
using ModelContextProtocol.Server;
using OfficeAgent.AgentFramework;

namespace OfficeAgent.Mcp;

/// <summary>
/// The editing guides as MCP resources, one per topic, for hosts that let the user or the model
/// read resources. They hold the same text <c>get_guide</c> returns.
/// </summary>
internal static class GuideResources
{
    internal const string UriPrefix = "officeagent://guide/";

    internal static IEnumerable<McpServerResource> All() =>
        OfficeAgentTools.GuideTopics.Select(topic =>
        {
            var uri = UriPrefix + topic;
            var text = OfficeAgentTools.Guide(topic)!;
            return McpServerResource.Create(
                () => new TextResourceContents { Uri = uri, MimeType = "text/plain", Text = text },
                new McpServerResourceCreateOptions
                {
                    UriTemplate = uri,
                    Name = "OfficeAgent guide: " + topic,
                    Title = "Editing guide: " + topic,
                    Description = "The OfficeAgent editing guidance for " + topic + ", the same text get_guide returns.",
                    MimeType = "text/plain"
                });
        });
}
