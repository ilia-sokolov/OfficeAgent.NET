using System.Text.Json;
using Microsoft.Extensions.AI;
using OfficeAgent.AgentFramework;
using OfficeAgent.Mcp;
using Xunit;

namespace OfficeAgent.Tests;

/// <summary>
/// Guidance on demand: the short core, the guides that hold the rest, and the budget that keeps
/// the per-request text from growing back.
/// </summary>
public sealed class GuidanceTests
{
    private static IEnumerable<string> Bullets(string text) =>
        text.Split('\n').Select(line => line.TrimEnd('\r')).Where(line => line.StartsWith("- ", StringComparison.Ordinal));

    [Fact]
    public void Every_rule_the_core_leaves_out_is_in_exactly_one_guide()
    {
        var addressing = Bullets(OfficeAgentTools.CorePromptGuidance).ToHashSet();
        var guides = OfficeAgentTools.GuideTopics.ToDictionary(t => t, t => OfficeAgentTools.Guide(t)!);

        foreach (var bullet in Bullets(OfficeAgentTools.SystemPromptGuidance))
        {
            if (addressing.Contains(bullet)) continue;
            var expected = bullet.Replace("(the JSON shape of each is in the preview_plan description)",
                "(get_guide(\"operations\") gives the JSON shape of each)");
            var holders = guides.Where(g => Bullets(g.Value).Contains(expected)).Select(g => g.Key).ToArray();
            Assert.True(holders.Length == 1, $"'{bullet[..Math.Min(60, bullet.Length)]}' is in {holders.Length} guides");
        }
        Assert.Contains(OfficeAgentTools.PlanOperations, guides["operations"]);
    }

    [Fact]
    public void Guides_are_found_ignoring_case_and_an_unknown_topic_lists_the_real_ones()
    {
        Assert.Equal(OfficeAgentTools.Guide("powerpoint"), OfficeAgentTools.Guide("PowerPoint"));
        Assert.Null(OfficeAgentTools.Guide("visio"));
        foreach (var topic in OfficeAgentTools.GuideTopics.Where(t => t != "operations"))
            Assert.Contains("\n- ", OfficeAgentTools.Guide(topic));
    }

    [Fact]
    public async Task On_demand_adds_get_guide_and_shortens_preview_plan()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);
        var full = tools.AsAIFunctions(new OfficeAgentToolsOptions());
        var onDemand = tools.AsAIFunctions(new OfficeAgentToolsOptions { Guidance = OfficeAgentGuidance.OnDemand });

        Assert.DoesNotContain(full, f => f.Name == "get_guide");
        var guide = Assert.Single(onDemand, f => f.Name == "get_guide");
        Assert.Contains(OfficeAgentTools.PlanOperations, full.Single(f => f.Name == "preview_plan").Description);
        var brief = onDemand.Single(f => f.Name == "preview_plan").Description;
        Assert.DoesNotContain(OfficeAgentTools.PlanOperations, brief);
        Assert.Contains("get_guide(\"operations\")", brief);
        Assert.True(brief.Length < 2_000, $"preview_plan is {brief.Length} characters");

        var result = await guide.InvokeAsync(new AIFunctionArguments { ["topic"] = "excel" });
        Assert.Equal(OfficeAgentTools.Guide("excel"), result is JsonElement element ? element.GetString() : result?.ToString());
    }

    [Fact]
    public void The_server_defaults_to_on_demand_and_full_restores_the_old_text()
    {
        var options = new OfficeAgentMcpOptions { EphemeralConnectionId = "session" };
        var core = OfficeAgentMcpServer.InstructionsFor(options);
        Assert.StartsWith(OfficeAgentTools.CorePromptGuidance, core);
        Assert.Contains(OfficeAgentMcpServer.CreateResources(options),
            r => r.ProtocolResourceTemplate.UriTemplate == "officeagent://guide/powerpoint");

        options.Guidance = "full";
        Assert.StartsWith(OfficeAgentTools.SystemPromptGuidance, OfficeAgentMcpServer.InstructionsFor(options));
        Assert.DoesNotContain(OfficeAgentMcpServer.CreateResources(options),
            r => r.ProtocolResourceTemplate.UriTemplate.StartsWith("officeagent://guide/", StringComparison.Ordinal));
        Assert.DoesNotContain(OfficeAgentMcpServer.BuildToolset(options), t => t.ProtocolTool.Name == "get_guide");

        options.Guidance = "Brief";
        var error = Assert.Throws<InvalidOperationException>(() => OfficeAgentMcpServer.InstructionsFor(options));
        Assert.Contains("OnDemand or Full", error.Message);
    }

    [Fact]
    public void The_full_profile_stays_within_its_per_request_budget()
    {
        // Instructions and tool definitions go out with every request. 1.4 sent about 59,500
        // characters here; on demand sends about 31,000. Raise the budget only on purpose.
        var options = new OfficeAgentMcpOptions { EphemeralConnectionId = "session", AllowRegistration = true };
        var instructions = OfficeAgentMcpServer.InstructionsFor(options);
        var tools = OfficeAgentMcpServer.BuildToolset(options).Select(t => JsonSerializer.Serialize(t.ProtocolTool));
        var total = instructions.Length + tools.Sum(t => t.Length);
        Assert.True(total < 34_000, $"instructions and tools are {total} characters");
    }
}
