using System.Text.Json;
using OfficeAgent.AgentFramework;
using OfficeAgent.Mcp;
using Xunit;

namespace OfficeAgent.Tests;

/// <summary>
/// The Edit tool profile: the plan tools an agent needs to open, read and edit a document, and
/// little else, so each request carries a quarter of the full profile's text.
/// </summary>
public sealed class EditProfileTests
{
    [Fact]
    public void The_library_returns_the_edit_tools_with_guidance_on_demand()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);

        var functions = tools.AsAIFunctions(new OfficeAgentToolsOptions { Profile = OfficeAgentToolProfile.Edit, AllowRegistration = true });

        Assert.Equal(OfficeAgentTools.EditTools, functions.Select(f => f.Name));
        Assert.DoesNotContain(OfficeAgentTools.PlanOperations, functions.Single(f => f.Name == "preview_plan").Description);
        foreach (var function in functions)
            foreach (var keyword in new[] { "$ref", "anyOf", "allOf", "oneOf", "$defs" })
                Assert.DoesNotContain($"\"{keyword}\"", function.JsonSchema.GetRawText(), StringComparison.Ordinal);
    }

    [Fact]
    public void The_profile_needs_registration()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);

        var error = Assert.Throws<InvalidOperationException>(() =>
            tools.AsAIFunctions(new OfficeAgentToolsOptions { Profile = OfficeAgentToolProfile.Edit }));
        Assert.Contains("AllowRegistration", error.Message);
    }

    [Fact]
    public void The_server_publishes_at_most_ten_tools_with_short_instructions_and_compact_results()
    {
        var root = Directory.CreateTempSubdirectory("officeagent-edit-profile-").FullName;
        var options = new OfficeAgentMcpOptions { ToolProfile = "edit" };
        options.FileSystemConnections.Add(new FileSystemConnectionOptions { ConnectionId = "documents", RootPath = root });

        var tools = OfficeAgentMcpServer.BuildToolset(options);
        var names = tools.Select(t => t.ProtocolTool.Name).ToArray();
        var instructions = OfficeAgentMcpServer.InstructionsFor(options);

        Assert.True(names.Length <= 10, string.Join(", ", names));
        Assert.Subset(names.ToHashSet(), OfficeAgentTools.EditTools.ToHashSet());
        Assert.StartsWith(OfficeAgentTools.CorePromptGuidance + OfficeAgentTools.EditPromptGuidance, instructions);
        Assert.True(OfficeAgentMcpServer.CompactResponsesOn(options));
        Assert.Contains(OfficeAgentMcpServer.CreateResources(options),
            r => r.ProtocolResourceTemplate.UriTemplate == "officeagent://guide/word");

        // 1.4 sent about 59,500 characters with each request; the Edit profile about 17,300.
        var total = instructions.Length + tools.Sum(t => JsonSerializer.Serialize(t.ProtocolTool).Length);
        Assert.True(total < 18_500, $"instructions and tools are {total} characters");
        Directory.Delete(root, recursive: true);
    }

    [Fact]
    public void A_server_without_registration_says_which_setting_the_profile_needs()
    {
        var error = Assert.Throws<InvalidOperationException>(() => OfficeAgentMcpServer.BuildToolset(
            new OfficeAgentMcpOptions { EphemeralConnectionId = "session", ToolProfile = "Edit" }));
        Assert.Contains("OfficeAgent:AllowRegistration", error.Message);
    }

    [Fact]
    public void An_unknown_profile_names_all_three()
    {
        var error = Assert.Throws<InvalidOperationException>(() =>
            OfficeAgentMcpServer.InstructionsFor(new OfficeAgentMcpOptions { ToolProfile = "Minimal" }));
        Assert.Contains("Full, Copilot or Edit", error.Message);
    }
}
