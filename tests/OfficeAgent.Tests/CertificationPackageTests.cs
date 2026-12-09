using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.Extensions.DependencyInjection;
using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

/// <summary>
/// The packages that list OfficeAgent in Microsoft 365 and Copilot Studio: the static tool list
/// they carry must be the tools a deployed server publishes, and the files they name must exist.
/// </summary>
public class CertificationPackageTests
{
    /// <summary>Set to 1 to rewrite deploy/certification/mcptools.json from the server's tools.</summary>
    private const string WriteVariable = "OFFICEAGENT_WRITE_BASELINES";

    [Fact]
    public void The_packaged_tool_list_is_what_the_deployed_server_publishes()
    {
        var path = Path.Combine(RepositoryRoot(), "deploy", "certification", "mcptools.json");
        var expected = ToolList();

        if (Environment.GetEnvironmentVariable(WriteVariable) == "1")
            File.WriteAllText(path, expected);

        Assert.True(File.Exists(path), $"{path} is missing. Run the tests with {WriteVariable}=1 to write it.");
        var committed = File.ReadAllText(path).Replace("\r\n", "\n");
        Assert.True(committed == expected,
            $"{path} differs from the tools the server publishes. Run the tests with {WriteVariable}=1 to regenerate it, and review the diff.");
    }

    [Fact]
    public void The_Agent_365_registration_names_every_published_tool()
    {
        var readme = File.ReadAllText(Path.Combine(RepositoryRoot(), "deploy", "certification", "README.md"));
        var names = JsonNode.Parse(ToolList())!["tools"]!.AsArray().Select(tool => (string)tool!["name"]!);

        Assert.Contains($"--tools \"{string.Join(",", names)}\"", readme, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("deploy/certification/manifest.json")]
    [InlineData("deploy/m365/appPackage/manifest.json")]
    public void Every_file_a_manifest_names_is_in_its_package(string manifestPath)
    {
        var manifest = Path.Combine(RepositoryRoot(), manifestPath);
        var folder = Path.GetDirectoryName(manifest)!;
        var root = JsonNode.Parse(File.ReadAllText(manifest))!;

        Assert.Equal("1.30", (string?)root["manifestVersion"]);
        var files = new List<string?>
        {
            (string?)root["icons"]?["color"],
            (string?)root["icons"]?["outline"]
        };
        files.AddRange((root["agentConnectors"] as JsonArray ?? new JsonArray())
            .Select(connector => (string?)connector?["toolSource"]?["remoteMcpServer"]?["mcpToolDescription"]?["file"]));
        files.AddRange((root["copilotAgents"]?["declarativeAgents"] as JsonArray ?? new JsonArray())
            .Select(agent => (string?)agent?["file"]));

        Assert.All(files.Where(file => file is not null), file => Assert.True(File.Exists(Path.Combine(folder, file!)), $"{manifestPath} names {file}, which is not there"));
    }

    [Fact]
    public void The_Microsoft_365_agent_s_instructions_fit_the_declarative_agent_limit()
    {
        var instructions = File.ReadAllText(Path.Combine(RepositoryRoot(), "deploy", "m365", "appPackage", "instruction.txt"));

        Assert.InRange(instructions.Length, 1, 8000);
        foreach (var tool in JsonNode.Parse(ToolList())!["tools"]!.AsArray().Select(tool => (string)tool!["name"]!))
            Assert.DoesNotContain($"{tool}(", instructions, StringComparison.Ordinal);
    }

    /// <summary>The <c>tools/list</c> result of a server deployed with the Azure template's settings.</summary>
    private static string ToolList()
    {
        var folder = Directory.CreateTempSubdirectory("officeagent-certification-").FullName;
        try
        {
            return ToolList(folder);
        }
        finally
        {
            try { Directory.Delete(folder, recursive: true); } catch (IOException) { }
        }
    }

    private static string ToolList(string folder)
    {
        var options = new OfficeAgentMcpOptions
        {
            AllowRegistration = true,
            AllowCreation = true,
            ToolProfile = "Copilot",
            StrictToolSchemas = false,
            RequirePlanSnapshot = true,
            FileSystemConnections = { new FileSystemConnectionOptions { ConnectionId = "sharepoint", RootPath = folder } }
        };
        var services = new ServiceCollection();
        OfficeAgentMcpServer.AddOfficeAgentMcp(services, options);
        using var provider = services.BuildServiceProvider();

        var tools = OfficeAgentMcpServer.CreateTools(provider.GetRequiredService<OfficeAgent.AgentFramework.OfficeAgentTools>(), options)
            .Select(tool => tool.ProtocolTool)
            .OrderBy(tool => tool.Name, StringComparer.Ordinal)
            .Select(tool => (JsonNode?)new JsonObject
            {
                ["name"] = tool.Name,
                ["description"] = tool.Description,
                ["inputSchema"] = JsonNode.Parse(tool.InputSchema.GetRawText())
            })
            .ToArray();
        var document = new JsonObject { ["tools"] = new JsonArray(tools) };
        return document.ToJsonString(new JsonSerializerOptions
        {
            WriteIndented = true,
            Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping
        }).Replace("\r\n", "\n") + "\n";
    }

    private static string RepositoryRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "OfficeAgent.NET.sln")))
            directory = directory.Parent;
        return directory?.FullName ?? throw new DirectoryNotFoundException("repository root not found");
    }
}
