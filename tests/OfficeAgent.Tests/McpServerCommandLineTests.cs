using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

public sealed class McpServerCommandLineTests
{
    [Fact]
    public void CommandLineHelp_mentions_the_main_options()
    {
        var help = OfficeAgentMcpServer.CommandLineHelp("1.5.0");

        Assert.Contains("officeagent-mcp 1.5.0", help);
        Assert.Contains("--stdio", help);
        Assert.Contains("--config", help);
        Assert.Contains("cli <command>", help);
        Assert.Contains("--bridge", help);
        Assert.Contains("--install-pdfium", help);
        Assert.Contains("--version", help);
        Assert.Contains("--help", help);
        Assert.Contains("docs/mcp-server.md", help);
    }

    [Fact]
    public void ReportedVersion_prefers_informational_version_without_build_metadata()
    {
        var version = OfficeAgentMcpServer.ReportedVersion("1.5.0+abc123", new System.Version(1, 0, 0, 0));

        Assert.Equal("1.5.0", version);
    }
}
