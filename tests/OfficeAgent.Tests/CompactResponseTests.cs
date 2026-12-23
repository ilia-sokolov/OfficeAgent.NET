using System.Text.Json;
using System.Text.Json.Nodes;
using OfficeAgent.Mcp;
using Xunit;

namespace OfficeAgent.Tests;

/// <summary>
/// The Compact response format: the same results in fewer tokens, and nothing a caller needs
/// left out.
/// </summary>
public sealed class CompactResponseTests
{
    private static string Encoded(object value) => JsonSerializer.Serialize(JsonSerializer.Serialize(value));

    [Fact]
    public void A_report_is_encoded_once_with_its_text_as_written()
    {
        var text = Encoded(new { isValid = true, context = "… within \"thirty\" days, счёт …" });

        var compact = CompactResponses.Rewrite(text, keepSummary: false);

        Assert.Equal("{\"isValid\":true,\"context\":\"… within \\\"thirty\\\" days, счёт …\"}", compact);
    }

    [Fact]
    public void Plain_text_comes_back_as_plain_text()
    {
        Assert.Equal("Working with an Excel workbook\n- a rule", CompactResponses.Rewrite(JsonSerializer.Serialize("Working with an Excel workbook\n- a rule"), false));
        Assert.Equal("not json at all", CompactResponses.Rewrite("not json at all", false));
    }

    [Fact]
    public void Nulls_and_empty_lists_go_but_empty_strings_and_zeros_stay()
    {
        var text = Encoded(new
        {
            receipt = (object?)null,
            errors = Array.Empty<object>(),
            changes = new[] { new { target = new { paraId = "w14:1", expect = "", occurrence = 0 }, warning = (string?)null } }
        });

        var node = JsonNode.Parse(CompactResponses.Rewrite(text, false))!.AsObject();

        Assert.False(node.ContainsKey("receipt"));
        Assert.False(node.ContainsKey("errors"));
        var change = node["changes"]![0]!.AsObject();
        Assert.False(change.ContainsKey("warning"));
        Assert.Equal("", (string?)change["target"]!["expect"]);
        Assert.Equal(0, (int)change["target"]!["occurrence"]!);
    }

    [Fact]
    public void A_read_drops_the_outline_only_when_it_returns_the_paragraphs()
    {
        var withParagraphs = Encoded(new { outline = new[] { new { text = "Title" } }, paragraphs = new[] { new { text = "Title", location = "body" }, new { text = "Page 1", location = "footer" } } });
        var outlineOnly = Encoded(new { outline = new[] { new { text = "Title" } }, paragraphs = Array.Empty<object>() });

        var read = JsonNode.Parse(CompactResponses.Rewrite(withParagraphs, false))!.AsObject();
        Assert.False(read.ContainsKey("outline"));
        Assert.False(read["paragraphs"]![0]!.AsObject().ContainsKey("location"));
        Assert.Equal("footer", (string?)read["paragraphs"]![1]!["location"]);
        Assert.True(JsonNode.Parse(CompactResponses.Rewrite(outlineOnly, false))!.AsObject().ContainsKey("outline"));
    }

    [Fact]
    public void The_summary_goes_in_the_full_profile_and_stays_in_the_copilot_profile()
    {
        var text = Encoded(new { summary = "**Preview**: 1 change.", changes = new[] { new { verb = "changeText" } } });

        Assert.False(JsonNode.Parse(CompactResponses.Rewrite(text, keepSummary: false))!.AsObject().ContainsKey("summary"));
        Assert.True(JsonNode.Parse(CompactResponses.Rewrite(text, keepSummary: true))!.AsObject().ContainsKey("summary"));
    }

    [Theory]
    [InlineData("Full", "", false)]
    [InlineData("Copilot", "", true)]
    [InlineData("Full", "compact", true)]
    [InlineData("Copilot", "Standard", false)]
    public void The_format_follows_the_setting_or_the_profile(string profile, string format, bool compact)
    {
        var options = new OfficeAgentMcpOptions { ToolProfile = profile, ResponseFormat = format };
        Assert.Equal(compact, OfficeAgentMcpServer.CompactResponsesOn(options));
    }

    [Fact]
    public void An_unknown_format_stops_the_server()
    {
        var error = Assert.Throws<InvalidOperationException>(() =>
            OfficeAgentMcpServer.CompactResponsesOn(new OfficeAgentMcpOptions { ResponseFormat = "Tiny" }));
        Assert.Contains("Standard or Compact", error.Message);
    }
}
