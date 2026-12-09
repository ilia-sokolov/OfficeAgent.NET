using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

/// <summary>
/// One span per tool call with the tool, connection, outcome and code, and nothing a document
/// holds.
/// </summary>
public sealed class ToolTelemetryTests
{
    [Theory]
    [InlineData("""{"done":true,"errors":[]}""", "done", null)]
    [InlineData("""{"errors":[{"code":"anchor-not-found","message":"x"}]}""", "refused", "anchor-not-found")]
    [InlineData("""{"errors":[{"code":"outcome-unknown","message":"x"}]}""", "unknown", "outcome-unknown")]
    [InlineData("""{"writeOutcome":"unknown"}""", "unknown", "outcome-unknown")]
    [InlineData("""{"done":false}""", "refused", null)]
    [InlineData("plain text", "done", null)]
    [InlineData("{not json", "done", null)]
    [InlineData("\"{\\\"errors\\\":[{\\\"code\\\":\\\"not-found\\\"}]}\"", "refused", "not-found")]
    [InlineData("\"just a sentence\"", "done", null)]
    public void Outcome_reads_what_the_result_says(string text, string outcome, string? code)
    {
        var result = new CallToolResult { Content = [new TextContentBlock { Text = text }] };
        Assert.Equal((outcome, code), ToolTelemetry.Outcome(result));
    }

    [Fact]
    public void A_failed_call_is_an_error()
    {
        var result = new CallToolResult { IsError = true, Content = [new TextContentBlock { Text = "boom" }] };
        Assert.Equal(("error", (string?)null), ToolTelemetry.Outcome(result));
    }

    [Fact]
    public void Only_a_string_connection_id_is_read()
    {
        Assert.Equal("docs", ToolTelemetry.ConnectionOf(Params(new { connectionId = "docs", name = "secret.docx" })));
        Assert.Null(ToolTelemetry.ConnectionOf(Params(new { connectionId = 3 })));
        Assert.Null(ToolTelemetry.ConnectionOf(Params(new { name = "secret.docx" })));
        Assert.Null(ToolTelemetry.ConnectionOf(null));
    }

    [Fact]
    public async Task Each_call_gets_a_span_without_document_content()
    {
        var spans = new ConcurrentQueue<Activity>();
        using var listener = new ActivityListener
        {
            ShouldListenTo = source => source.Name == ToolTelemetry.SourceName,
            Sample = (ref ActivityCreationOptions<ActivityContext> _) => ActivitySamplingResult.AllDataAndRecorded,
            ActivityStopped = spans.Enqueue
        };
        ActivitySource.AddActivityListener(listener);

        var options = new OfficeAgentMcpOptions { EphemeralConnectionId = "telemetry-session", AllowCreation = true };
        var builder = WebApplication.CreateBuilder(new[] { "--urls", "http://127.0.0.1:0" });
        builder.Services.AddHttpContextAccessor();
        builder.Services.AddMcpServer()
            .WithHttpTransport()
            .WithRequestFilters(filters => filters.AddCallToolFilter(ToolTelemetry.Filter))
            .WithTools(OfficeAgentMcpServer.BuildToolset(options));
        await using var app = builder.Build();
        app.MapMcp();
        await app.StartAsync();
        var address = new Uri(app.Services.GetRequiredService<IServer>()
            .Features.Get<IServerAddressesFeature>()!.Addresses.Single());

        await using var client = await McpClient.CreateAsync(new HttpClientTransport(
            new HttpClientTransportOptions { Endpoint = address, TransportMode = HttpTransportMode.StreamableHttp },
            NullLoggerFactory.Instance));

        await client.CallToolAsync("import_document_content", new Dictionary<string, object?>
        {
            ["connectionId"] = "telemetry-session",
            ["name"] = "confidential-merger.docx",
            ["contentBase64"] = Convert.ToBase64String(DocxFactory.Contract())
        });
        await client.CallToolAsync("export_document_content", new Dictionary<string, object?>
        {
            ["connectionId"] = "telemetry-session",
            ["documentId"] = "no-such-document"
        });

        var ours = spans.Where(s => Equals(s.GetTagItem("officeagent.connection_id"), "telemetry-session")).ToList();
        var imported = Assert.Single(ours, s => Equals(s.GetTagItem("mcp.tool.name"), "import_document_content"));
        Assert.Equal("tools/call import_document_content", imported.DisplayName);
        Assert.Equal("done", imported.GetTagItem("officeagent.outcome"));
        Assert.Equal(ActivityStatusCode.Unset, imported.Status);

        var exported = Assert.Single(ours, s => Equals(s.GetTagItem("mcp.tool.name"), "export_document_content"));
        Assert.Equal("refused", exported.GetTagItem("officeagent.outcome"));
        Assert.Equal("not-found", exported.GetTagItem("officeagent.error_code"));
        Assert.Equal(ActivityStatusCode.Error, exported.Status);

        foreach (var span in ours)
        {
            Assert.All(span.TagObjects, tag => Assert.DoesNotContain("confidential", tag.Value?.ToString() ?? ""));
            Assert.All(span.TagObjects, tag => Assert.DoesNotContain("no-such-document", tag.Value?.ToString() ?? ""));
        }
    }

    private static CallToolRequestParams Params(object arguments) => new()
    {
        Name = "read_document",
        Arguments = JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(JsonSerializer.Serialize(arguments))
    };
}
