using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Logging.Abstractions;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeAgent.AgentFramework;
using OfficeAgent.Mcp;

namespace OfficeAgent.Tests;

/// <summary>
/// Review before it is written: every edit result carries a Markdown summary, the review view
/// shows a preview with Apply and Discard, and Apply saves only the document that was previewed.
/// </summary>
public sealed class ReviewAppTests
{
    private const string SetSubject =
        "{ \"operations\": [ { \"op\": \"setProperty\", " +
        "\"target\": { \"$anchor\": \"node\", \"kind\": \"docProperty\", \"path\": \"core/subject\" }, " +
        "\"value\": \"Adapted for Globex\" } ] }";

    private const string SetTitle =
        "{ \"operations\": [ { \"op\": \"setProperty\", " +
        "\"target\": { \"$anchor\": \"node\", \"kind\": \"docProperty\", \"path\": \"core/title\" }, " +
        "\"value\": \"Changed meanwhile\" } ] }";

    [Fact]
    public async Task A_previewed_plan_is_applied_while_the_document_is_unchanged()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");

        using var preview = JsonDocument.Parse(await tools.PreviewPlan("workspace", added.ItemId, SetSubject));
        var inputSha256 = preview.RootElement.GetProperty("receipt").GetProperty("inputSha256").GetString()!;
        Assert.StartsWith("**Preview, nothing saved yet**: 1 change.", preview.RootElement.GetProperty("summary").GetString());

        using var applied = JsonDocument.Parse(await tools.ApplyReviewedPlan("workspace", added.ItemId, SetSubject, inputSha256));

        Assert.True(applied.RootElement.GetProperty("committed").GetBoolean(), applied.RootElement.ToString());
        Assert.Equal(inputSha256, applied.RootElement.GetProperty("receipt").GetProperty("inputSha256").GetString());
        Assert.StartsWith("**Saved contract.docx**: 1 change.", applied.RootElement.GetProperty("summary").GetString());
    }

    [Fact]
    public async Task A_document_changed_since_the_preview_is_not_written()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);
        var added = await workspace.Client.RegisterBytesAsync("workspace", workspace.Root, DocxFactory.Contract(), "contract.docx");

        using var preview = JsonDocument.Parse(await tools.PreviewPlan("workspace", added.ItemId, SetSubject));
        var inputSha256 = preview.RootElement.GetProperty("receipt").GetProperty("inputSha256").GetString()!;
        using (var meanwhile = JsonDocument.Parse(await tools.ApplyPlan("workspace", added.ItemId, SetTitle)))
            Assert.True(meanwhile.RootElement.GetProperty("committed").GetBoolean());
        var before = await BytesAsync(workspace, added.ItemId);

        using var refused = JsonDocument.Parse(await tools.ApplyReviewedPlan("workspace", added.ItemId, SetSubject, inputSha256));

        Assert.False(refused.RootElement.GetProperty("committed").GetBoolean());
        Assert.Equal("stale-snapshot", refused.RootElement.GetProperty("errors")[0].GetProperty("code").GetString());
        Assert.Equal("notWritten", refused.RootElement.GetProperty("writeOutcome").GetString());
        Assert.StartsWith("**Nothing was saved**: 1 problem.\n- `stale-snapshot`", refused.RootElement.GetProperty("summary").GetString());
        Assert.Equal(before, await BytesAsync(workspace, added.ItemId));
    }

    [Fact]
    public async Task Applying_a_reviewed_plan_needs_the_preview_hash()
    {
        using var workspace = new AiToolsTests.ToolsWorkspace();
        var tools = new OfficeAgentTools(workspace.Client);

        using var refused = JsonDocument.Parse(await tools.ApplyReviewedPlan("workspace", "any", SetSubject, " "));

        Assert.Equal("invalid-argument", refused.RootElement.GetProperty("errors")[0].GetProperty("code").GetString());
    }

    [Fact]
    public async Task The_server_links_preview_plan_to_the_view_and_hides_the_apply_tool_from_the_model()
    {
        await using var server = await Server.StartAsync(new OfficeAgentMcpOptions { EphemeralConnectionId = "session" });

        var tools = await server.Client.ListToolsAsync();
        var preview = Assert.Single(tools, t => t.Name == "preview_plan");
        Assert.Equal(ReviewApp.ResourceUri, (string?)preview.ProtocolTool.Meta?["ui"]?["resourceUri"]);
        var apply = Assert.Single(tools, t => t.Name == "apply_reviewed_plan");
        Assert.Equal("app", (string?)apply.ProtocolTool.Meta?["ui"]?["visibility"]?[0]);
        Assert.True(apply.ProtocolTool.Annotations?.DestructiveHint);

        var resources = await server.Client.ListResourcesAsync();
        Assert.Contains(resources, r => r.Uri == ReviewApp.ResourceUri);
        var read = await server.Client.ReadResourceAsync(ReviewApp.ResourceUri);
        var page = Assert.IsType<TextResourceContents>(Assert.Single(read.Contents));
        Assert.Equal("text/html;profile=mcp-app", page.MimeType);
        Assert.StartsWith("<!DOCTYPE html>", page.Text);
        Assert.True((bool?)page.Meta?["ui"]?["prefersBorder"]);
    }

    [Fact]
    public async Task The_view_round_trip_saves_through_the_server()
    {
        await using var server = await Server.StartAsync(new OfficeAgentMcpOptions { EphemeralConnectionId = "session" });
        var imported = await CallAsync(server.Client, "import_document_content", new Dictionary<string, object?>
        {
            ["connectionId"] = "session", ["name"] = "contract.docx", ["contentBase64"] = Convert.ToBase64String(DocxFactory.Contract())
        });
        var documentId = imported.GetProperty("documentId").GetString()!;
        var preview = await CallAsync(server.Client, "preview_plan", new Dictionary<string, object?>
        {
            ["connectionId"] = "session", ["documentId"] = documentId, ["planJson"] = SetSubject
        });

        // What the view sends when the person chooses Apply.
        var applied = await CallAsync(server.Client, "apply_reviewed_plan", new Dictionary<string, object?>
        {
            ["connectionId"] = "session", ["documentId"] = documentId, ["planJson"] = SetSubject,
            ["inputSha256"] = preview.GetProperty("receipt").GetProperty("inputSha256").GetString(),
            ["saveMode"] = "Replace", ["newName"] = ""
        });

        Assert.True(applied.GetProperty("committed").GetBoolean(), applied.ToString());
    }

    [Theory]
    [InlineData(false, "Full")]
    [InlineData(true, "Copilot")]
    public async Task Without_the_view_nothing_links_to_it(bool reviewApp, string profile)
    {
        var options = new OfficeAgentMcpOptions { EphemeralConnectionId = "session", ReviewApp = reviewApp, ToolProfile = profile };
        await using var server = await Server.StartAsync(options);

        var tools = await server.Client.ListToolsAsync();
        Assert.DoesNotContain(tools, t => t.Name == "apply_reviewed_plan");
        Assert.All(tools, t => Assert.Null(t.ProtocolTool.Meta?["ui"]));
        Assert.DoesNotContain(OfficeAgentMcpServer.CreateResources(options),
            r => r.ProtocolResourceTemplate.UriTemplate.StartsWith("ui://", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Copilot_review_before_save_links_the_job_tools_to_the_view_and_apply_saves()
    {
        var root = Path.Combine(Path.GetTempPath(), $"officeagent-review-{Guid.NewGuid():N}");
        Directory.CreateDirectory(root);
        try
        {
            var original = DocxFactory.Contract();
            File.WriteAllBytes(Path.Combine(root, "contract.docx"), original);
            var options = new OfficeAgentMcpOptions
            {
                AllowRegistration = true,
                ToolProfile = "Copilot",
                StrictToolSchemas = false,
                ReviewBeforeSave = true,
                FileSystemConnections = { new FileSystemConnectionOptions { ConnectionId = "documents", RootPath = root } }
            };
            await using var server = await Server.StartAsync(options);

            var tools = await server.Client.ListToolsAsync();
            foreach (var name in OfficeAgentMcpServer.ReviewedCopilotTools)
            {
                var linked = Assert.Single(tools, t => t.Name == name);
                Assert.Equal(ReviewApp.ResourceUri, (string?)linked.ProtocolTool.Meta?["ui"]?["resourceUri"]);
                Assert.False(linked.ProtocolTool.Annotations?.DestructiveHint);
            }
            Assert.Equal("app", (string?)Assert.Single(tools, t => t.Name == "apply_reviewed_plan").ProtocolTool.Meta?["ui"]?["visibility"]?[0]);
            Assert.Null(Assert.Single(tools, t => t.Name == "read_document").ProtocolTool.Meta?["ui"]);
            Assert.Contains(await server.Client.ListResourcesAsync(), r => r.Uri == ReviewApp.ResourceUri);
            Assert.Contains("only Apply saves", OfficeAgentMcpServer.InstructionsFor(options));

            var preview = await CallAsync(server.Client, "revise_document", new Dictionary<string, object?>
            {
                ["connectionId"] = "documents", ["source"] = "contract.docx",
                ["changes"] = new[] { new Dictionary<string, object?> { ["find"] = "Service Agreement", ["replaceWith"] = "Agreement" } }
            });
            Assert.False(preview.GetProperty("saved").GetBoolean(), preview.ToString());
            Assert.Equal(original, File.ReadAllBytes(Path.Combine(root, "contract.docx")));

            // What the view sends when the person chooses Apply: the result's review block.
            var review = preview.GetProperty("review");
            var applied = await CallAsync(server.Client, "apply_reviewed_plan", new Dictionary<string, object?>
            {
                ["connectionId"] = review.GetProperty("connectionId").GetString(),
                ["documentId"] = review.GetProperty("documentId").GetString(),
                ["planJson"] = review.GetProperty("planJson").GetString(),
                ["inputSha256"] = review.GetProperty("inputSha256").GetString(),
                ["saveMode"] = review.GetProperty("saveMode").GetString(), ["newName"] = ""
            });

            Assert.True(applied.GetProperty("committed").GetBoolean(), applied.ToString());
            Assert.NotEqual(original, File.ReadAllBytes(Path.Combine(root, "contract.docx")));
        }
        finally
        {
            try { Directory.Delete(root, recursive: true); } catch (IOException) { }
        }
    }

    [Theory]
    [InlineData("Full", true, "ToolProfile is not Copilot")]
    [InlineData("Copilot", false, "ReviewApp is off")]
    public void Review_before_save_needs_the_copilot_profile_and_the_view(string profile, bool reviewApp, string expected)
    {
        var options = new OfficeAgentMcpOptions { ToolProfile = profile, ReviewApp = reviewApp, ReviewBeforeSave = true };

        var error = Assert.Throws<InvalidOperationException>(() => new ServiceCollection().AddOfficeAgentMcp(options));

        Assert.Contains(expected, error.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task A_shared_recent_save_store_needs_an_https_container_and_refuses_crafted_keys()
    {
        var error = Assert.Throws<InvalidOperationException>(() => new ServiceCollection().AddOfficeAgentMcp(
            new OfficeAgentMcpOptions { RecentSaves = { StoreUri = "http://example.blob.core.windows.net/registrations" } }));
        var store = OfficeAgentMcpServer.CreateRecentSaveStore(
            new OfficeAgentMcpOptions { RecentSaves = { StoreUri = "https://example.blob.core.windows.net/registrations" } });

        Assert.Contains("RecentSaves:StoreUri", error.Message, StringComparison.Ordinal);
        Assert.Null(OfficeAgentMcpServer.CreateRecentSaveStore(new OfficeAgentMcpOptions()));
        Assert.IsType<BlobRecentSaveStore>(store);
        Assert.Null(await store!.FindAsync("../sharepoint/documents/x"));
        await Assert.ThrowsAsync<ArgumentException>(() => store.RememberAsync("../x", new RecentSave()));
    }

    [Fact]
    public void The_view_loads_nothing_from_elsewhere_and_writes_no_markup_from_data()
    {
        var html = ReviewApp.Html;

        Assert.DoesNotContain("innerHTML", html);
        Assert.DoesNotContain("outerHTML", html);
        Assert.DoesNotContain("insertAdjacentHTML", html);
        Assert.DoesNotContain("<script src", html);
        Assert.DoesNotContain("<link", html);
        Assert.DoesNotContain("@import", html);
        Assert.Contains("\"ui/initialize\"", html);
        Assert.Contains("\"apply_reviewed_plan\"", html);
    }

    [Fact]
    public void The_view_edits_exactly_the_fields_the_review_items_offer()
    {
        // The Copilot profile's review items offer "with" (a replacement), "text" (a comment) and
        // "cell" (a value or formula); the view writes only fields it knows into the plan.
        var match = System.Text.RegularExpressions.Regex.Match(ReviewApp.Html, @"const FIELDS = \[([^\]]*)\]");

        Assert.True(match.Success);
        Assert.Equal(new[] { "with", "text", "cell" },
            match.Groups[1].Value.Split(',').Select(field => field.Trim().Trim('"')));
    }

    private static async Task<byte[]> BytesAsync(AiToolsTests.ToolsWorkspace workspace, string itemId)
    {
        using var content = await workspace.Client.OpenReadAsync(OfficeAgent.Abstractions.DocumentReference.ForFileSystem("workspace", itemId));
        using var copy = new MemoryStream();
        await content.Stream.CopyToAsync(copy);
        return copy.ToArray();
    }

    private static async Task<JsonElement> CallAsync(McpClient client, string name, IReadOnlyDictionary<string, object?> arguments)
    {
        var result = await client.CallToolAsync(name, arguments);
        var text = Assert.Single(result.Content.OfType<TextContentBlock>()).Text;
        using var document = JsonDocument.Parse(text);
        var json = document.RootElement.ValueKind == JsonValueKind.String ? document.RootElement.GetString()! : text;
        using var inner = JsonDocument.Parse(json);
        return inner.RootElement.Clone();
    }

    internal sealed class Server : IAsyncDisposable
    {
        private readonly WebApplication _app;

        private Server(WebApplication app, McpClient client)
        {
            _app = app;
            Client = client;
        }

        public McpClient Client { get; }

        public static async Task<Server> StartAsync(OfficeAgentMcpOptions options)
        {
            var builder = WebApplication.CreateBuilder(new[] { "--urls", "http://127.0.0.1:0" });
            builder.Services.AddHttpContextAccessor();
            builder.Services.AddMcpServer()
                .WithHttpTransport()
                .WithTools(OfficeAgentMcpServer.BuildToolset(options))
                .WithResources(OfficeAgentMcpServer.CreateResources(options));
            var app = builder.Build();
            app.MapMcp();
            await app.StartAsync();
            var address = new Uri(app.Services.GetRequiredService<IServer>()
                .Features.Get<IServerAddressesFeature>()!.Addresses.Single());
            var client = await McpClient.CreateAsync(new HttpClientTransport(
                new HttpClientTransportOptions { Endpoint = address, TransportMode = HttpTransportMode.StreamableHttp },
                NullLoggerFactory.Instance));
            return new Server(app, client);
        }

        public async ValueTask DisposeAsync()
        {
            await Client.DisposeAsync();
            await _app.DisposeAsync();
        }
    }
}
