using System.Text;
using System.Text.Json;
using Microsoft.AspNetCore.Builder;
using Microsoft.AspNetCore.Hosting.Server;
using Microsoft.AspNetCore.Hosting.Server.Features;
using Microsoft.AspNetCore.Http;
using Microsoft.Extensions.DependencyInjection;
using ModelContextProtocol.Client;
using ModelContextProtocol.Protocol;
using OfficeAgent.Mcp;
using OfficeAgent.Rendering;
using Xunit;

namespace OfficeAgent.Tests;

/// <summary>
/// The MCP server's rendering settings, and the render tools end to end over MCP against a
/// stand-in for the renderer service.
/// </summary>
public sealed class McpRenderingTests
{
    private const string Key = "0123456789abcdef0123456789abcdef";

    [Theory]
    [InlineData("", null)]
    [InlineData("None", null)]
    [InlineData("local", typeof(LibreOfficeDocumentRenderer))]
    [InlineData("Sandbox", typeof(SandboxedDocumentRenderer))]
    public void The_backend_setting_picks_the_renderer(string backend, Type? expected)
    {
        var renderer = OfficeAgentMcpServer.RendererFor(new OfficeAgentRenderingOptions { Backend = backend });
        Assert.Equal(expected, renderer?.GetType());
    }

    [Theory]
    [InlineData("Remote", "", Key, "Endpoint")]
    [InlineData("Remote", "https://renderer.internal/", "", "ApiKey")]
    [InlineData("Remote", "http://renderer.internal/", Key, "https")]
    [InlineData("Office", "", "", "None, Local, Sandbox or Remote")]
    public void A_backend_missing_what_it_needs_stops_the_server(string backend, string endpoint, string key, string expected)
    {
        var error = Assert.Throws<InvalidOperationException>(() => OfficeAgentMcpServer.RendererFor(
            new OfficeAgentRenderingOptions { Backend = backend, Endpoint = endpoint, ApiKey = key }));
        Assert.Contains(expected, error.Message);
    }

    [Fact]
    public void The_sandbox_defaults_to_the_image_of_this_release()
    {
        Assert.StartsWith("ghcr.io/ilia-sokolov/officeagent-renderer:", RendererImage.Default);
        Assert.DoesNotContain("+", RendererImage.Default);
    }

    [Fact]
    public async Task Render_document_returns_png_image_blocks_through_mcp()
    {
        await using var renderer = await FakeRendererService.StartAsync();
        var root = Directory.CreateTempSubdirectory("officeagent-mcp-render-").FullName;
        await File.WriteAllBytesAsync(Path.Combine(root, "contract.docx"), DocxFactory.Contract());
        var options = new OfficeAgentMcpOptions
        {
            ToolProfile = "Edit",
            Rendering = { Backend = "Remote", Endpoint = renderer.Address.ToString(), ApiKey = Key, MaximumPages = 2 }
        };
        options.FileSystemConnections.Add(new FileSystemConnectionOptions { ConnectionId = "documents", RootPath = root });
        try
        {
            await using var server = await ReviewAppTests.Server.StartAsync(options);
            var opened = await server.Client.CallToolAsync("open_document", new Dictionary<string, object?>
            {
                ["connectionId"] = "documents", ["source"] = "contract.docx"
            });
            var documentId = JsonDocument.Parse(opened.Content.OfType<TextContentBlock>().Single().Text)
                .RootElement.GetProperty("documentId").GetString();

            var rendered = await server.Client.CallToolAsync("render_document", new Dictionary<string, object?>
            {
                ["connectionId"] = "documents", ["documentId"] = documentId, ["pages"] = "2-4"
            });

            Assert.NotEqual(true, rendered.IsError);
            var summary = JsonDocument.Parse(rendered.Content.OfType<TextContentBlock>().Single().Text).RootElement;
            Assert.Equal(new[] { 2, 3 }, summary.GetProperty("pages").EnumerateArray().Select(p => p.GetInt32()));
            Assert.Equal(4, summary.GetProperty("documentPageCount").GetInt32());
            var images = rendered.Content.OfType<ImageContentBlock>().ToList();
            Assert.Equal(2, images.Count);
            Assert.All(images, image => Assert.Equal("image/png", image.MimeType));
            Assert.Equal("page 2", Encoding.UTF8.GetString(images[0].DecodedData.ToArray()));
            Assert.Equal("Bearer " + Key, renderer.LastAuthorization);
            Assert.Contains("\"firstPage\":2", renderer.LastHeader);
            Assert.Contains("\"lastPage\":3", renderer.LastHeader);
        }
        finally
        {
            Directory.Delete(root, recursive: true);
        }
    }

    /// <summary>Answers POST /render as the renderer image's --serve mode does.</summary>
    private sealed class FakeRendererService : IAsyncDisposable
    {
        private readonly WebApplication _app;

        private FakeRendererService(WebApplication app, Uri address)
        {
            _app = app;
            Address = address;
        }

        public Uri Address { get; }
        public string? LastAuthorization { get; private set; }
        public string LastHeader { get; private set; } = string.Empty;

        public static async Task<FakeRendererService> StartAsync()
        {
            var builder = WebApplication.CreateBuilder(new[] { "--urls", "http://127.0.0.1:0" });
            var app = builder.Build();
            FakeRendererService? service = null;
            app.MapPost("/render", async (HttpContext context) =>
            {
                using var body = new MemoryStream();
                await context.Request.Body.CopyToAsync(body);
                var bytes = body.ToArray();
                var header = Encoding.UTF8.GetString(bytes, 0, Array.IndexOf(bytes, (byte)'\n'));
                service!.LastAuthorization = context.Request.Headers.Authorization.ToString();
                service.LastHeader = header;
                using var request = JsonDocument.Parse(header);
                var first = request.RootElement.GetProperty("firstPage").GetInt32();
                var last = request.RootElement.GetProperty("lastPage").GetInt32();
                return Results.Json(new
                {
                    succeeded = true,
                    pages = Enumerable.Range(first, last - first + 1).Select(n => Encoding.UTF8.GetBytes($"page {n}")).ToArray(),
                    documentPageCount = 4
                });
            });
            await app.StartAsync();
            var address = new Uri(app.Services.GetRequiredService<IServer>()
                .Features.Get<IServerAddressesFeature>()!.Addresses.Single() + "/");
            service = new FakeRendererService(app, address);
            return service;
        }

        public async ValueTask DisposeAsync() => await _app.DisposeAsync();
    }
}
