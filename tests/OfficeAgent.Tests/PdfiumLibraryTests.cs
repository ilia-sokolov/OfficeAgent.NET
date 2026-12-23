using System.Formats.Tar;
using System.IO.Compression;
using System.Net;
using System.Security.Cryptography;
using System.Xml.Linq;
using OfficeAgent.Abstractions;
using OfficeAgent.Mcp;
using Xunit;

namespace OfficeAgent.Tests;

/// <summary>
/// The PDFium the Local rendering backend needs: the install command refuses anything but the
/// pinned build, and a server without PDFium says how to get it.
/// </summary>
public sealed class PdfiumLibraryTests : IDisposable
{
    private readonly string _folder = Directory.CreateTempSubdirectory("officeagent-pdfium-").FullName;
    private readonly StringWriter _output = new();
    private readonly StringWriter _error = new();

    private string Target => Path.Combine(_folder, "win-x64", "pdfium.dll");

    public void Dispose() => Directory.Delete(_folder, recursive: true);

    [Fact]
    public async Task Install_writes_only_the_library_and_a_second_run_downloads_nothing()
    {
        var library = "the library"u8.ToArray();
        var archive = Archive(("LICENSE", "text"u8.ToArray()), ("bin/pdfium.dll", library));
        var server = new Downloads(archive);

        Assert.Equal(0, await Install(server, BuildOf(archive, library)));
        Assert.Equal(0, await Install(server, BuildOf(archive, library)));

        Assert.Equal(library, await File.ReadAllBytesAsync(Target));
        Assert.Equal(new[] { Target }, Directory.GetFiles(_folder, "*", SearchOption.AllDirectories));
        Assert.Equal(new[] { "https://github.com/bblanchon/pdfium-binaries/releases/download/chromium/8206/pdfium-test.tgz" }, server.Asked);
        Assert.Contains("already installed", _output.ToString());
    }

    [Fact]
    public async Task Install_replaces_a_copy_that_is_not_the_pinned_one()
    {
        var library = "the library"u8.ToArray();
        var archive = Archive(("bin/pdfium.dll", library));
        Directory.CreateDirectory(Path.GetDirectoryName(Target)!);
        await File.WriteAllTextAsync(Target, "something else");

        Assert.Equal(0, await Install(new Downloads(archive), BuildOf(archive, library)));
        Assert.Equal(library, await File.ReadAllBytesAsync(Target));
    }

    [Theory]
    [InlineData("archive")]
    [InlineData("library")]
    [InlineData("entry")]
    [InlineData("status")]
    public async Task Install_refuses_a_download_that_is_not_the_pinned_build(string wrong)
    {
        var library = "the library"u8.ToArray();
        var archive = Archive((wrong == "entry" ? "bin/other.dll" : "bin/pdfium.dll", library));
        var build = BuildOf(archive, library);
        if (wrong == "archive") build = build with { ArchiveSha256 = new string('0', 64) };
        if (wrong == "library") build = build with { LibrarySha256 = new string('0', 64) };

        Assert.Equal(1, await Install(new Downloads(wrong == "status" ? null : archive), build));

        Assert.Empty(Directory.GetFiles(_folder, "*", SearchOption.AllDirectories));
        Assert.Contains("PDFium was not installed.", _error.ToString());
        Assert.Contains("OfficeAgent:Rendering:PdfiumPath", _error.ToString());
        Assert.Contains(build.ArchiveSha256, _error.ToString());
    }

    [Fact]
    public async Task A_local_render_without_pdfium_names_the_command_and_does_not_start_libreoffice()
    {
        var inner = new CountingRenderer();

        var missing = await new LocalDocumentRenderer(inner, () => false).RenderAsync(Stream.Null, new RenderOptions());
        var present = await new LocalDocumentRenderer(inner, () => true).RenderAsync(Stream.Null, new RenderOptions());

        Assert.Equal(RenderFailureCodes.RendererUnavailable, missing.FailureCode);
        Assert.Contains("officeagent-mcp --install-pdfium", missing.Message);
        Assert.True(present.Succeeded);
        Assert.Equal(1, inner.Renders);
    }

    [Fact]
    public void A_pdfium_path_with_no_file_stops_the_server()
    {
        var error = Assert.Throws<InvalidOperationException>(() => OfficeAgentMcpServer.RendererFor(
            new OfficeAgentRenderingOptions { Backend = "Local", PdfiumPath = Path.Combine(_folder, "missing.dll") }));
        Assert.Contains("OfficeAgent:Rendering:PdfiumPath", error.Message);
    }

    /// <summary>
    /// One PDFium version across the packages, the pinned downloads, the image's notices and its
    /// backend report. A version bump has to update all of them, and the hashes with them.
    /// </summary>
    [Fact]
    public void Every_place_that_names_the_pdfium_version_agrees()
    {
        var root = RepositoryRoot();
        foreach (var project in new[] { "src/OfficeAgent.Rendering/OfficeAgent.Rendering.csproj", "src/OfficeAgent.Mcp/OfficeAgent.Mcp.csproj" })
        {
            var versions = XDocument.Load(Path.Combine(root, project)).Descendants("PackageReference")
                .Where(p => ((string)p.Attribute("Include")!).StartsWith("bblanchon.PDFium", StringComparison.Ordinal))
                .Select(p => (string)p.Attribute("Version")!).ToList();
            Assert.Equal(3, versions.Count);
            Assert.All(versions, version => Assert.Equal(PdfiumLibrary.Version, version));
        }
        Assert.Contains("PDFium " + PdfiumLibrary.Version + ",", File.ReadAllText(Path.Combine(root, "deploy/renderer/THIRD-PARTY-NOTICES.txt")));
        Assert.Contains("\"PDFium " + PdfiumLibrary.Version + "\"", File.ReadAllText(Path.Combine(root, "deploy/renderer/worker/PdfiumText.cs")));
        Assert.Equal(6, PdfiumLibrary.Builds.Count);
    }

    /// <summary>
    /// The pinned library hashes are the ones of the NuGet packages, whose content restore
    /// verifies against the lock file, so both ways of getting PDFium give the same library.
    /// </summary>
    [Fact]
    public void The_pinned_libraries_are_the_ones_in_the_nuget_packages()
    {
        foreach (var (platform, build) in PdfiumLibrary.Builds)
        {
            var library = Path.Combine(AppContext.BaseDirectory, "runtimes", platform, "native", build.FileName);
            Assert.True(File.Exists(library), library);
            Assert.Equal(build.LibrarySha256, Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(library))), ignoreCase: true);
        }
    }

    private async Task<int> Install(Downloads server, PdfiumLibrary.Build build)
    {
        using var http = new HttpClient(server, disposeHandler: false);
        return await PdfiumLibrary.InstallAsync(http, build, Target, _output, _error, CancellationToken.None);
    }

    private static PdfiumLibrary.Build BuildOf(byte[] archive, byte[] library) => new(
        "pdfium-test.tgz", Convert.ToHexString(SHA256.HashData(archive)), "bin/pdfium.dll", Convert.ToHexString(SHA256.HashData(library)));

    private static byte[] Archive(params (string Name, byte[] Content)[] files)
    {
        using var bytes = new MemoryStream();
        using (var gzip = new GZipStream(bytes, CompressionLevel.Fastest, leaveOpen: true))
        using (var tar = new TarWriter(gzip))
            foreach (var (name, content) in files)
                tar.WriteEntry(new PaxTarEntry(TarEntryType.RegularFile, name) { DataStream = new MemoryStream(content) });
        return bytes.ToArray();
    }

    private static string RepositoryRoot()
    {
        for (var folder = new DirectoryInfo(AppContext.BaseDirectory); folder is not null; folder = folder.Parent)
            if (File.Exists(Path.Combine(folder.FullName, "OfficeAgent.NET.sln"))) return folder.FullName;
        throw new InvalidOperationException("The repository root was not found.");
    }

    private sealed class Downloads(byte[]? archive) : HttpMessageHandler
    {
        public List<string> Asked { get; } = new();

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            Asked.Add(request.RequestUri!.ToString());
            return Task.FromResult(archive is null
                ? new HttpResponseMessage(HttpStatusCode.NotFound)
                : new HttpResponseMessage(HttpStatusCode.OK) { Content = new ByteArrayContent(archive) });
        }
    }

    private sealed class CountingRenderer : IDocumentRenderer
    {
        public int Renders { get; private set; }

        public Task<RenderResult> RenderAsync(Stream document, RenderOptions options, CancellationToken cancellationToken = default)
        {
            Renders++;
            return Task.FromResult(RenderResult.Success(Array.Empty<RenderedPage>()));
        }
    }
}
