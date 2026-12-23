using System.Formats.Tar;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using OfficeAgent.Abstractions;
using OfficeAgent.Rendering;

namespace OfficeAgent.Mcp;

/// <summary>
/// The PDFium that <c>OfficeAgent:Rendering:Backend=Local</c> uses. The server does not carry it:
/// the operator runs <c>officeagent-mcp --install-pdfium</c>, which downloads one pinned build and
/// refuses anything whose SHA-256 differs, or names a copy in
/// <c>OfficeAgent:Rendering:PdfiumPath</c>. The server never downloads it by itself.
/// </summary>
internal static class PdfiumLibrary
{
    internal const string InstallOption = "--install-pdfium";

    /// <summary>The version of the PDFium packages OfficeAgent.Rendering references.</summary>
    internal const string Version = "161.0.8206";

    private const string ReleaseUrl = "https://github.com/bblanchon/pdfium-binaries/releases/download/chromium/8206/";
    private const long MaximumArchiveBytes = 32L * 1024 * 1024;
    private const long MaximumLibraryBytes = 64L * 1024 * 1024;

    /// <summary>One platform's archive in the PDFium release, and the library inside it.</summary>
    internal sealed record Build(string Archive, string ArchiveSha256, string Entry, string LibrarySha256)
    {
        internal string FileName => Path.GetFileName(Entry);
    }

    // The libraries are byte for byte the ones in the bblanchon.PDFium NuGet packages.
    internal static readonly IReadOnlyDictionary<string, Build> Builds = new Dictionary<string, Build>(StringComparer.Ordinal)
    {
        ["win-x64"] = new("pdfium-win-x64.tgz", "6b24b1d1247e2471ef90042546ec8500bffc3d6948b03c367bc148e87dd45489",
            "bin/pdfium.dll", "6cf559f7cfc9b780802a2416494b3b3043f67be8e09b08037a3b35e6a7002f8b"),
        ["win-arm64"] = new("pdfium-win-arm64.tgz", "3cc5480ae11832940b54d974b7f1030fb42503361ae8d9ffd235673d3c6cf93d",
            "bin/pdfium.dll", "66e7b4887dcb934286fc559c12c87bc8fb59afc48a3eb5db6a1bad44be48939e"),
        ["linux-x64"] = new("pdfium-linux-x64.tgz", "d9a0530e58ba813240eb699ad47c1c699e4dd6f967941b4a76ca1e9e61f38d89",
            "lib/libpdfium.so", "155894819b97509b65f52d3577e6bd765dd3126b40540243e8ae2c3c5555f08d"),
        ["linux-arm64"] = new("pdfium-linux-arm64.tgz", "f45c3e58b3d1a478533ac19fd8a508e19c6bb847a98de6b320c0e51b14628971",
            "lib/libpdfium.so", "6399757af9b335e39d5b8ca366535b99313916af12ef86dc0a376ad5536916d8"),
        ["osx-x64"] = new("pdfium-mac-x64.tgz", "db2e919b147fb3135ee7a8c4ee6266facf0639c29c15f4b057b13d57a0101122",
            "lib/libpdfium.dylib", "6c4bc7ab5d0fff37c861e1088c22ed61a74f2c4ac6d290ce78789c4a26bc24f5"),
        ["osx-arm64"] = new("pdfium-mac-arm64.tgz", "ff8b91a67548f723170700a4b6ca68d4facf40c12996b503f33b7a8b440fbc45",
            "lib/libpdfium.dylib", "ab4c61ce931c799d9c53e88ab950c5f324f731a89abb6f65aa38493c56e54447"),
    };

    internal const string MissingMessage =
        "PDFium, which the Local rendering backend needs, is not installed. Run 'officeagent-mcp " + InstallOption +
        "' on the machine that runs the server, or set OfficeAgent:Rendering:PdfiumPath to a PDFium library.";

    private static readonly Assembly RenderingAssembly = typeof(LibreOfficeDocumentRenderer).Assembly;
    private static readonly object Gate = new();
    private static bool _resolving;
    private static string _configuredPath = string.Empty;
    private static IntPtr _handle;

    /// <summary>The platform this process runs on, or <see langword="null"/> when no pinned build runs on it.</summary>
    internal static string? CurrentPlatform()
    {
        // The builds are for glibc; Alpine and other musl systems need PdfiumPath.
        var runtime = RuntimeInformation.RuntimeIdentifier;
        if (runtime.Contains("musl", StringComparison.OrdinalIgnoreCase) || runtime.StartsWith("alpine", StringComparison.OrdinalIgnoreCase))
            return null;
        var system = OperatingSystem.IsWindows() ? "win" : OperatingSystem.IsMacOS() ? "osx" : OperatingSystem.IsLinux() ? "linux" : null;
        var platform = system + "-" + RuntimeInformation.ProcessArchitecture.ToString().ToLowerInvariant();
        return Builds.ContainsKey(platform) ? platform : null;
    }

    /// <summary>The user's folder the installed library lives in, or <see langword="null"/> when the user has none.</summary>
    internal static string? InstallFolder()
    {
        var root = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData, Environment.SpecialFolderOption.DoNotVerify);
        return string.IsNullOrEmpty(root) ? null : Path.Combine(root, "OfficeAgent", "pdfium", Version);
    }

    internal static string InstalledFile(string folder, string platform) =>
        Path.Combine(folder, platform, Builds[platform].FileName);

    /// <summary>
    /// Makes the rendering package load PDFium from <paramref name="configuredPath"/>, or else the
    /// installed copy, or else wherever .NET finds it.
    /// </summary>
    internal static void Use(string? configuredPath)
    {
        var path = configuredPath?.Trim() ?? string.Empty;
        if (path.Length > 0 && !File.Exists(path))
            throw new InvalidOperationException($"OfficeAgent:Rendering:PdfiumPath is '{path}', and there is no file there.");
        lock (Gate)
        {
            _configuredPath = path;
            if (_resolving) return;
            NativeLibrary.SetDllImportResolver(RenderingAssembly, (name, _, _) => name == "pdfium" ? Load() : IntPtr.Zero);
            _resolving = true;
        }
    }

    /// <summary>Whether a render can load PDFium. A copy installed while the server runs is found.</summary>
    internal static bool IsAvailable() =>
        Load() != IntPtr.Zero || NativeLibrary.TryLoad("pdfium", RenderingAssembly, null, out _);

    private static IntPtr Load()
    {
        lock (Gate)
        {
            if (_handle != IntPtr.Zero) return _handle;
            if (_configuredPath.Length > 0)
                return NativeLibrary.TryLoad(Path.GetFullPath(_configuredPath), out _handle) ? _handle : IntPtr.Zero;
            if (CurrentPlatform() is not { } platform || InstallFolder() is not { } folder) return IntPtr.Zero;
            var installed = InstalledFile(folder, platform);
            // Checked again here, so a file replaced after the install is not loaded.
            return Matches(installed, Builds[platform].LibrarySha256) && NativeLibrary.TryLoad(installed, out _handle)
                ? _handle
                : IntPtr.Zero;
        }
    }

    /// <summary>Runs <c>officeagent-mcp --install-pdfium</c>; returns the process exit code.</summary>
    internal static async Task<int> InstallAsync(TextWriter output, TextWriter error, CancellationToken cancellationToken = default)
    {
        if (CurrentPlatform() is not { } platform)
        {
            await error.WriteLineAsync($"There is no pinned PDFium build for {RuntimeInformation.RuntimeIdentifier}. " +
                "Set OfficeAgent:Rendering:PdfiumPath to a PDFium library built for it, or use the Sandbox or Remote rendering backend.");
            return 1;
        }
        if (InstallFolder() is not { } folder)
        {
            await error.WriteLineAsync("This user has no local application data folder to install PDFium in. " +
                "Set OfficeAgent:Rendering:PdfiumPath to a PDFium library instead.");
            return 1;
        }
        using var http = new HttpClient { Timeout = TimeSpan.FromMinutes(5) };
        return await InstallAsync(http, Builds[platform], InstalledFile(folder, platform), output, error, cancellationToken);
    }

    internal static async Task<int> InstallAsync(
        HttpClient http, Build build, string target, TextWriter output, TextWriter error, CancellationToken cancellationToken)
    {
        if (Matches(target, build.LibrarySha256))
        {
            await output.WriteLineAsync($"PDFium {Version} is already installed: {target}");
            return 0;
        }
        var url = ReleaseUrl + build.Archive;
        var partial = target + "." + Guid.NewGuid().ToString("N") + ".partial";
        try
        {
            await output.WriteLineAsync($"Downloading PDFium {Version} from {url}");
            var archive = await DownloadAsync(http, url, cancellationToken);
            if (!SameHash(SHA256.HashData(archive), build.ArchiveSha256))
                throw new InvalidDataException("The download does not have the SHA-256 this release expects, so nothing was installed.");
            var library = Extract(archive, build.Entry);
            if (!SameHash(SHA256.HashData(library), build.LibrarySha256))
                throw new InvalidDataException("The library in the download does not have the SHA-256 this release expects, so nothing was installed.");

            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            await File.WriteAllBytesAsync(partial, library, cancellationToken);
            File.Move(partial, target, overwrite: true);
            await output.WriteLineAsync($"Installed {target}");
            await output.WriteLineAsync("PDFium is BSD and Apache 2.0 licensed; its licences are in the archive above.");
            return 0;
        }
        catch (Exception problem) when (problem is HttpRequestException or IOException or InvalidDataException
            or UnauthorizedAccessException or OperationCanceledException)
        {
            // The outer message of a TLS failure only says to look at the inner one.
            var cause = problem.GetBaseException().Message;
            await error.WriteLineAsync("PDFium was not installed. " + problem.Message + (cause == problem.Message ? "" : " " + cause));
            await error.WriteLineAsync($"To install it by hand, download {url} (SHA-256 {build.ArchiveSha256}), extract " +
                $"{build.Entry}, and set OfficeAgent:Rendering:PdfiumPath to that file.");
            return 1;
        }
        finally
        {
            try { File.Delete(partial); }
            catch (Exception problem) when (problem is IOException or UnauthorizedAccessException) { }
        }
    }

    private static async Task<byte[]> DownloadAsync(HttpClient http, string url, CancellationToken cancellationToken)
    {
        using var response = await http.GetAsync(url, HttpCompletionOption.ResponseHeadersRead, cancellationToken);
        response.EnsureSuccessStatusCode();
        await using var body = await response.Content.ReadAsStreamAsync(cancellationToken);
        return await ReadBoundedAsync(body, MaximumArchiveBytes, cancellationToken);
    }

    private static async Task<byte[]> ReadBoundedAsync(Stream source, long limit, CancellationToken cancellationToken)
    {
        using var content = new MemoryStream();
        var buffer = new byte[81920];
        int read;
        while ((read = await source.ReadAsync(buffer, cancellationToken)) > 0)
        {
            if (content.Length + read > limit) throw new InvalidDataException("The download is larger than PDFium should be.");
            content.Write(buffer, 0, read);
        }
        return content.ToArray();
    }

    /// <summary>Reads one file out of the archive. Nothing else in it is written anywhere.</summary>
    private static byte[] Extract(byte[] archive, string name)
    {
        using var gzip = new GZipStream(new MemoryStream(archive), CompressionMode.Decompress);
        using var tar = new TarReader(gzip);
        while (tar.GetNextEntry() is { } entry)
        {
            if (entry.EntryType is not (TarEntryType.RegularFile or TarEntryType.V7RegularFile) || entry.DataStream is null) continue;
            if ((entry.Name.StartsWith("./", StringComparison.Ordinal) ? entry.Name[2..] : entry.Name) != name) continue;
            if (entry.Length > MaximumLibraryBytes) break;
            using var content = new MemoryStream();
            entry.DataStream.CopyTo(content);
            return content.ToArray();
        }
        throw new InvalidDataException($"The download has no {name}.");
    }

    private static bool Matches(string path, string sha256)
    {
        try
        {
            using var file = File.OpenRead(path);
            return SameHash(SHA256.HashData(file), sha256);
        }
        catch (Exception problem) when (problem is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    private static bool SameHash(byte[] actual, string expected) =>
        Convert.ToHexString(actual).Equals(expected, StringComparison.OrdinalIgnoreCase);
}

/// <summary>
/// The <c>Local</c> rendering backend: LibreOffice and an installed PDFium. Without PDFium it says
/// how to install it, before LibreOffice runs.
/// </summary>
internal sealed class LocalDocumentRenderer : IDocumentRenderer
{
    private readonly IDocumentRenderer _renderer;
    private readonly Func<bool> _pdfiumAvailable;

    internal LocalDocumentRenderer(IDocumentRenderer renderer, Func<bool>? pdfiumAvailable = null)
    {
        _renderer = renderer;
        _pdfiumAvailable = pdfiumAvailable ?? PdfiumLibrary.IsAvailable;
    }

    /// <inheritdoc />
    public Task<RenderResult> RenderAsync(Stream document, RenderOptions options, CancellationToken cancellationToken = default) =>
        _pdfiumAvailable()
            ? _renderer.RenderAsync(document, options, cancellationToken)
            : Task.FromResult(RenderResult.Failure(RenderFailureCodes.RendererUnavailable, PdfiumLibrary.MissingMessage));
}
