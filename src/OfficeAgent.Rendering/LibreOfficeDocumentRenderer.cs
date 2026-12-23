using System.Diagnostics;
using OfficeAgent.Abstractions;

namespace OfficeAgent.Rendering;

/// <summary>Configuration for the isolated LibreOffice and PDF-to-PNG processes.</summary>
public sealed class LibreOfficeRendererOptions
{
    /// <summary>Gets or sets the LibreOffice command. Defaults to <c>soffice</c>.</summary>
    public string LibreOfficeExecutable { get; set; } = "soffice";

    /// <summary>Gets arguments inserted before LibreOffice's standard arguments.</summary>
    public IList<string> LibreOfficePrefixArguments { get; set; } = new List<string>();

    /// <summary>Gets or sets the Poppler PDF rasterizer command. Defaults to <c>pdftoppm</c>.</summary>
    public string PdfToPpmExecutable { get; set; } = "pdftoppm";

    /// <summary>Gets arguments inserted before the rasterizer's standard arguments.</summary>
    public IList<string> PdfToPpmPrefixArguments { get; set; } = new List<string>();

    /// <summary>
    /// Gets or sets what turns LibreOffice's PDF into page images. Defaults to
    /// <see cref="PdfRasterizer.Pdftoppm"/>, the 1.4 behaviour.
    /// </summary>
    public PdfRasterizer Rasterizer { get; set; } = PdfRasterizer.Pdftoppm;
}

/// <summary>What turns the PDF LibreOffice writes into page images.</summary>
public enum PdfRasterizer
{
    /// <summary>
    /// Poppler's <c>pdftoppm</c>, run as a child process with
    /// <see cref="LibreOfficeRendererOptions.PdfToPpmExecutable"/>. Poppler is GPL licensed and
    /// must be installed separately.
    /// </summary>
    Pdftoppm,

    /// <summary>
    /// PDFium (BSD and Apache 2.0 licensed), which ships with this package for Windows, Linux
    /// and macOS on x64 and arm64 and runs in the calling process. Nothing else to install
    /// besides LibreOffice. PDFium is built without its JavaScript engine. The PDF is
    /// LibreOffice's output, but it can carry images and graphics taken from the document; to
    /// keep every byte of an untrusted document out of the calling process, render in the
    /// sandbox image instead.
    /// </summary>
    Pdfium
}

/// <summary>
/// Renders Word, PowerPoint, and Excel packages to PNG pages using two child processes:
/// LibreOffice creates a PDF and Poppler's <c>pdftoppm</c> rasterizes it. No renderer code
/// or document content runs inside OfficeAgent.Core.
/// </summary>
public sealed class LibreOfficeDocumentRenderer : IDocumentRenderer
{
    private static readonly HashSet<string> Extensions = new(StringComparer.OrdinalIgnoreCase)
    {
        ".docx", ".pptx", ".xlsx"
    };

    private readonly LibreOfficeRendererOptions _renderer;

    /// <summary>Creates a renderer with the supplied executable locations.</summary>
    public LibreOfficeDocumentRenderer(LibreOfficeRendererOptions? options = null) =>
        _renderer = options ?? new LibreOfficeRendererOptions();

    /// <inheritdoc />
    public async Task<RenderResult> RenderAsync(
        Stream document,
        RenderOptions options,
        CancellationToken cancellationToken = default)
    {
        if (document is null) throw new ArgumentNullException(nameof(document));
        if (options is null) throw new ArgumentNullException(nameof(options));
        var invalid = Validate(options);
        if (invalid is not null) return Failure(RenderFailureCodes.InvalidRenderOptions, invalid);

        var root = Path.Combine(Path.GetTempPath(), "officeagent-render-" + Guid.NewGuid().ToString("N"));
        var inputDirectory = Path.Combine(root, "input");
        var outputDirectory = Path.Combine(root, "output");
        var profileDirectory = Path.Combine(root, "profile");
        Directory.CreateDirectory(inputDirectory);
        Directory.CreateDirectory(outputDirectory);
        Directory.CreateDirectory(profileDirectory);

        try
        {
            var fileName = Path.GetFileName(options.FileName);
            var inputPath = Path.Combine(inputDirectory, fileName);
            var copied = await CopyBoundedAsync(
                document, inputPath, options.MaximumInputBytes, cancellationToken).ConfigureAwait(false);
            if (!copied) return Failure(RenderFailureCodes.InputLimitExceeded, "The document exceeded the configured input-size limit.");
            // LibreOffice picks an import filter from the content, not the name, so a .docx
            // name alone would hand attacker bytes to any of its parsers: plain text, RTF, ODF
            // with macros. Only the package the caller declared is rendered.
            if (NotDeclaredPackage(inputPath, Path.GetExtension(fileName)) is { } refusal)
                return Failure(RenderFailureCodes.RendererFailed, refusal);

            var clock = Stopwatch.StartNew();
            var convertArguments = _renderer.LibreOfficePrefixArguments.Concat(new[]
            {
                "--headless", "--nologo", "--nodefault", "--nofirststartwizard",
                "-env:UserInstallation=" + new Uri(profileDirectory + Path.DirectorySeparatorChar).AbsoluteUri,
                "--convert-to", "pdf", "--outdir", outputDirectory, inputPath
            });
            var converted = await RunBoundedAsync(
                _renderer.LibreOfficeExecutable, convertArguments, root, outputDirectory,
                options, clock, countPages: false, cancellationToken).ConfigureAwait(false);
            if (converted is not null) return converted;

            var pdfPath = Directory.EnumerateFiles(outputDirectory, "*.pdf", SearchOption.TopDirectoryOnly)
                .SingleOrDefault();
            if (pdfPath is null)
                return Failure(RenderFailureCodes.RendererOutputMissing, "LibreOffice completed without producing a PDF.");

            if (_renderer.Rasterizer == PdfRasterizer.Pdfium)
                return await RasterizeWithPdfiumAsync(pdfPath, options, clock, cancellationToken).ConfigureAwait(false);

            var pagePrefix = Path.Combine(outputDirectory, "page");
            var range = new List<string> { "-f", options.FirstPage.ToString(System.Globalization.CultureInfo.InvariantCulture) };
            if (options.LastPage is { } lastPage)
                range.AddRange(new[] { "-l", lastPage.ToString(System.Globalization.CultureInfo.InvariantCulture) });
            var rasterArguments = _renderer.PdfToPpmPrefixArguments.Concat(new[]
            {
                "-png", "-r", options.Dpi.ToString(System.Globalization.CultureInfo.InvariantCulture)
            }).Concat(range).Concat(new[] { pdfPath, pagePrefix });
            var rasterized = await RunBoundedAsync(
                _renderer.PdfToPpmExecutable, rasterArguments, root, outputDirectory,
                options, clock, countPages: true, cancellationToken).ConfigureAwait(false);
            if (rasterized is not null) return rasterized;

            var pageFiles = PageFiles(outputDirectory).ToArray();
            if (pageFiles.Length == 0)
                return Failure(RenderFailureCodes.RendererOutputMissing, "The rasterizer completed without producing page images.");
            if (pageFiles.Length > options.MaximumPages)
                return Failure(RenderFailureCodes.PageLimitExceeded, "Rendering exceeded the configured page-count limit.");

            var pages = new List<RenderedPage>(pageFiles.Length);
            long outputBytes = 0;
            for (var index = 0; index < pageFiles.Length; index++)
            {
                var bytes = await File.ReadAllBytesAsync(pageFiles[index], cancellationToken).ConfigureAwait(false);
                outputBytes += bytes.Length;
                if (outputBytes > options.MaximumOutputBytes)
                    return Failure(RenderFailureCodes.OutputLimitExceeded, "Rendering exceeded the configured output-size limit.");
                pages.Add(new RenderedPage { PageNumber = options.FirstPage + index, Content = bytes });
            }

            return RenderResult.Success(pages);
        }
        finally
        {
            try { Directory.Delete(root, recursive: true); }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
    }

    private static readonly Dictionary<string, string> MainContentTypes = new(StringComparer.OrdinalIgnoreCase)
    {
        [".docx"] = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
        [".pptx"] = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
        [".xlsx"] = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    };

    /// <summary>
    /// Why the file is not the macro-free OOXML package its extension declares, or null when
    /// it is. Checks the package's own content-type declaration rather than trusting the name.
    /// </summary>
    private static string? NotDeclaredPackage(string path, string extension)
    {
        var refusal = $"The document is not a valid {extension.ToLowerInvariant()} package.";
        try
        {
            using var zip = System.IO.Compression.ZipFile.OpenRead(path);
            var types = zip.GetEntry("[Content_Types].xml");
            if (types is null) return refusal;
            System.Xml.Linq.XDocument declaration;
            using (var stream = types.Open())
                declaration = System.Xml.Linq.XDocument.Load(stream);
            var contentTypes = declaration.Descendants()
                .Select(element => (string?)element.Attribute("ContentType"))
                .Where(value => value is not null)
                .ToList();
            if (!contentTypes.Contains(MainContentTypes[extension], StringComparer.OrdinalIgnoreCase))
                return refusal;
            // A macro-enabled main part or a VBA project is refused even under the right name.
            if (contentTypes.Any(value => value!.Contains("macroEnabled", StringComparison.OrdinalIgnoreCase) ||
                                          value.Contains("vbaProject", StringComparison.OrdinalIgnoreCase)) ||
                zip.Entries.Any(entry => entry.FullName.EndsWith("vbaProject.bin", StringComparison.OrdinalIgnoreCase)))
                return $"The document carries macros; a {extension.ToLowerInvariant()} package is rendered only without them.";
            return null;
        }
        catch (Exception ex) when (ex is InvalidDataException or System.Xml.XmlException or IOException)
        {
            return refusal;
        }
    }

    private static string? Validate(RenderOptions options)
    {
        var fileName = Path.GetFileName(options.FileName);
        if (string.IsNullOrWhiteSpace(fileName) || !Extensions.Contains(Path.GetExtension(fileName)))
            return "FileName must end in .docx, .pptx, or .xlsx.";
        if (options.Dpi is < 36 or > 600) return "Dpi must be between 36 and 600.";
        if (options.Timeout <= TimeSpan.Zero) return "Timeout must be positive.";
        if (options.FirstPage < 1) return "FirstPage must be 1 or more.";
        if (options.LastPage is { } last && last < options.FirstPage) return "LastPage must not come before FirstPage.";
        if (options.MaximumWorkingSetBytes <= 0 || options.MaximumPages <= 0 ||
            options.MaximumOutputBytes <= 0 || options.MaximumInputBytes <= 0)
            return "All renderer limits must be positive.";
        return null;
    }

    private static async Task<RenderResult> RasterizeWithPdfiumAsync(
        string pdfPath,
        RenderOptions options,
        Stopwatch clock,
        CancellationToken cancellationToken)
    {
        var remaining = options.Timeout - clock.Elapsed;
        if (remaining <= TimeSpan.Zero)
            return Failure(RenderFailureCodes.RenderTimeout, "Rendering exceeded the configured time limit.");
        var pdf = await File.ReadAllBytesAsync(pdfPath, cancellationToken).ConfigureAwait(false);
        using var deadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        deadline.CancelAfter(remaining);
        try
        {
            return await Task.Run(() => PdfiumRasterizer.Rasterize(pdf, options, deadline.Token), CancellationToken.None)
                .ConfigureAwait(false);
        }
        catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
        {
            return Failure(RenderFailureCodes.RenderTimeout, "Rendering exceeded the configured time limit.");
        }
        catch (DllNotFoundException)
        {
            return Failure(RenderFailureCodes.RendererUnavailable, "PDFium is not available for this platform.");
        }
    }

    private static async Task<bool> CopyBoundedAsync(
        Stream source,
        string destination,
        long maximumBytes,
        CancellationToken cancellationToken)
    {
        await using var output = new FileStream(
            destination, FileMode.CreateNew, FileAccess.Write, FileShare.None, 81920, useAsync: true);
        var buffer = new byte[81920];
        long total = 0;
        while (true)
        {
            var read = await source.ReadAsync(buffer.AsMemory(), cancellationToken).ConfigureAwait(false);
            if (read == 0) return true;
            total += read;
            if (total > maximumBytes) return false;
            await output.WriteAsync(buffer.AsMemory(0, read), cancellationToken).ConfigureAwait(false);
        }
    }

    private static async Task<RenderResult?> RunBoundedAsync(
        string executable,
        IEnumerable<string> arguments,
        string workingDirectory,
        string outputDirectory,
        RenderOptions options,
        Stopwatch clock,
        bool countPages,
        CancellationToken cancellationToken)
    {
        using var process = new Process
        {
            StartInfo = new ProcessStartInfo
            {
                FileName = executable,
                WorkingDirectory = workingDirectory,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            }
        };
        foreach (var argument in arguments) process.StartInfo.ArgumentList.Add(argument);

        try
        {
            if (!process.Start())
                return Failure(RenderFailureCodes.RendererUnavailable, "The renderer process could not be started.");
        }
        catch (Exception ex) when (ex is System.ComponentModel.Win32Exception or FileNotFoundException)
        {
            return Failure(RenderFailureCodes.RendererUnavailable, "A configured renderer executable was not found.");
        }

        using var drainDeadline = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        var remaining = options.Timeout - clock.Elapsed;
        if (remaining <= TimeSpan.Zero) drainDeadline.Cancel(); else drainDeadline.CancelAfter(remaining);
        var stdout = DrainAsync(process.StandardOutput, drainDeadline.Token);
        var stderr = DrainAsync(process.StandardError, drainDeadline.Token);
        try
        {
            while (!process.HasExited)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (clock.Elapsed > options.Timeout)
                    return await StopAndDrainAsync(
                        process, stdout, stderr, drainDeadline, RenderFailureCodes.RenderTimeout,
                        "Rendering exceeded the configured time limit.").ConfigureAwait(false);
                process.Refresh();
                if (process.HasExited) break;
                long workingSet;
                try { workingSet = process.WorkingSet64; }
                catch (InvalidOperationException) { break; }
                if (workingSet > options.MaximumWorkingSetBytes)
                    return await StopAndDrainAsync(
                        process, stdout, stderr, drainDeadline, RenderFailureCodes.MemoryLimitExceeded,
                        "A renderer process exceeded the configured memory limit.").ConfigureAwait(false);
                if (OutputBytes(outputDirectory) > options.MaximumOutputBytes)
                    return await StopAndDrainAsync(
                        process, stdout, stderr, drainDeadline, RenderFailureCodes.OutputLimitExceeded,
                        "Rendering exceeded the configured output-size limit.").ConfigureAwait(false);
                if (countPages && PageFiles(outputDirectory).Take(options.MaximumPages + 1).Count() > options.MaximumPages)
                    return await StopAndDrainAsync(
                        process, stdout, stderr, drainDeadline, RenderFailureCodes.PageLimitExceeded,
                        "Rendering exceeded the configured page-count limit.").ConfigureAwait(false);
                await Task.Delay(50, cancellationToken).ConfigureAwait(false);
            }
            await process.WaitForExitAsync(cancellationToken).ConfigureAwait(false);
            try { await Task.WhenAll(stdout, stderr).ConfigureAwait(false); }
            catch (OperationCanceledException) when (!cancellationToken.IsCancellationRequested)
            {
                return Failure(RenderFailureCodes.RenderTimeout, "Rendering exceeded the configured time limit.");
            }
        }
        catch (OperationCanceledException)
        {
            Kill(process);
            drainDeadline.Cancel();
            await ObserveDrainAsync(stdout, stderr).ConfigureAwait(false);
            throw;
        }

        if (process.ExitCode != 0)
            return Failure(RenderFailureCodes.RendererFailed, "A renderer process exited unsuccessfully.");
        if (clock.Elapsed > options.Timeout)
            return Failure(RenderFailureCodes.RenderTimeout, "Rendering exceeded the configured time limit.");
        if (OutputBytes(outputDirectory) > options.MaximumOutputBytes)
            return Failure(RenderFailureCodes.OutputLimitExceeded, "Rendering exceeded the configured output-size limit.");
        if (countPages && PageFiles(outputDirectory).Take(options.MaximumPages + 1).Count() > options.MaximumPages)
            return Failure(RenderFailureCodes.PageLimitExceeded, "Rendering exceeded the configured page-count limit.");
        return null;
    }

    private static async Task<RenderResult> StopAndDrainAsync(
        Process process,
        Task stdout,
        Task stderr,
        CancellationTokenSource drainDeadline,
        string code,
        string message)
    {
        Kill(process);
        drainDeadline.Cancel();
        try { await process.WaitForExitAsync().ConfigureAwait(false); }
        catch (InvalidOperationException) { }
        await ObserveDrainAsync(stdout, stderr).ConfigureAwait(false);
        return Failure(code, message);
    }

    private static async Task DrainAsync(StreamReader reader, CancellationToken cancellationToken)
    {
        var buffer = new char[4096];
        while (await reader.ReadAsync(buffer.AsMemory(), cancellationToken).ConfigureAwait(false) > 0)
        {
            // Drain without retaining process output; it can contain sensitive paths.
        }
    }

    private static async Task ObserveDrainAsync(Task stdout, Task stderr)
    {
        try { await Task.WhenAll(stdout, stderr).ConfigureAwait(false); }
        catch (OperationCanceledException) { }
        catch (IOException) { }
        catch (ObjectDisposedException) { }
    }

    private static void Kill(Process process)
    {
        try { if (!process.HasExited) process.Kill(entireProcessTree: true); }
        catch (InvalidOperationException) { }
        catch (System.ComponentModel.Win32Exception) { }
    }

    private static long OutputBytes(string directory)
    {
        var total = 0L;
        foreach (var path in Directory.EnumerateFiles(directory))
        {
            // LibreOffice deletes its own temporary and lock files while this looks, so a file
            // can be gone between being listed and being measured. It then takes no space.
            try { total += new FileInfo(path).Length; }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }
        return total;
    }

    private static IEnumerable<string> PageFiles(string directory) =>
        Directory.EnumerateFiles(directory, "page-*.png", SearchOption.TopDirectoryOnly)
            .OrderBy(path => PageNumber(path));

    private static int PageNumber(string path)
    {
        var name = Path.GetFileNameWithoutExtension(path);
        return int.TryParse(name.Substring(name.LastIndexOf('-') + 1), out var number)
            ? number
            : int.MaxValue;
    }

    private static RenderResult Failure(string code, string message) =>
        RenderResult.Failure(code, message);
}
