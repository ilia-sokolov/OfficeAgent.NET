namespace OfficeAgent.RenderWorker;

/// <summary>Marker used to locate this deterministic renderer test process.</summary>
public sealed class RenderWorkerMarker;

internal static class Program
{
    public static async Task<int> Main(string[] args)
    {
        var holdPipe = Value(args, "--hold-pipe-ms=");
        if (holdPipe > 0)
        {
            await Task.Delay(holdPipe).ConfigureAwait(false);
            return 0;
        }
        if (args.Contains("--spawn-child-holding-pipe", StringComparer.Ordinal))
        {
            var child = new System.Diagnostics.ProcessStartInfo("dotnet") { UseShellExecute = false, CreateNoWindow = true };
            child.ArgumentList.Add(typeof(RenderWorkerMarker).Assembly.Location);
            child.ArgumentList.Add("--hold-pipe-ms=5000");
            System.Diagnostics.Process.Start(child);
        }

        var delay = Value(args, "--delay-ms=");
        if (delay > 0) await Task.Delay(delay).ConfigureAwait(false);

        var allocation = Value(args, "--allocate-mb=");
        byte[]? memory = null;
        if (allocation > 0)
        {
            memory = new byte[allocation * 1024 * 1024];

            var hold = Value(args, "--allocate-hold-ms=");
            if (hold <= 0) hold = 30_000;
            var holding = System.Diagnostics.Stopwatch.StartNew();
            do
            {
                for (var index = 0; index < memory.Length; index += 4096) memory[index] = 1;
                await Task.Delay(25).ConfigureAwait(false);
            }
            while (holding.ElapsedMilliseconds < hold);
        }

        var convert = Array.IndexOf(args, "--convert-to");
        if (convert >= 0)
        {
            var output = args[Array.IndexOf(args, "--outdir") + 1];
            var input = args[^1];
            var pdfPages = Value(args, "--pdf-pages=");
            var churn = Value(args, "--churn-temporary-files-ms=");
            if (churn > 0)
            {
                // LibreOffice writes lu*.tmp and .~lock.*# files beside its output and deletes them.
                var churning = System.Diagnostics.Stopwatch.StartNew();
                while (churning.ElapsedMilliseconds < churn)
                {
                    var temporary = Enumerable.Range(0, 40).Select(i => Path.Combine(output, $"lu{i}.tmp")).ToArray();
                    foreach (var path in temporary) File.WriteAllBytes(path, new byte[16]);
                    foreach (var path in temporary) Remove(path);
                }
            }
            await File.WriteAllBytesAsync(
                Path.Combine(output, Path.GetFileNameWithoutExtension(input) + ".pdf"),
                pdfPages > 0 ? Pdf(pdfPages) : new byte[] { 0x25, 0x50, 0x44, 0x46 }).ConfigureAwait(false);
            GC.KeepAlive(memory);
            return 0;
        }

        var pages = Math.Max(1, Value(args, "--pages="));
        var prefix = args[^1];
        for (var page = 1; page <= pages; page++)
        {
            await File.WriteAllBytesAsync(
                $"{prefix}-{page}.png",
                Enumerable.Repeat((byte)page, 64).ToArray()).ConfigureAwait(false);
        }
        GC.KeepAlive(memory);
        return 0;
    }

    private static void Remove(string path)
    {
        try { File.Delete(path); }
        catch (IOException) { }
        catch (UnauthorizedAccessException) { }
    }

    /// <summary>A valid PDF of US Letter pages, each with a black square in its top left corner.</summary>
    private static byte[] Pdf(int pages)
    {
        var objects = new List<string>
        {
            "<< /Type /Catalog /Pages 2 0 R >>",
            "<< /Type /Pages /Kids [" + string.Join(" ", Enumerable.Range(0, pages).Select(i => $"{3 + i * 2} 0 R")) + $"] /Count {pages} >>"
        };
        const string content = "0 0 0 rg 72 648 72 72 re f";
        for (var page = 0; page < pages; page++)
        {
            objects.Add($"<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Contents {4 + page * 2} 0 R >>");
            objects.Add($"<< /Length {content.Length} >>\nstream\n{content}\nendstream");
        }
        var text = new System.Text.StringBuilder("%PDF-1.4\n");
        var offsets = new List<int>();
        for (var index = 0; index < objects.Count; index++)
        {
            offsets.Add(text.Length);
            text.Append($"{index + 1} 0 obj\n{objects[index]}\nendobj\n");
        }
        var xref = text.Length;
        text.Append($"xref\n0 {objects.Count + 1}\n0000000000 65535 f \n");
        foreach (var offset in offsets) text.Append($"{offset:D10} 00000 n \n");
        text.Append($"trailer\n<< /Size {objects.Count + 1} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n");
        return System.Text.Encoding.ASCII.GetBytes(text.ToString());
    }

    private static int Value(IEnumerable<string> args, string prefix) =>
        args.Select(argument => argument.StartsWith(prefix, StringComparison.Ordinal)
                ? int.TryParse(argument[prefix.Length..], out var value) ? value : 0
                : 0)
            .FirstOrDefault(value => value > 0);
}
