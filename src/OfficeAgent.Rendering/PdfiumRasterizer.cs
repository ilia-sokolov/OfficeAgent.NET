using System.Buffers.Binary;
using System.IO.Compression;
using System.Runtime.InteropServices;
using OfficeAgent.Abstractions;

namespace OfficeAgent.Rendering;

/// <summary>
/// Turns the PDF LibreOffice wrote into PNG pages with PDFium (BSD and Apache 2.0 licensed),
/// in process. PDFium is built without its JavaScript engine, so a PDF's scripts never run.
/// PDFium is not thread-safe, so one page is rasterized at a time across the process.
/// </summary>
internal static class PdfiumRasterizer
{
    private static readonly object Gate = new();
    private static bool _initialized;

    /// <summary>
    /// Rasterizes pages <see cref="RenderOptions.FirstPage"/> to <see cref="RenderOptions.LastPage"/> of the PDF,
    /// within the page and output limits, and reports how many pages the PDF has.
    /// </summary>
    internal static RenderResult Rasterize(byte[] pdf, RenderOptions options, CancellationToken cancellationToken)
    {
        lock (Gate)
        {
            if (!_initialized)
            {
                Native.FPDF_InitLibrary();
                _initialized = true;
            }

            var handle = GCHandle.Alloc(pdf, GCHandleType.Pinned);
            try
            {
                var document = Native.FPDF_LoadMemDocument(handle.AddrOfPinnedObject(), pdf.Length, null);
                if (document == IntPtr.Zero)
                    return RenderResult.Failure(RenderFailureCodes.RendererFailed, "The PDF LibreOffice produced could not be read.");
                try
                {
                    var total = Native.FPDF_GetPageCount(document);
                    if (total <= 0)
                        return RenderResult.Failure(RenderFailureCodes.RendererOutputMissing, "LibreOffice produced a PDF with no pages.");
                    var first = Math.Max(1, options.FirstPage);
                    var last = Math.Min(total, options.LastPage ?? total);
                    if (first > total)
                        return RenderResult.Failure(RenderFailureCodes.InvalidRenderOptions,
                            $"The document has {total} pages; page {first} does not exist.");
                    if (last - first + 1 > options.MaximumPages)
                        return RenderResult.Failure(RenderFailureCodes.PageLimitExceeded, "Rendering exceeded the configured page-count limit.");

                    var pages = new List<RenderedPage>(last - first + 1);
                    long outputBytes = 0;
                    for (var number = first; number <= last; number++)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        var png = RenderPage(document, number - 1, options.Dpi);
                        if (png is null)
                            return RenderResult.Failure(RenderFailureCodes.RendererFailed, $"Page {number} could not be rasterized.");
                        outputBytes += png.Length;
                        if (outputBytes > options.MaximumOutputBytes)
                            return RenderResult.Failure(RenderFailureCodes.OutputLimitExceeded, "Rendering exceeded the configured output-size limit.");
                        pages.Add(new RenderedPage { PageNumber = number, Content = png });
                    }
                    return RenderResult.Success(pages, total);
                }
                finally
                {
                    Native.FPDF_CloseDocument(document);
                }
            }
            finally
            {
                handle.Free();
            }
        }
    }

    private static byte[]? RenderPage(IntPtr document, int index, int dpi)
    {
        var page = Native.FPDF_LoadPage(document, index);
        if (page == IntPtr.Zero) return null;
        try
        {
            // PDF units are points, 72 to the inch.
            var width = Math.Max(1, (int)Math.Round(Native.FPDF_GetPageWidthF(page) * dpi / 72.0));
            var height = Math.Max(1, (int)Math.Round(Native.FPDF_GetPageHeightF(page) * dpi / 72.0));
            if ((long)width * height > 100_000_000) return null;

            var bitmap = Native.FPDFBitmap_Create(width, height, 0);
            if (bitmap == IntPtr.Zero) return null;
            try
            {
                Native.FPDFBitmap_FillRect(bitmap, 0, 0, width, height, 0xFFFFFFFF);
                const int Annotations = 0x01, LcdText = 0x02, Print = 0x800;
                Native.FPDF_RenderPageBitmap(bitmap, page, 0, 0, width, height, 0, Annotations | LcdText | Print);
                var stride = Native.FPDFBitmap_GetStride(bitmap);
                var buffer = Native.FPDFBitmap_GetBuffer(bitmap);
                var bgra = new byte[stride * height];
                Marshal.Copy(buffer, bgra, 0, bgra.Length);
                return Png.FromBgra(bgra, width, height, stride);
            }
            finally
            {
                Native.FPDFBitmap_Destroy(bitmap);
            }
        }
        finally
        {
            Native.FPDF_ClosePage(page);
        }
    }

    private static class Native
    {
        private const string Library = "pdfium";

        [DllImport(Library)] internal static extern void FPDF_InitLibrary();
        [DllImport(Library, CharSet = CharSet.Ansi)] internal static extern IntPtr FPDF_LoadMemDocument(IntPtr data, int size, string? password);
        [DllImport(Library)] internal static extern void FPDF_CloseDocument(IntPtr document);
        [DllImport(Library)] internal static extern int FPDF_GetPageCount(IntPtr document);
        [DllImport(Library)] internal static extern IntPtr FPDF_LoadPage(IntPtr document, int index);
        [DllImport(Library)] internal static extern void FPDF_ClosePage(IntPtr page);
        [DllImport(Library)] internal static extern float FPDF_GetPageWidthF(IntPtr page);
        [DllImport(Library)] internal static extern float FPDF_GetPageHeightF(IntPtr page);
        [DllImport(Library)] internal static extern IntPtr FPDFBitmap_Create(int width, int height, int alpha);
        [DllImport(Library)] internal static extern void FPDFBitmap_FillRect(IntPtr bitmap, int left, int top, int width, int height, uint color);
        [DllImport(Library)] internal static extern IntPtr FPDFBitmap_GetBuffer(IntPtr bitmap);
        [DllImport(Library)] internal static extern int FPDFBitmap_GetStride(IntPtr bitmap);
        [DllImport(Library)] internal static extern void FPDFBitmap_Destroy(IntPtr bitmap);
        [DllImport(Library)] internal static extern void FPDF_RenderPageBitmap(IntPtr bitmap, IntPtr page, int startX, int startY, int sizeX, int sizeY, int rotate, int flags);
    }
}

/// <summary>A minimal PNG writer: 8-bit RGB, no interlacing, one zlib stream.</summary>
internal static class Png
{
    private static readonly uint[] CrcTable = BuildCrcTable();

    internal static byte[] FromBgra(byte[] bgra, int width, int height, int stride)
    {
        using var raw = new MemoryStream();
        using (var zlib = new ZLibStream(raw, CompressionLevel.Optimal, leaveOpen: true))
        {
            var row = new byte[1 + width * 3];
            for (var y = 0; y < height; y++)
            {
                row[0] = 0; // no filter
                var source = y * stride;
                for (var x = 0; x < width; x++)
                {
                    row[1 + x * 3] = bgra[source + x * 4 + 2];
                    row[2 + x * 3] = bgra[source + x * 4 + 1];
                    row[3 + x * 3] = bgra[source + x * 4];
                }
                zlib.Write(row, 0, row.Length);
            }
        }

        using var png = new MemoryStream();
        png.Write(new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A });
        var header = new byte[13];
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(0), width);
        BinaryPrimitives.WriteInt32BigEndian(header.AsSpan(4), height);
        header[8] = 8;  // bit depth
        header[9] = 2;  // truecolour
        Chunk(png, "IHDR", header);
        Chunk(png, "IDAT", raw.ToArray());
        Chunk(png, "IEND", Array.Empty<byte>());
        return png.ToArray();
    }

    private static void Chunk(Stream output, string type, byte[] data)
    {
        Span<byte> length = stackalloc byte[4];
        BinaryPrimitives.WriteInt32BigEndian(length, data.Length);
        output.Write(length);
        var typeBytes = System.Text.Encoding.ASCII.GetBytes(type);
        output.Write(typeBytes);
        output.Write(data);
        var crc = 0xFFFFFFFFu;
        foreach (var b in typeBytes) crc = CrcTable[(crc ^ b) & 0xFF] ^ (crc >> 8);
        foreach (var b in data) crc = CrcTable[(crc ^ b) & 0xFF] ^ (crc >> 8);
        Span<byte> check = stackalloc byte[4];
        BinaryPrimitives.WriteUInt32BigEndian(check, crc ^ 0xFFFFFFFFu);
        output.Write(check);
    }

    private static uint[] BuildCrcTable()
    {
        var table = new uint[256];
        for (uint n = 0; n < 256; n++)
        {
            var c = n;
            for (var k = 0; k < 8; k++) c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1;
            table[n] = c;
        }
        return table;
    }
}
