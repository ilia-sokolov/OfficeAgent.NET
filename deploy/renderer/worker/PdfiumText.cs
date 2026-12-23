using System.Runtime.InteropServices;
using System.Text;

/// <summary>
/// The text of a PDF, read with the PDFium the renderer ships. Test evidence only: the audit
/// uses it to see whether a linked file's content reached the output.
/// </summary>
internal static class PdfiumText
{
    /// <summary>The PDFium build the worker carries, for the backend report.</summary>
    public const string Version = "PDFium 161.0.8206";

    public static string Extract(byte[] pdf)
    {
        FPDF_InitLibrary();
        var handle = GCHandle.Alloc(pdf, GCHandleType.Pinned);
        try
        {
            var document = FPDF_LoadMemDocument(handle.AddrOfPinnedObject(), pdf.Length, null);
            if (document == IntPtr.Zero) return "";
            var text = new StringBuilder();
            try
            {
                for (var index = 0; index < FPDF_GetPageCount(document); index++)
                {
                    var page = FPDF_LoadPage(document, index);
                    var textPage = FPDFText_LoadPage(page);
                    var count = FPDFText_CountChars(textPage);
                    if (count > 0)
                    {
                        var buffer = new ushort[count + 1];
                        var written = FPDFText_GetText(textPage, 0, count, buffer);
                        var chars = new char[Math.Max(0, written - 1)];
                        for (var i = 0; i < chars.Length; i++) chars[i] = (char)buffer[i];
                        text.Append(chars).Append('\n');
                    }
                    FPDFText_ClosePage(textPage);
                    FPDF_ClosePage(page);
                }
            }
            finally
            {
                FPDF_CloseDocument(document);
            }
            return text.ToString();
        }
        finally
        {
            handle.Free();
        }
    }

    [DllImport("pdfium")] private static extern void FPDF_InitLibrary();
    [DllImport("pdfium", CharSet = CharSet.Ansi)] private static extern IntPtr FPDF_LoadMemDocument(IntPtr data, int size, string? password);
    [DllImport("pdfium")] private static extern void FPDF_CloseDocument(IntPtr document);
    [DllImport("pdfium")] private static extern int FPDF_GetPageCount(IntPtr document);
    [DllImport("pdfium")] private static extern IntPtr FPDF_LoadPage(IntPtr document, int index);
    [DllImport("pdfium")] private static extern void FPDF_ClosePage(IntPtr page);
    [DllImport("pdfium")] private static extern IntPtr FPDFText_LoadPage(IntPtr page);
    [DllImport("pdfium")] private static extern void FPDFText_ClosePage(IntPtr textPage);
    [DllImport("pdfium")] private static extern int FPDFText_CountChars(IntPtr textPage);
    [DllImport("pdfium")] private static extern int FPDFText_GetText(IntPtr textPage, int start, int count, [Out] ushort[] result);
}
