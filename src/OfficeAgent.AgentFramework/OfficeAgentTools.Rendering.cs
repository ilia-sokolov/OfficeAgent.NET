using System.Globalization;
using System.Text.Json;
using Microsoft.Extensions.AI;
using OfficeAgent.Abstractions;

namespace OfficeAgent.AgentFramework;

public sealed partial class OfficeAgentTools
{
    /// <summary>
    /// Renders pages of a document as PNG images, so a model can see the layout, spacing and
    /// charts a structural read does not show.
    /// </summary>
    /// <param name="render">The renderer and its limits.</param>
    /// <param name="connectionId">The connection the document is on.</param>
    /// <param name="documentId">The document's opaque id.</param>
    /// <param name="pages">One page, <c>"3"</c>, or a range, <c>"2-4"</c>. A slide is a page.</param>
    /// <param name="cancellationToken">Cancels the render.</param>
    /// <returns>A JSON summary followed by one image per page.</returns>
    private Task<IList<AIContent>> RenderDocument(
        RenderToolOptions render,
        string connectionId,
        string documentId,
        string pages = "1",
        CancellationToken cancellationToken = default)
        => RenderSafeAsync(connectionId, documentId, async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            if (!TryParsePages(pages, allowChanged: false, out var first, out var last, out var problem))
                return RenderError(connectionId, documentId, ToolErrorCodes.InvalidArgument, problem);
            var (bytes, fileName) = await ReadDocumentAsync(connectionId, documentId, cancellationToken).ConfigureAwait(false);
            var shown = Math.Min(last - first + 1, render.PageLimit);
            var result = await RenderAsync(render, bytes, fileName, first, first + shown - 1, cancellationToken).ConfigureAwait(false);
            if (!result.Succeeded)
                return RenderError(connectionId, documentId, result.FailureCode!, result.Message ?? "Rendering did not succeed.");
            var rendered = result.Pages.Select(page => page.PageNumber).ToList();
            return RenderContents(new
            {
                documentId,
                pages = rendered,
                documentPageCount = result.DocumentPageCount,
                dpi = render.Dpi,
                notShown = NotShown(rendered, first, Math.Min(last, result.DocumentPageCount ?? last))
            }, result.Pages);
        }, cancellationToken);

    /// <summary>
    /// Applies a plan in memory, saving nothing, and renders the edited document: by default
    /// the pages that differ from the document as it is now, so a model can check what an edit
    /// looks like before it is applied.
    /// </summary>
    /// <param name="render">The renderer and its limits.</param>
    /// <param name="connectionId">The connection the document is on.</param>
    /// <param name="documentId">The document's opaque id.</param>
    /// <param name="planJson">The DocumentPlan to try, as for <see cref="PreviewPlan"/>.</param>
    /// <param name="pages"><c>"changed"</c> (the default), one page or a range of the edited document.</param>
    /// <param name="cancellationToken">Cancels the render.</param>
    /// <returns>A JSON summary followed by one image per page.</returns>
    private Task<IList<AIContent>> RenderPreview(
        RenderToolOptions render,
        string connectionId,
        string documentId,
        string planJson,
        string pages = "changed",
        CancellationToken cancellationToken = default)
        => RenderSafeAsync(connectionId, documentId, async () =>
        {
            await DemandAccessAsync(connectionId, ConnectionCapability.Read, cancellationToken).ConfigureAwait(false);
            if (!TryParsePages(pages, allowChanged: true, out var first, out var last, out var problem))
                return RenderError(connectionId, documentId, ToolErrorCodes.InvalidArgument, problem);
            var plan = DeserializePlan(planJson, connectionId);
            await DemandReferencedContentAccessAsync(plan, cancellationToken).ConfigureAwait(false);
            using var applied = await _client.ApplyWithoutSavingAsync(connectionId, documentId, plan, cancellationToken).ConfigureAwait(false);
            if (!applied.Report.IsValid || applied.Output is null)
                return new List<AIContent> { new TextContent(SerializeReport(applied.Report, committed: false, savedReference: null, receipt: applied.Receipt)) };
            var (original, fileName) = await ReadDocumentAsync(connectionId, documentId, cancellationToken).ConfigureAwait(false);
            var edited = applied.ToBytes();

            if (first > 0)
            {
                var shown = Math.Min(last - first + 1, render.PageLimit);
                var range = await RenderAsync(render, edited, fileName, first, first + shown - 1, cancellationToken).ConfigureAwait(false);
                if (!range.Succeeded)
                    return RenderError(connectionId, documentId, range.FailureCode!, range.Message ?? "Rendering did not succeed.");
                var numbers = range.Pages.Select(page => page.PageNumber).ToList();
                return RenderContents(new
                {
                    documentId,
                    saved = false,
                    pages = numbers,
                    documentPageCount = range.DocumentPageCount,
                    dpi = render.Dpi,
                    notShown = NotShown(numbers, first, Math.Min(last, range.DocumentPageCount ?? last))
                }, range.Pages);
            }

            // Every page before and after, compared image by image: a page whose pixels did not
            // change encodes to the same bytes.
            var before = await RenderAsync(render, original, fileName, 1, null, cancellationToken).ConfigureAwait(false);
            if (!before.Succeeded)
                return RenderError(connectionId, documentId, before.FailureCode!, before.Message ?? "Rendering did not succeed.");
            var after = await RenderAsync(render, edited, fileName, 1, null, cancellationToken).ConfigureAwait(false);
            if (!after.Succeeded)
                return RenderError(connectionId, documentId, after.FailureCode!, after.Message ?? "Rendering did not succeed.");
            var changed = after.Pages
                .Where(page => page.PageNumber > before.Pages.Count ||
                               !page.Content.SequenceEqual(before.Pages[page.PageNumber - 1].Content))
                .ToList();
            var returned = changed.Take(render.PageLimit).ToList();
            return RenderContents(new
            {
                documentId,
                saved = false,
                changedPages = changed.Select(page => page.PageNumber).ToList(),
                pages = returned.Select(page => page.PageNumber).ToList(),
                pagesBefore = before.Pages.Count,
                pagesAfter = after.Pages.Count,
                dpi = render.Dpi,
                note = changed.Count == 0
                    ? "No page looks different. The change may be outside what prints, such as a comment or metadata."
                    : changed.Count > returned.Count
                        ? $"Showing the first {returned.Count} of {changed.Count} changed pages; ask for a range to see others."
                        : null
            }, returned);
        }, cancellationToken);

    private static async Task<RenderResult> RenderAsync(RenderToolOptions render, byte[] document, string fileName, int first, int? last, CancellationToken cancellationToken)
    {
        using var stream = new MemoryStream(document, writable: false);
        return await render.Renderer.RenderAsync(stream, new RenderOptions
        {
            FileName = fileName,
            Dpi = render.Dpi,
            FirstPage = first,
            LastPage = last
        }, cancellationToken).ConfigureAwait(false);
    }

    private async Task<(byte[] Bytes, string FileName)> ReadDocumentAsync(string connectionId, string documentId, CancellationToken cancellationToken)
    {
        using var content = await _client.OpenReadAsync(connectionId, documentId, cancellationToken).ConfigureAwait(false);
        using var buffer = new MemoryStream();
        await content.Stream.CopyToAsync(buffer, 81920, cancellationToken).ConfigureAwait(false);
        return (buffer.ToArray(), RenderFileName(content.Reference));
    }

    private static string RenderFileName(DocumentReference reference)
    {
        var extension = Path.GetExtension(reference.Name ?? string.Empty).ToLowerInvariant();
        if (extension is ".docx" or ".pptx" or ".xlsx") return "document" + extension;
        var type = reference.ContentType ?? string.Empty;
        if (type.Contains("presentationml")) return "document.pptx";
        if (type.Contains("spreadsheetml")) return "document.xlsx";
        if (type.Contains("wordprocessingml")) return "document.docx";
        return "document" + extension;
    }

    /// <summary>Parses "3", "2-4" or, where allowed, "changed" (returned as first = 0).</summary>
    internal static bool TryParsePages(string? pages, bool allowChanged, out int first, out int last, out string problem)
    {
        first = last = 0;
        problem = string.Empty;
        var text = (pages ?? string.Empty).Trim();
        if (text.Length == 0) text = allowChanged ? "changed" : "1";
        if (allowChanged && string.Equals(text, "changed", StringComparison.OrdinalIgnoreCase)) return true;
        var parts = text.Split('-');
        if (parts.Length is 1 or 2 &&
            int.TryParse(parts[0].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out first) &&
            (parts.Length == 1 ? (last = first) > 0 : int.TryParse(parts[1].Trim(), NumberStyles.None, CultureInfo.InvariantCulture, out last)) &&
            first >= 1 && last >= first)
            return true;
        first = last = 0;
        problem = allowChanged
            ? $"pages is '{pages}'. Use \"changed\", one page such as \"3\", or a range such as \"2-4\"."
            : $"pages is '{pages}'. Use one page such as \"3\" or a range such as \"2-4\".";
        return false;
    }

    private static string? NotShown(IReadOnlyList<int> rendered, int first, int last) =>
        rendered.Count == 0 || rendered[rendered.Count - 1] >= last
            ? null
            : $"Pages {rendered[rendered.Count - 1] + 1}-{last} were not rendered: ask for them in another call.";

    private static IList<AIContent> RenderContents(object summary, IEnumerable<RenderedPage> pages)
    {
        var contents = new List<AIContent> { new TextContent(JsonSerializer.Serialize(summary)) };
        contents.AddRange(pages.Select(page => (AIContent)new DataContent(page.Content, page.ContentType)));
        return contents;
    }

    private static IList<AIContent> RenderError(string connectionId, string documentId, string code, string message) =>
        new List<AIContent> { new TextContent(SerializeErrors(new[] { (code, message) }, connectionId, documentId)) };

    private static async Task<IList<AIContent>> RenderSafeAsync(
        string connectionId, string documentId, Func<Task<IList<AIContent>>> work, CancellationToken cancellationToken)
    {
        IList<AIContent>? contents = null;
        var error = await SafeAsync("connectionId or documentId", async () =>
        {
            contents = await work().ConfigureAwait(false);
            return string.Empty;
        }).ConfigureAwait(false);
        return contents ?? new List<AIContent> { new TextContent(error) };
    }

    private IEnumerable<AIFunction> RenderFunctions(AIJsonSchemaCreateOptions schema, OfficeAgentToolsOptions options)
    {
        if (options.Renderer is null) yield break;
        var render = new RenderToolOptions(options.Renderer, options.RenderDpi, options.MaximumRenderedPages);
        var MaximumRenderedPages = render.PageLimit;
        yield return AIFunctionFactory.Create(
            (string connectionId, string documentId, string pages = "1", CancellationToken cancellationToken = default) =>
                RenderDocument(render, connectionId, documentId, pages, cancellationToken),
            Opts(schema,
            "render_document",
            $"Render pages of a Word, PowerPoint or Excel document as PNG images, to see layout, spacing, overflow and charts that open_document cannot show. pages is one page (\"3\") or a range (\"2-4\"); a slide is a page and a workbook prints sheet by sheet. At most {MaximumRenderedPages} pages a call; the result says how many pages the document has. Layout is LibreOffice's and can differ slightly from Office's. Costs far more tokens than reading text: render only what you need to look at."));
        yield return AIFunctionFactory.Create(
            (string connectionId, string documentId, string planJson, string pages = "changed", CancellationToken cancellationToken = default) =>
                RenderPreview(render, connectionId, documentId, planJson, pages, cancellationToken),
            Opts(schema,
            "render_preview",
            $"Apply a DocumentPlan in memory, save nothing, and render the edited document as PNG images: with pages \"changed\" (the default) the pages that look different from the document now, otherwise one page or a range of the edited document. At most {MaximumRenderedPages} pages a call. Use it to check how an edit looks, such as text overflowing a slide placeholder or a table across a page break, before apply_plan. An invalid plan returns the same errors as preview_plan."));
    }
}

/// <summary>How the render tools render, from <see cref="OfficeAgentToolsOptions"/>.</summary>
internal sealed class RenderToolOptions
{
    /// <summary>The page images a render tool returns at most, whatever the options ask.</summary>
    private const int Ceiling = 10;

    public RenderToolOptions(IDocumentRenderer renderer, int dpi, int pageLimit)
    {
        Renderer = renderer;
        Dpi = Math.Max(36, Math.Min(dpi, 300));
        PageLimit = Math.Max(1, Math.Min(pageLimit, Ceiling));
    }

    public IDocumentRenderer Renderer { get; }
    public int Dpi { get; }
    public int PageLimit { get; }
}
