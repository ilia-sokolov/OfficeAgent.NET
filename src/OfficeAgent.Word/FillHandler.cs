using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using OfficeAgent.Abstractions;
using OfficeAgent.Core;
using DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeAgent.Word;

/// <summary>
/// Populates a Word content control (by tag) without disturbing surrounding styles.
/// Under <see cref="ChangeMode.Tracked"/> the slot's previous contents are struck through
/// and the new value arrives as an insertion, so filling a template in a document under
/// review reads as an edit rather than as text that was always there.
/// </summary>
internal sealed class FillHandler : IOperationHandler
{
    private static readonly Regex Placeholder = new(
        @"\{\{(?<name>[A-Za-z_][A-Za-z0-9_.-]*)\}\}",
        RegexOptions.CultureInvariant,
        TimeSpan.FromSeconds(1));

    public bool CanHandle(PlanOperation operation) =>
        operation is FillOp { Target: StructuralAnchor };

    public OperationPreview Preview(ApplyContext context, PlanOperation operation)
    {
        var op = (FillOp)operation;
        var anchor = (StructuralAnchor)op.Target;

        var matches = FindContentControls(context, anchor.Tag);
        if (matches.Count == 0)
        {
            // No content control: fall back to {{Field}} placeholders in
            // ordinary text, every occurrence (#164).
            var occurrences = CountPlaceholders(context, anchor.Tag);
            if (occurrences == 0)
                return OperationPreview.Fail(new ValidationError(
                    ValidationErrorCodes.AnchorNotFound,
                    $"No content control or placeholder with tag '{anchor.Tag}'.", anchor));
            return OperationPreview.Ok(new ProposedChange
            {
                Target = anchor,
                Verb = "fill",
                Before = "{{" + anchor.Tag + "}}",
                After = op.Value,
                Context = $"placeholder '{{{{{anchor.Tag}}}}}' x{occurrences}",
                BlastRadius = occurrences
            });
        }
        if (matches.Count > 1)
            return OperationPreview.Fail(new ValidationError(
                ValidationErrorCodes.AmbiguousAnchor,
                $"Content-control tag '{anchor.Tag}' occurs {matches.Count} times; use unique template tags.", anchor));
        var sdt = matches[0];

        return OperationPreview.Ok(new ProposedChange
        {
            Target = anchor,
            Verb = "fill",
            Before = CurrentText(sdt),
            After = op.Value,
            Context = $"content control '{anchor.Tag}'",
            BlastRadius = 1
        });
    }

    public void Apply(ApplyContext context, PlanOperation operation)
    {
        var op = (FillOp)operation;
        var anchor = (StructuralAnchor)op.Target;

        var sdt = FindContentControls(context, anchor.Tag).SingleOrDefault();
        if (sdt is null)
        {
            FillPlaceholders(context, anchor.Tag, op.Value);
            return;
        }

        if (WordRevisionMarker.IsTracked(op.Mode))
            SetTextTracked(context, sdt, op.Value);
        else
            SetText(sdt, op.Value);
    }

    /// <summary>
    /// Replaces the slot's contents as a redline: everything in it is marked deleted and
    /// the new value is added as an insertion beside it.
    /// </summary>
    private void SetTextTracked(ApplyContext context, SdtElement sdt, string value)
    {
        var content = ContentOf(sdt);
        if (content is null) return;

        var marker = new WordRevisionMarker(context.Package, context.Revision);
        marker.MarkContentDeleted(content);

        if (value.Length == 0) return;

        // A block-level control holds paragraphs, not runs; the new run joins the last
        // paragraph in it rather than becoming an invalid direct child.
        var host = content is SdtContentBlock
            ? (OpenXmlElement)(content.Elements<Paragraph>().LastOrDefault() ?? content.AppendChild(new Paragraph()))
            : content;

        var run = host.AppendChild(new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve }));
        marker.WrapInserted(run);
    }

    private static IReadOnlyList<Paragraph> FindPlaceholders(ApplyContext context, string tag)
    {
        var paragraphs = new List<Paragraph>();
        foreach (var (root, _) in WordModel.TextHosts(context.Package))
            foreach (var paragraph in root.Descendants<Paragraph>())
                if (Placeholder.Matches(WordModel.Text.GetLogicalText(paragraph)).Cast<Match>()
                        .Any(m => string.Equals(m.Groups["name"].Value, tag, StringComparison.Ordinal)))
                    paragraphs.Add(paragraph);
        return paragraphs;
    }

    private static int CountPlaceholders(ApplyContext context, string tag) =>
        FindPlaceholders(context, tag).Sum(paragraph =>
            Placeholder.Matches(WordModel.Text.GetLogicalText(paragraph)).Cast<Match>()
                .Count(m => string.Equals(m.Groups["name"].Value, tag, StringComparison.Ordinal)));

    private static void FillPlaceholders(ApplyContext context, string tag, string value)
    {
        var filled = 0;
        foreach (var paragraph in FindPlaceholders(context, tag))
        {
            var matches = Placeholder.Matches(WordModel.Text.GetLogicalText(paragraph)).Cast<Match>()
                .Where(m => string.Equals(m.Groups["name"].Value, tag, StringComparison.Ordinal))
                .OrderByDescending(m => m.Index).ToArray();
            foreach (var match in matches)
            {
                // Same span isolation as RepeatTableRowHandler: handles a
                // placeholder split across runs, keeps first run formatting.
                var covered = WordModel.Text.IsolateSpan(paragraph, match.Index, match.Length);
                if (covered.Count == 0) continue;
                WordModel.Dialect.SetRunText(covered[0], value);
                for (var i = 1; i < covered.Count; i++) covered[i].Remove();
                filled++;
            }
        }
        if (filled == 0)
            throw new InvalidOperationException($"Placeholder '{{{{{tag}}}}}' not found at apply time.");
    }

    private static IReadOnlyList<SdtElement> FindContentControls(ApplyContext context, string tag)
    {
        var matches = new List<SdtElement>();
        foreach (var (root, _) in WordModel.TextHosts(context.Package))
        {
            matches.AddRange(root.Descendants<SdtElement>()
                .Where(sdt => string.Equals(
                    sdt.SdtProperties?.GetFirstChild<Tag>()?.Val?.Value,
                    tag,
                    StringComparison.Ordinal)));
        }
        return matches;
    }

    private static OpenXmlElement? ContentOf(SdtElement sdt) =>
        sdt.Descendants<SdtContentRun>().FirstOrDefault() as OpenXmlElement
        ?? sdt.Descendants<SdtContentBlock>().FirstOrDefault();

    private static string CurrentText(SdtElement sdt)
    {
        var content = ContentOf(sdt);
        if (content is null) return string.Empty;
        return string.Concat(content.Descendants<Text>().Select(t => t.Text));
    }

    private static void SetText(SdtElement sdt, string value)
    {
        var content = ContentOf(sdt);
        if (content is null)
            return;

        var texts = content.Descendants<Text>().ToList();
        if (texts.Count > 0)
        {
            texts[0].Text = value;
            texts[0].Space = SpaceProcessingModeValues.Preserve;
            for (int i = 1; i < texts.Count; i++)
                texts[i].Text = string.Empty;
            return;
        }

        var run = new Run(new Text(value) { Space = SpaceProcessingModeValues.Preserve });
        if (content is SdtContentBlock)
            content.AppendChild(new Paragraph(run));
        else
            content.AppendChild(run);
    }
}
