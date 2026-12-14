using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeAgent.Abstractions;
using OfficeAgent.Core;
using OfficeAgent.PowerPoint;
using A = DocumentFormat.OpenXml.Drawing;
using DocFormat = OfficeAgent.Abstractions.DocumentFormat;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeAgent.Tests;

/// <summary>
/// Where a table, picture or text box goes when the plan does not say: below what is already
/// on the slide, counting a title that takes its position from the layout. A slide made from
/// the Title Only layout holds its title with no position of its own, and reading only the
/// slide's own transforms put new content on top of that title.
/// </summary>
public class SlidePlacementTests
{
    private const string Png =
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

    private static OfficeAgentClient Client() => new(new PowerPointModule());

    /// <summary>A table on a new Title Only slide starts below the title it inherits.</summary>
    [Fact]
    public void A_table_on_a_title_only_slide_goes_below_its_inherited_title()
    {
        var client = Client();
        var (deck, slidePath) = TitleOnlySlide(client);

        var applied = Apply(client, deck, new InsertTableOp
        {
            Target = new NodeAnchor { Kind = "slide", Path = slidePath },
            Table = new TableData { Headers = new[] { "Milestone", "Due" }, Rows = new[] { new[] { "Pilot", "12 Dec" } } }
        });

        var (top, titleBottom) = TopOfNewShapeAndTitleBottom(applied, slidePath, element => element is P.GraphicFrame);
        Assert.True(top >= titleBottom, $"The table starts at {top} EMU, above the title's bottom edge at {titleBottom}.");
    }

    /// <summary>A picture on a new Title Only slide starts below the title it inherits.</summary>
    [Fact]
    public void A_picture_on_a_title_only_slide_goes_below_its_inherited_title()
    {
        var client = Client();
        var (deck, slidePath) = TitleOnlySlide(client);

        var applied = Apply(client, deck, new InsertImageOp
        {
            Target = new NodeAnchor { Kind = "slide", Path = slidePath },
            Base64Bytes = Png,
            ImageType = "png",
            WidthPx = 200,
            HeightPx = 100
        });

        var (top, titleBottom) = TopOfNewShapeAndTitleBottom(applied, slidePath, element => element is P.Picture);
        Assert.True(top >= titleBottom, $"The picture starts at {top} EMU, above the title's bottom edge at {titleBottom}.");
    }

    /// <summary>
    /// A text box goes below a table: a table's frame states its position in <c>p:xfrm</c>,
    /// not <c>a:xfrm</c>, and was not counted before.
    /// </summary>
    [Fact]
    public void A_text_box_goes_below_a_table()
    {
        var client = Client();

        var applied = Apply(client, PptxFactory.DeckWithTable(), new InsertShapeOp
        {
            Target = new NodeAnchor { Kind = "slide", Path = "slide#256" },
            Text = new[] { "Source: finance" }
        });

        using var stream = new MemoryStream(applied);
        using var document = PresentationDocument.Open(stream, isEditable: false);
        var tree = document.PresentationPart!.SlideParts.Single().Slide.CommonSlideData!.ShapeTree!;
        var table = tree.Elements<P.GraphicFrame>().Single().Transform!;
        var box = tree.Elements<P.Shape>().Last().ShapeProperties!.Transform2D!;
        Assert.True(box.Offset!.Y!.Value >= table.Offset!.Y!.Value + table.Extents!.Cy!.Value,
            $"The text box starts at {box.Offset.Y.Value} EMU, inside the table.");
    }

    /// <summary>
    /// Shapes with positions of their own place new content exactly as before: a quarter inch
    /// below the lowest one.
    /// </summary>
    [Fact]
    public void Shapes_with_their_own_position_keep_the_same_placement()
    {
        var client = Client();
        // The fixture's title and body have no position anywhere, so the text box is the only
        // shape on the slide with one: 300 px down, 100 px high.
        var deck = Apply(client, PptxFactory.Deck(), new InsertShapeOp
        {
            Target = new NodeAnchor { Kind = "slide", Path = "slide#256" },
            Text = new[] { "Note" },
            YPx = 300,
            HeightPx = 100
        });

        var applied = Apply(client, deck, new InsertTableOp
        {
            Target = new NodeAnchor { Kind = "slide", Path = "slide#256" },
            Table = new TableData { Headers = new[] { "A" }, Rows = new[] { new[] { "1" } } }
        });

        using var stream = new MemoryStream(applied);
        using var document = PresentationDocument.Open(stream, isEditable: false);
        var slide = document.PresentationPart!.SlideParts.First(part =>
            part.Slide.Descendants<A.Table>().Any());
        var frame = slide.Slide.CommonSlideData!.ShapeTree!.Elements<P.GraphicFrame>().Single();
        Assert.Equal(400L * 9525L + 228600L, frame.Transform!.Offset!.Y!.Value);
    }

    // ── helpers ───────────────────────────────────────────────────────────────

    /// <summary>A blank deck with a Title Only slide added, and that slide's node path.</summary>
    private static (byte[] Deck, string SlidePath) TitleOnlySlide(OfficeAgentClient client)
    {
        var deck = Apply(client, new PowerPointModule().CreateBlank(), new InsertSlideOp
        {
            Slide = new SlideData { Layout = "titleOnly", Title = "Milestones" }
        });
        var slidePath = client.Inspect(deck).Nodes.Last(node => node.Kind == "slide").Path;

        // The premise: the new slide's title states no position of its own.
        using var stream = new MemoryStream(deck);
        using var document = PresentationDocument.Open(stream, isEditable: false);
        var title = TitleOf(SlidePart(document, slidePath));
        Assert.Null(title.ShapeProperties?.Transform2D);

        return (deck, slidePath);
    }

    /// <summary>
    /// The top edge of the new shape <paramref name="isNew"/> picks out, and the bottom edge of
    /// the title as PowerPoint draws it: from the layout's title, or the master's.
    /// </summary>
    private static (long Top, long TitleBottom) TopOfNewShapeAndTitleBottom(
        byte[] deck, string slidePath, Func<OpenXmlElement, bool> isNew)
    {
        using var stream = new MemoryStream(deck);
        using var document = PresentationDocument.Open(stream, isEditable: false);
        var slide = SlidePart(document, slidePath);

        var added = slide.Slide.CommonSlideData!.ShapeTree!.ChildElements.Single(isNew);
        var top = added switch
        {
            P.GraphicFrame frame => frame.Transform!.Offset!.Y!.Value,
            P.Picture picture => picture.ShapeProperties!.Transform2D!.Offset!.Y!.Value,
            _ => throw new InvalidOperationException("Not a table or a picture.")
        };

        var layoutTitle = TitleTransform(slide.SlideLayoutPart!.SlideLayout.CommonSlideData!.ShapeTree!);
        var masterTitle = TitleTransform(slide.SlideLayoutPart.SlideMasterPart!.SlideMaster.CommonSlideData!.ShapeTree!);
        var inherited = layoutTitle ?? masterTitle
            ?? throw new InvalidOperationException("Neither the layout nor the master positions the title.");
        return (top, inherited.Offset!.Y!.Value + inherited.Extents!.Cy!.Value);
    }

    private static A.Transform2D? TitleTransform(P.ShapeTree tree) =>
        tree.Elements<P.Shape>()
            .Where(shape => shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type?.Value
                is { } type && (type == P.PlaceholderValues.Title || type == P.PlaceholderValues.CenteredTitle))
            .Select(shape => shape.ShapeProperties?.Transform2D)
            .FirstOrDefault(transform => transform?.Extents is not null);

    private static P.Shape TitleOf(SlidePart slide) =>
        slide.Slide.CommonSlideData!.ShapeTree!.Elements<P.Shape>().Single(shape =>
            shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape?.Type?.Value
                is { } type && type == P.PlaceholderValues.Title);

    private static SlidePart SlidePart(PresentationDocument document, string slidePath)
    {
        var id = uint.Parse(slidePath.Substring("slide#".Length));
        var main = document.PresentationPart!;
        var relationship = main.Presentation.SlideIdList!.Elements<P.SlideId>().Single(slide => slide.Id!.Value == id).RelationshipId!.Value!;
        return (SlidePart)main.GetPartById(relationship);
    }

    private static byte[] Apply(OfficeAgentClient client, byte[] deck, PlanOperation operation)
    {
        using var applied = client.Commit(new StreamHandle(new MemoryStream(deck)), new DocumentPlan
        {
            Format = DocFormat.PowerPoint,
            Operations = new[] { operation }
        });
        Assert.True(applied.Committed,
            string.Join("; ", applied.Report.Errors.Select(e => $"{e.Code}: {e.Message}")));
        return applied.ToBytes();
    }
}
