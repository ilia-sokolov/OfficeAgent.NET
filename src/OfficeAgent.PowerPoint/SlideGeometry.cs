using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using OfficeAgent.Core;
using A = DocumentFormat.OpenXml.Drawing;
using P = DocumentFormat.OpenXml.Presentation;

namespace OfficeAgent.PowerPoint;

/// <summary>
/// Where the shapes on a slide are, including placeholders that take their position from the
/// slide's layout or master instead of carrying their own.
/// </summary>
/// <remarks>
/// A slide made from a layout usually holds its title as a placeholder with no <c>a:xfrm</c>:
/// PowerPoint draws it where the layout's matching placeholder is, or where the master's is
/// when the layout's has no position either. Reading only the slide's own transforms sees such
/// a slide as empty, and a table or picture placed "below the content" lands on the title.
/// </remarks>
internal static class SlideGeometry
{
    /// <summary>
    /// The bottom edge, in EMUs, of the lowest shape on the slide's shape tree, counting
    /// inherited placeholder positions; 0 when nothing on the slide has a position.
    /// </summary>
    public static long LowestEdge(SlideRef slide)
    {
        var tree = slide.Part.SlideRoot().CommonSlideData?.ShapeTree;
        if (tree is null) return 0;

        long lowest = 0;
        foreach (var element in tree.ChildElements)
        {
            if (Bounds(slide.Part, element) is { } bounds && bounds.Y + bounds.Height > lowest)
                lowest = bounds.Y + bounds.Height;
        }
        return lowest;
    }

    /// <summary>
    /// The position and size of a top-level shape, in EMUs: its own transform, or for a
    /// placeholder without one, the matching placeholder's on the layout and then the master.
    /// </summary>
    public static (long X, long Y, long Width, long Height)? Bounds(SlidePart slide, OpenXmlElement element)
    {
        if (Own(element) is { } own) return own;
        if (PlaceholderOf(element) is not { } placeholder) return null;

        var layout = slide.SlideLayoutPart;
        var layoutTree = layout?.SlideLayout?.CommonSlideData?.ShapeTree;
        var masterTree = layout?.SlideMasterPart?.SlideMaster?.CommonSlideData?.ShapeTree;

        // PowerPoint's order: the layout placeholder with the same index, then the layout's of
        // the same type. Either may itself inherit, from the master's of the same family.
        var onLayout = (placeholder.Index?.Value is { } index
                           ? Find(layoutTree, candidate => candidate.Index?.Value == index)
                           : null)
                       ?? Find(layoutTree, candidate => TypeOf(candidate) == TypeOf(placeholder));
        if (onLayout is not null && Own(onLayout) is { } fromLayout) return fromLayout;

        var family = MasterFamily(onLayout is null ? TypeOf(placeholder) : TypeOf(PlaceholderOf(onLayout)!));
        var onMaster = Find(masterTree, candidate => MasterFamily(TypeOf(candidate)) == family);
        return onMaster is null ? null : Own(onMaster);
    }

    /// <summary>The element's own frame, when it states one with a size.</summary>
    private static (long X, long Y, long Width, long Height)? Own(OpenXmlElement element)
    {
        var (offset, extents) = element switch
        {
            P.Shape shape => (shape.ShapeProperties?.Transform2D?.Offset, shape.ShapeProperties?.Transform2D?.Extents),
            P.Picture picture => (picture.ShapeProperties?.Transform2D?.Offset, picture.ShapeProperties?.Transform2D?.Extents),
            P.ConnectionShape connector => (connector.ShapeProperties?.Transform2D?.Offset, connector.ShapeProperties?.Transform2D?.Extents),
            P.GraphicFrame frame => (frame.Transform?.Offset, frame.Transform?.Extents),
            P.GroupShape group => (group.GroupShapeProperties?.TransformGroup?.Offset, group.GroupShapeProperties?.TransformGroup?.Extents),
            _ => ((A.Offset?)null, (A.Extents?)null)
        };
        if (extents is null) return null;
        return (offset?.X?.Value ?? 0L, offset?.Y?.Value ?? 0L, extents.Cx?.Value ?? 0L, extents.Cy?.Value ?? 0L);
    }

    private static P.PlaceholderShape? PlaceholderOf(OpenXmlElement element) => element switch
    {
        P.Shape shape => shape.NonVisualShapeProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape,
        P.Picture picture => picture.NonVisualPictureProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape,
        P.GraphicFrame frame => frame.NonVisualGraphicFrameProperties?.ApplicationNonVisualDrawingProperties?.PlaceholderShape,
        _ => null
    };

    /// <summary>The first top-level placeholder in <paramref name="tree"/> that <paramref name="matches"/> accepts.</summary>
    private static OpenXmlElement? Find(P.ShapeTree? tree, Func<P.PlaceholderShape, bool> matches) =>
        tree?.ChildElements.FirstOrDefault(element => PlaceholderOf(element) is { } candidate && matches(candidate));

    /// <summary>A placeholder's type; one that states none is a content (object) placeholder.</summary>
    private static P.PlaceholderValues TypeOf(P.PlaceholderShape placeholder) =>
        placeholder.Type?.Value ?? P.PlaceholderValues.Object;

    /// <summary>
    /// The master placeholder a type falls back to: a master holds one title and one body, and
    /// the centred title, subtitle and content placeholders of a layout take their places.
    /// </summary>
    private static P.PlaceholderValues MasterFamily(P.PlaceholderValues type)
    {
        if (type == P.PlaceholderValues.CenteredTitle) return P.PlaceholderValues.Title;
        if (type == P.PlaceholderValues.SubTitle || type == P.PlaceholderValues.Object) return P.PlaceholderValues.Body;
        return type;
    }
}
