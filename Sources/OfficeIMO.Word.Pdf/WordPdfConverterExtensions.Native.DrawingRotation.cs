using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>A DrawingML shape's clockwise rotation in degrees, from 0 up to 360.</summary>
    private static double GetNativeDrawingRotation(OfficeXmlNode shapeProperties) {
        if (shapeProperties.IsNone) return 0D;
        int? rotation = shapeProperties.Child(WordXml.A, "xfrm").Int32Attr("rot");
        double degrees = rotation.GetValueOrDefault() / 60000D % 360D;
        return degrees < 0D ? degrees + 360D : degrees;
    }

    /// <summary>Moves a drawing painted from its own top-left corner to its page position, turned about its center.</summary>
    private static OfficeTransform CreateNativeDrawingPlacement(double x, double y, double width, double height, double rotation) =>
        rotation == 0D ? OfficeTransform.Translate(x, y)
            : OfficeTransform.RotateDegrees(rotation, width / 2D, height / 2D).Then(OfficeTransform.Translate(x, y));

    /// <summary>
    /// Turns the drawing of a shape in the line of text about its center. Like Word, the line makes room for the stored frame,
    /// which lies across instead when the shape is nearer to lying on its side.
    /// </summary>
    private static OfficeDrawing TurnNativeInlineShape(OfficeDrawing scene, WordShape shape) {
        double rotation = GetNativeDrawingRotation(GetNativeWpsShapeProperties(shape.WpsShapeNode()));
        if (rotation == 0D) return scene;
        (double width, double height) = rotation % 180D is >= 45D and < 135D ? (scene.Height, scene.Width) : (scene.Width, scene.Height);
        return new OfficeDrawing(width, height).AddEffectDrawing(scene,
            CreateNativeDrawingPlacement((width - scene.Width) / 2D, (height - scene.Height) / 2D, scene.Width, scene.Height, rotation));
    }

    /// <summary>
    /// Places a wrapped drawing that is turned about its center, with paint already turned in the stored frame. Like Word,
    /// text keeps clear of the stored frame, which lies across instead when the drawing is nearer to lying on its side,
    /// and of a wrap polygon turned with the drawing.
    /// </summary>
    private static PdfCore.PdfCanvasAnchoredImageItem CreateNativeTurnedAnchorItem(object source, IReadOnlyList<PdfCore.PdfCanvasItem> paint,
        double width, double height, PdfCore.PdfAnchoredImagePosition position, PdfCore.PdfImageTextExclusion exclusion, double rotation,
        Func<IReadOnlyList<PdfCore.PdfCanvasItem>, PdfCore.PdfCanvasItem> layer) {
        if (exclusion.Polygon is { } polygon && rotation != 0D) {
            OfficeTransform turn = OfficeTransform.RotateDegrees(rotation, width / 2D, height / 2D);
            exclusion = new PdfCore.PdfImageTextExclusion(exclusion.Kind, exclusion.Side, exclusion.DistanceLeft, exclusion.DistanceTop,
                exclusion.DistanceRight, exclusion.DistanceBottom, polygon.Select(point => {
                    OfficePoint turned = turn.TransformPoint(new OfficePoint(point.X * width, point.Y * height));
                    return (turned.X / width, turned.Y / height);
                }).ToArray());
        } else if (rotation % 180D is >= 45D and < 135D) {
            double shift = (width - height) / 2D;
            var moved = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            moved.Effect(OfficeTransform.Translate(-shift, shift), 1D, target => target.AddItems(paint));
            paint = moved.Items;
            position = position with { X = position.X + shift, Y = position.Y - shift };
            (width, height) = (height, width);
        }
        return new PdfCore.PdfCanvasAnchoredImageItem(source, new PdfCore.PdfCanvasBlock(new[] { layer(paint) }), width, height, position, exclusion);
    }
}
