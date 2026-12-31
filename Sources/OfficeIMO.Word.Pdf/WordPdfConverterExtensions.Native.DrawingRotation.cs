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

    /// <summary>Aligns a picture that lies on its side by the frame that it takes on the page, like Word.</summary>
    private static PdfCore.PdfAnchoredImagePosition AlignNativeTurnedPicture(PdfCore.PdfAnchoredImagePosition position, WordDrawingLayoutInfo layout,
        double width, double height, double rotation) {
        if (rotation % 180D is not (>= 45D and < 135D)) return position;
        double half = (width - height) / 2D;
        double Shift(double? offset, string? alignment) => offset.HasValue ? 0D : alignment switch { "left" or "top" => -half, "right" or "bottom" => half, _ => 0D };
        return position with {
            X = position.X + Shift(layout.HorizontalOffsetPoints, layout.HorizontalAlignment),
            Y = position.Y - Shift(layout.VerticalOffsetPoints, layout.VerticalAlignment)
        };
    }

    /// <summary>
    /// Word lets the corners of a turned picture cover text when the file stores too little room around it. Text keeps clear
    /// of them here, so that it stays readable.
    /// </summary>
    private static PdfCore.PdfImageTextExclusion KeepTextClearOfTurnedCorners(PdfCore.PdfImageTextExclusion exclusion, double width, double height, double rotation) {
        if (exclusion.Polygon != null) return exclusion;
        double angle = rotation * Math.PI / 180D, cos = Math.Abs(Math.Cos(angle)), sin = Math.Abs(Math.Sin(angle));
        bool onSide = rotation % 180D is >= 45D and < 135D;
        double across = (width * cos + height * sin - (onSide ? height : width)) / 2D, down = (width * sin + height * cos - (onSide ? width : height)) / 2D;
        return new PdfCore.PdfImageTextExclusion(exclusion.Kind, exclusion.Side, Math.Max(exclusion.DistanceLeft, across), Math.Max(exclusion.DistanceTop, down),
            Math.Max(exclusion.DistanceRight, across), Math.Max(exclusion.DistanceBottom, down));
    }

    /// <summary>
    /// Places a wrapped drawing that is turned about its center, with paint already turned in the stored frame. Like Word,
    /// text keeps clear of the stored frame, which lies across instead when the drawing is nearer to lying on its side,
    /// and of a wrap polygon turned with the drawing.
    /// </summary>
    private static PdfCore.PdfCanvasAnchoredImageItem CreateNativeTurnedAnchorItem(object source, IReadOnlyList<PdfCore.PdfCanvasItem> paint,
        double width, double height, PdfCore.PdfAnchoredImagePosition position, PdfCore.PdfImageTextExclusion exclusion, double rotation,
        Func<IReadOnlyList<PdfCore.PdfCanvasItem>, PdfCore.PdfCanvasItem> layer) {
        bool onSide = rotation % 180D is >= 45D and < 135D;
        double shift = onSide ? (width - height) / 2D : 0D;
        if (exclusion.Polygon is { } polygon && rotation != 0D) {
            OfficeTransform turn = OfficeTransform.RotateDegrees(rotation, width / 2D, height / 2D);
            // The outline is a share of the frame that the drawing takes on the page.
            (double frameWidth, double frameHeight) = onSide ? (height, width) : (width, height);
            exclusion = new PdfCore.PdfImageTextExclusion(exclusion.Kind, exclusion.Side, exclusion.DistanceLeft, exclusion.DistanceTop,
                exclusion.DistanceRight, exclusion.DistanceBottom, polygon.Select(point => {
                    OfficePoint turned = turn.TransformPoint(new OfficePoint(point.X * width, point.Y * height));
                    return ((turned.X - shift) / frameWidth, (turned.Y + shift) / frameHeight);
                }).ToArray());
        }
        if (onSide) {
            var moved = new PdfCore.PdfPageCanvas(allowOutOfPageCoordinates: true);
            moved.Effect(OfficeTransform.Translate(-shift, shift), 1D, target => target.AddItems(paint));
            paint = moved.Items;
            position = position with { X = position.X + shift, Y = position.Y - shift };
            (width, height) = (height, width);
        }
        return new PdfCore.PdfCanvasAnchoredImageItem(source, new PdfCore.PdfCanvasBlock(new[] { layer(paint) }), width, height, position, exclusion);
    }
}
