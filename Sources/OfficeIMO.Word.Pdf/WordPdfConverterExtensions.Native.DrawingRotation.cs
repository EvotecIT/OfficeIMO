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
}
