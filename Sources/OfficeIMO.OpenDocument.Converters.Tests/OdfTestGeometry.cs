namespace OfficeIMO.OpenDocument;

/// <summary>Builds shape bounds in centimeters, the unit most ODF fixtures use.</summary>
internal static class OdfTestGeometry {
    internal static OfficeRect Cm(double left, double top, double width, double height) => new OfficeRect(
        OfficeLength.Centimeters(left), OfficeLength.Centimeters(top), OfficeLength.Centimeters(width), OfficeLength.Centimeters(height));
}
