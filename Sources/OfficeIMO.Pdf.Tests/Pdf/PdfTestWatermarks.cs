using OfficeIMO.Pdf;

namespace OfficeIMO.Tests.Pdf;

/// <summary>Builds new-page watermarks with the muted look these fixtures assert against.</summary>
internal static class PdfTestWatermarks {
    internal static PdfWatermarkOptions Text(string text, double fontSize = 54D, global::OfficeIMO.OfficeColor? color = null, double opacity = 0.12D,
        double rotationDegrees = 35D, PdfStandardFont font = PdfStandardFont.HelveticaBold) => new() {
            Text = text,
            FontSize = global::OfficeIMO.OfficeLength.Points(fontSize),
            Color = color ?? global::OfficeIMO.OfficeColor.FromRgb(148, 163, 184),
            Opacity = opacity,
            RotationDegrees = rotationDegrees,
            Font = font
        };

    internal static PdfWatermarkOptions Image(byte[] image, double width, double height, double opacity = 0.16D, double rotationDegrees = 0D) => new() {
        ImageBytes = image,
        Width = global::OfficeIMO.OfficeLength.Points(width),
        Height = global::OfficeIMO.OfficeLength.Points(height),
        Opacity = opacity,
        RotationDegrees = rotationDegrees
    };
}
