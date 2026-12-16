using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;

namespace OfficeIMO.Tests;

public partial class PowerPointImageExportTests {
    [Theory]
    [InlineData(OfficeImageExportFormat.Png)]
    [InlineData(OfficeImageExportFormat.Jpeg)]
    [InlineData(OfficeImageExportFormat.Svg)]
    public void PowerPointSlide_ImageExportPreservesTextTableThemeAndClippedContent(OfficeImageExportFormat format) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.SlideSize.Size(OfficeIMO.OfficeLength.Points(320),OfficeIMO.OfficeLength.Points(180));
        presentation.ThemeColorForAllMasters(OfficeColorRole.Accent2, OfficeColor.Parse("146C94"));
        PowerPointSlide slide = presentation.AddSlide();
        slide.BackgroundColor = OfficeColor.Parse("FFF9E8");

        PowerPointTextBox title = slide.AddTextBox("Canonical slide",global::OfficeIMO.OfficeLength.Points(18),global::OfficeIMO.OfficeLength.Points(12),global::OfficeIMO.OfficeLength.Points(260),global::OfficeIMO.OfficeLength.Points(32));
        title.FontSize = global::OfficeIMO.OfficeLength.Points(18);
        title.Paragraphs[0].Runs[0].EditFixtureRunProperties(properties => {
            properties.RemoveAllChildren<A.SolidFill>();
            properties.InsertAt(new A.SolidFill(new A.SchemeColor { Val = A.SchemeColorValues.Accent2 }), 0);
        });
        title.Paragraphs[0].AddText(" bold").Bold().FontSize(global::OfficeIMO.OfficeLength.Points(18));

        PowerPointTable table = slide.AddTable(2, 2, new PowerPointTableOptions { Left = global::OfficeIMO.OfficeLength.Points(18), Top = global::OfficeIMO.OfficeLength.Points(64), Width = global::OfficeIMO.OfficeLength.Points(220), Height = global::OfficeIMO.OfficeLength.Points(64) });
        table.ColumnWidths(global::OfficeIMO.OfficeLength.Points(110),global::OfficeIMO.OfficeLength.Points(110));
        table.RowHeights(global::OfficeIMO.OfficeLength.Points(32),global::OfficeIMO.OfficeLength.Points(32));
        table.GetCell(0, 0).Text = "Region";
        table.GetCell(0, 1).Text = "Revenue";
        table.GetCell(1, 0).Text = "North";
        table.GetCell(1, 1).Text = "42";
        table.GetCell(0, 0).FillColor = OfficeColor.Parse("146C94");
        table.GetCell(0, 0).Color = OfficeColor.Parse("FFFFFF");

        PowerPointAutoShape edge = slide.AddRectangle(OfficeIMO.OfficeLength.Points(-12), OfficeIMO.OfficeLength.Points(148), OfficeIMO.OfficeLength.Points(60), OfficeIMO.OfficeLength.Points(48));
        edge.FillColor = OfficeColor.Parse("D7263D");
        edge.StrokeWidth = global::OfficeIMO.OfficeLength.Points(0);

        AssertNativeImageRoute(presentation, format, scale: 1.5D);
        PowerPointSlideVisualInfo snapshot = slide.CreateVisualSnapshot();
        Assert.Contains("Canonical slide", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
        Assert.Contains("Revenue", GetSnapshotPlainText(snapshot), StringComparison.Ordinal);
        Assert.Contains(snapshot.TextSpans, span => span.Text.Contains("Canonical", StringComparison.Ordinal)
            && span.Color == OfficeColor.FromRgb(20, 108, 148));
        OfficeImageExportResult png = slide.ToImage();
        Assert.True(OfficePngReader.TryDecode(png.Bytes, out OfficeRasterImage? image));
        Assert.Equal((427, 240), (image!.Width, image.Height));
        Assert.Equal(OfficeColor.FromRgb(215, 38, 61), image.GetPixel(5, 227));
        Assert.Equal(OfficeColor.FromRgb(255, 249, 232), image.GetPixel(80, 227));
    }

    private static void AssertNativeImageRoute(PowerPointDocument presentation, OfficeImageExportFormat format, double scale = 1D) {
        OfficeImageExportResult actual = presentation.Slides[0].ToImage(new PowerPointImageExportOptions { Format = format, Scale = scale });
        PowerPointSlideVisualInfo snapshot = presentation.Slides[0].CreateVisualSnapshot();
        Assert.Equal(format, actual.Format);
        // Slides are measured in points, so Scale 1 renders 96 pixels per 72 points.
        double pixelsPerPoint = scale * 96D / 72D;
        Assert.Equal(((int)Math.Ceiling(snapshot.Width * pixelsPerPoint), (int)Math.Ceiling(snapshot.Height * pixelsPerPoint)), (actual.Width, actual.Height));
        if (format == OfficeImageExportFormat.Svg) {
            ReadSvgOutput(actual);
        } else {
            Assert.True(OfficeImageReader.TryIdentifyByContent(actual.Bytes, null, out OfficeImageInfo info));
            Assert.Equal((actual.Width, actual.Height), (info.Width, info.Height));
        }
    }

    private static OfficeRasterImage ReadSvgOutput(OfficeImageExportResult result) {
        Assert.Equal(OfficeImageExportFormat.Svg, result.Format);
        Assert.True(OfficeSvgDrawingReader.TryRead(result.Bytes, null, out OfficeDrawing? drawing, out int unsupportedFeatures),
            "Exported SVG must be readable by the shared SVG reader.");
        Assert.Equal(0, unsupportedFeatures);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing!, result.Width / drawing!.Width, OfficeColor.White);
        Assert.Equal((result.Width, result.Height), (image.Width, image.Height));
        return image;
    }

}
