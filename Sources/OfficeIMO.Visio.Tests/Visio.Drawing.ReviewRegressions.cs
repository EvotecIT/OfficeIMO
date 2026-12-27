using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Visio.Pdf;
using Xunit;

namespace OfficeIMO.Visio.Tests;

public sealed class VisioDrawingReviewRegressionTests {
    [Theory]
    [InlineData("edge")]
    [InlineData("rotated")]
    [InlineData("route")]
    [InlineData("arrow")]
    public void EdgeCrossingArtworkKeepsItsVisiblePartInPdf(string kind) {
        VisioDocument source = VisioDocument.Create(); source.UseMastersByDefault = false;
        VisioPage page = source.AddPage("Edge", OfficeLength.Inches(3), OfficeLength.Inches(2));
        if (kind is "edge" or "rotated") {
            var shape = page.AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(0, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, page.DefaultUnit)));
            shape.FillColor = OfficeColor.Red;
            if (kind == "rotated") shape.Angle = .5;
        } else {
            var connector = page.AddConnector("route", new OfficePoint(kind == "route" ? -.5 : 1, 0), new OfficePoint(2, 0));
            connector.LineWeight = .05;
            if (kind == "arrow") connector.EndArrow = OfficeLineMarkerKind.Triangle;
        }
        foreach (VisioDocument document in Reopened(source)) {
            byte[] before = document.ToVdx().Value;
            OfficeDrawing drawing = document.ToDrawingsResult().Value[0];
            Assert.Contains("path", OfficeDrawingSvgExporter.ToSvg(drawing, 1, OfficeSvgSizeUnit.Point));
            byte[] png = drawing.ToImage(new OfficeImageExportOptions { Format = OfficeImageExportFormat.Png, BackgroundColor = OfficeColor.White }).Bytes;
            Assert.True(OfficeRasterImageDecoder.TryDecode(png, out OfficeRasterImage? raster));
            int ink = 0;
            for (int y = 0; y < raster!.Height; y++) for (int x = 0; x < raster.Width; x++) {
                OfficeColor color = raster.GetPixel(x, y);
                if (Math.Min(color.R, Math.Min(color.G, color.B)) < 180) ink++;
            }
            Assert.True(ink > 70, $"The visible {kind} artwork was lost during raster projection.");
            byte[] pdf = document.ToPdf(new VisioPdfExportOptions { Mode = VisioPdfProjectionMode.DiagramPages }).ToBytes();
            Assert.Equal(new OfficePageSize(OfficeLength.Points(216D), OfficeLength.Points(144D)), Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(pdf)).Pages).GetPageSize());
            Assert.Equal(before, document.ToVdx().Value);
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PdfFontOverridesUseTheSameResourcesForWrappingAndPaintedText(bool widePdf) {
        byte[] narrow = ManagedTextShapingTestAssets.CreateFont('A');
        byte[] wide = WithWideAdvances(narrow);
        VisioDocument document = VisioDocument.Create(); document.UseMastersByDefault = false;
        var shape = document.AddPage("Font override").AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.5, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(.0025, VisioMeasurementUnit.Inches)), "AAAAAAAAAA");
        // The block is as wide as the word in the narrow font, and the wide font needs several lines for it.
        shape.TextStyle = new VisioTextStyle { FontSize = OfficeLength.Points(6), FontFamily = "Arial", LeftMargin = OfficeLength.Inches(0), RightMargin = OfficeLength.Inches(0), TopMargin = OfficeLength.Inches(0), BottomMargin = OfficeLength.Inches(0) };
        var drawingOptions = new VisioDrawingOptions(); drawingOptions.Fonts.Add("Arial", widePdf ? narrow : wide);
        var pdfOptions = new PdfCreateOptions().RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Arial", widePdf ? wide : narrow));
        OfficeConversionReport resultReport = null!;
        var result = document.ToPdf(new VisioPdfExportOptions {
            Mode = VisioPdfProjectionMode.DiagramPages, DrawingOptions = drawingOptions, PdfOptions = pdfOptions,
            OnReport = r => resultReport = r
        });
        string text = PdfDocument.Load(new System.IO.MemoryStream(result.ToBytes())).ExtractText();
        Assert.Equal(!widePdf, text.Contains("AAAAAAAAAA"));
        Assert.Equal(10, text.Count(character => character == 'A'));
        Assert.DoesNotContain(resultReport.Diagnostics, d => d.Code == "VISIO_DRAWING_TEXT_CLIPPED");
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PdfTextPreflightLetsTheEffectiveShapingProviderObserveCancellation(bool pdfProvider) {
        using var cancellation = new CancellationTokenSource();
        var provider = new CancellingProvider(cancellation);
        var document = VisioDocument.Create(); document.UseMastersByDefault = false;
        document.AddPage("Cancellation").AddRectangleAtPin(OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(2, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), OfficeLength.Inches(VisioMeasurementUnitExtensions.ToInches(1, VisioMeasurementUnit.Inches)), "A").TextStyle = new VisioTextStyle { FontFamily = "Arial" };
        var drawingOptions = new VisioDrawingOptions { TextShapingProvider = pdfProvider ? null : provider };
        drawingOptions.Fonts.Add("Arial", ManagedTextShapingTestAssets.CreateFont('A'));
        var options = new VisioPdfExportOptions {
            Mode = VisioPdfProjectionMode.DiagramPages, DrawingOptions = drawingOptions,
            PdfOptions = new PdfCreateOptions { TextShapingProvider = pdfProvider ? provider : null }
        };
        Assert.ThrowsAny<OperationCanceledException>(() => document.ToPdf(options, cancellation.Token));
        Assert.Equal(cancellation.Token, provider.ObservedToken);
        Assert.False(provider.ReturnedAfterCancellation);
    }

    private sealed class CancellingProvider(CancellationTokenSource source) : IOfficeTextShapingProvider {
        internal CancellationToken ObservedToken { get; private set; }
        internal bool ReturnedAfterCancellation { get; private set; }
        public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) {
            ObservedToken = request.CancellationToken;
            source.Cancel();
            request.CancellationToken.ThrowIfCancellationRequested();
            ReturnedAfterCancellation = true;
            return null;
        }
    }

    private static IEnumerable<VisioDocument> Reopened(VisioDocument source) {
        yield return source;
        yield return VisioLegacyRoutes.LoadXml(new MemoryStream(source.ToVdx().Value)).Value;
        yield return VisioDocument.Load(new MemoryStream(source.ToBytes()));
    }

    private static byte[] WithWideAdvances(byte[] source) {
        byte[] bytes = (byte[])source.Clone();
        int U16(int offset) => bytes[offset] * 256 + bytes[offset + 1];
        int U32(int offset) => checked((int)((uint)bytes[offset] << 24 | (uint)bytes[offset + 1] << 16 | (uint)bytes[offset + 2] << 8 | bytes[offset + 3]));
        int metrics = 0, count = 0;
        for (int i = 0; i < U16(4); i++) {
            int entry = 12 + i * 16;
            string name = Encoding.ASCII.GetString(bytes, entry, 4);
            if (name == "hmtx") metrics = U32(entry + 8);
            if (name == "hhea") count = U16(U32(entry + 8) + 34);
        }
        Assert.True(metrics > 0 && count > 0);
        for (int i = 0; i < count; i++) { bytes[metrics + i * 4] = 7; bytes[metrics + i * 4 + 1] = 208; }
        return bytes;
    }
}
