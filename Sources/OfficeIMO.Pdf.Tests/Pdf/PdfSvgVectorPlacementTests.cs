using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfSvgVectorPlacementTests {
    private const string Logo = "<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 40 20'>" +
        "<defs><linearGradient id='g'><stop offset='0' stop-color='#ff0000'/><stop offset='1' stop-color='#ff0000'/></linearGradient></defs>" +
        "<rect width='20' height='20' fill='url(#g)'/><rect x='20' width='20' height='20' fill='blue' fill-opacity='1'/></svg>";

    [Theory]
    [InlineData(0D, false, OfficeImageFit.Stretch)]
    [InlineData(90D, false, OfficeImageFit.Stretch)]
    [InlineData(0D, true, OfficeImageFit.Contain)]
    [InlineData(0D, false, OfficeImageFit.Cover)]
    public void FlowSvgImageUsesTheRasterImagePlacementContract(double rotation, bool flip, OfficeImageFit fit) {
        byte[] svg = Encoding.UTF8.GetBytes(Logo);
        var pixels = new OfficeRasterImage(40, 20, OfficeColor.Red);
        for (int y = 0; y < 20; y++)
            for (int x = 20; x < 40; x++) pixels.SetPixel(x, y, OfficeColor.Blue);
        byte[] raster = OfficePngWriter.Encode(pixels);
        byte[] Export(byte[] bytes) => PdfDocument.Create(PageOptions(120D, 120D)).Image(bytes, 60D, 30D, OfficeAlignment.Center,
            style: new PdfImageStyle { Fit = fit, Rotation = rotation, HorizontalFlip = flip,
                Crop = new OfficeImageSourceCrop(.25D, 0D, 0D, 0D) }).ToBytes();

        byte[] pdf = Export(svg);

        Assert.Empty(PdfDocument.Load(pdf).Reader.Images());
        OfficeRasterImage actual = OfficeDrawingRasterRenderer.Render(PdfReadDocument.Open(pdf).Pages[0].ToDrawing(), background: OfficeColor.White);
        OfficeRasterImage expected = OfficeDrawingRasterRenderer.Render(PdfReadDocument.Open(Export(raster)).Pages[0].ToDrawing(), background: OfficeColor.White);
        for (int y = 4; y < 116; y += 4) {
            for (int x = 4; x < 116; x += 4) {
                OfficeColor color = expected.GetPixel(x, y);
                // Compare interiors. Raster interpolation and vector edge coverage differ.
                if (color != expected.GetPixel(x - 2, y) || color != expected.GetPixel(x + 2, y) ||
                    color != expected.GetPixel(x, y - 2) || color != expected.GetPixel(x, y + 2)) continue;
                Assert.Equal(color, actual.GetPixel(x, y));
            }
        }
    }

    [Fact]
    public void RepeatedSvgImageIsWrittenOnceAsASharedForm() {
        const int pages = 4;
        // Separate arrays with equal SVG, as converters produce when they read the same picture again.
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false });
        document.Header(header => header.Image(Encoding.UTF8.GetBytes(Logo), OfficeLength.Points(40), OfficeLength.Points(20), new PdfImageStyle { AltText = "Header logo" }));
        for (int page = 0; page < pages; page++) {
            if (page > 0) document.PageBreak();
            document.Paragraph(paragraph => paragraph.AddText("Page " + (page + 1)));
            document.Image(Encoding.UTF8.GetBytes(Logo), 80D, 40D, "Body logo");
        }

        byte[] pdf = document.ToBytes();
        string raw = Encoding.GetEncoding("ISO-8859-1").GetString(pdf);

        Assert.Equal(pages, PdfReadDocument.Open(pdf).Pages.Count);
        Assert.Empty(PdfDocument.Load(pdf).Reader.Images());
        Assert.Single(Regex.Matches(raw, @"/Subtype /Form /FormType 1 /BBox \[0 0 40 20\]"));
        Assert.Equal(2 * pages, Regex.Matches(raw, @"/Sv1 Do").Count);
        // Each placement keeps its own alternative text around the shared drawing.
        Assert.Equal(pages, Regex.Matches(raw, "/Figure << /Alt <" + Hex("Body logo") + ">").Count);
        Assert.Equal(pages, Regex.Matches(raw, "/Figure << /Alt <" + Hex("Header logo") + ">").Count);
    }

    [Fact]
    public void InlineSvgImageWithTextStaysVector() {
        byte[] badge = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='60' height='20'>" +
            "<rect width='60' height='20' fill='#008000'/><text x='8' y='14' font-size='11' fill='#ffffff'>build</text></svg>");

        byte[] pdf = PdfDocument.Create(PageOptions(200D, 60D))
            .Paragraph(paragraph => {
                paragraph.AddText("Status ");
                paragraph.AddInlineImage(badge, OfficeLength.Points(60), OfficeLength.Points(20), "Build passing");
            })
            .ToBytes();

        Assert.Empty(PdfDocument.Load(pdf).Reader.Images());
        Assert.Contains("Status", PdfReadDocument.Open(pdf).ExtractText());
        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(PdfReadDocument.Open(pdf).Pages[0].ToDrawing(), background: OfficeColor.White);
        int green = 0;
        for (int y = 0; y < page.Height; y++)
            for (int x = 0; x < page.Width; x++)
                if (page.GetPixel(x, y) == OfficeColor.FromRgb(0, 128, 0)) green++;
        Assert.True(green > 400, "The badge background was not drawn: " + green);
    }

    [Fact]
    public void RepeatedSvgImageWithTransparencyGroupsIsWrittenOnceAsASharedForm() {
        // A group inside a translucent group, and a masked one: blue covers red before both are blended with the page.
        const string groups = "<svg xmlns='http://www.w3.org/2000/svg' width='40' height='20'>" +
            "<mask id='m' mask-type='alpha' maskUnits='userSpaceOnUse' x='0' y='0' width='40' height='20'><rect width='30' height='20' fill='black'/></mask>" +
            "<g opacity='.5'><rect width='20' height='20' fill='red'/><g opacity='.999'><rect x='10' width='10' height='20' fill='blue'/></g></g>" +
            "<g mask='url(#m)'><rect x='20' width='20' height='20' fill='lime'/></g></svg>";
        PdfCreateOptions options = PageOptions(40D, 60D);
        options.CompressContentStreams = false;

        // Saving with the default policy refuses any loss, so the picture is complete.
        byte[] pdf = PdfDocument.Create(options).Image(Encoding.UTF8.GetBytes(groups), 40D, 20D).Image(Encoding.UTF8.GetBytes(groups), 40D, 20D).ToBytes();
        string raw = Encoding.GetEncoding("ISO-8859-1").GetString(pdf);

        Assert.Empty(PdfDocument.Load(pdf).Reader.Images());
        Assert.Equal(2, Regex.Matches(raw, "/Sv1 Do").Count);
        Assert.DoesNotContain("%OIMO_", raw, StringComparison.Ordinal);
        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(PdfReadDocument.Open(pdf).Pages[0].ToDrawing(), background: OfficeColor.White);
        foreach (int y in new[] { 10, 30 }) {
            AssertNear(OfficeColor.FromRgb(255, 128, 128), page.GetPixel(5, y));
            AssertNear(OfficeColor.FromRgb(128, 128, 255), page.GetPixel(15, y));
            AssertNear(OfficeColor.FromRgb(0, 255, 0), page.GetPixel(25, y));
            AssertNear(OfficeColor.White, page.GetPixel(35, y));
        }
    }

    [Fact]
    public void SvgPictureWithABitmapKeepsItsTextAndShapesAsVectors() {
        string bitmap = System.Convert.ToBase64String(OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.Red)));
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='400' height='200'><rect width='400' height='200' fill='blue'/>" +
            "<image x='200' y='0' width='200' height='200' href='data:image/png;base64," + bitmap + "'/><text x='20' y='80' font-size='40' fill='white'>Label</text></svg>");

        // Saving with the default policy refuses any loss, so the picture is complete.
        byte[] pdf = PdfDocument.Create(PageOptions(100D, 50D)).Image(svg, 100D, 50D).ToBytes();

        Assert.Single(PdfDocument.Load(pdf).Reader.Images());
        Assert.Contains("Label", PdfReadDocument.Open(pdf).ExtractText());
        OfficeRasterImage page = OfficeDrawingRasterRenderer.Render(PdfReadDocument.Open(pdf).Pages[0].ToDrawing(), background: OfficeColor.White);
        Assert.Equal(OfficeColor.Blue, page.GetPixel(25, 40));
        Assert.Equal(OfficeColor.Red, page.GetPixel(75, 25));
    }

    [Fact]
    public void SvgTextInAnEmbeddedFontKeepsItsRasterAppearance() {
        byte[] font = File.ReadAllBytes(Path.Combine(RepositoryTestPaths.Find(), "Sources/OfficeIMO.Drawing.Tests/TestAssets/OpenSans-Bold.ttf"));
        byte[] svg = Encoding.UTF8.GetBytes("<svg xmlns='http://www.w3.org/2000/svg' width='80' height='30'><style>" +
            "@font-face{font-family:'Embedded';src:url(data:font/ttf;base64," + System.Convert.ToBase64String(font) + ") format('truetype');}" +
            "</style><text x='4' y='22' font-family='Embedded' font-size='18'>Logo</text></svg>");
        var report = new PdfConversionReport();

        byte[] pdf = PdfDocument.Create(PageOptions(200D, 60D).ReportDiagnosticsTo(report)).Image(svg, 80D, 30D)
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });

        // The PDF text writer cannot use the SVG's own face, so the drawing keeps its look as a raster.
        Assert.Single(PdfDocument.Load(pdf).Reader.Images());
        Assert.Contains(report.Warnings, warning => warning.Code == "svg-image-raster-fallback");
    }

    private static void AssertNear(OfficeColor expected, OfficeColor actual) {
        Assert.InRange(actual.R, expected.R - 3, expected.R + 3);
        Assert.InRange(actual.G, expected.G - 3, expected.G + 3);
        Assert.InRange(actual.B, expected.B - 3, expected.B + 3);
    }

    private static string Hex(string text) {
        var hex = new StringBuilder();
        foreach (byte value in Encoding.ASCII.GetBytes(text)) hex.Append(value.ToString("X2", System.Globalization.CultureInfo.InvariantCulture));
        return hex.ToString();
    }

    private static PdfCreateOptions PageOptions(double width, double height) => new PdfCreateOptions { PageSetup = {
        Size = new OfficePageSize(OfficeLength.Points(width), OfficeLength.Points(height)),
        Margins = { Left = OfficeLength.Points(0D), Right = OfficeLength.Points(0D), Top = OfficeLength.Points(0D), Bottom = OfficeLength.Points(0D) }
    } };
}
