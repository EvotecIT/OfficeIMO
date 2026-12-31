using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsTiffJpegTests {
    [Theory]
    [InlineData("TiffJpegChromaPrecision", 0, 0)]
    [InlineData("TiffJpegArithmeticMultiscan", 35, 19)]
    [InlineData("TiffJpegArithmeticExtra", 35, 19)]
    [InlineData("TiffJpegArithmeticLosslessChroma", 35, 19)]
    [InlineData("TiffJpegArithmeticLosslessColor", 35, 19)]
    [InlineData("TiffJpegArithmetic12", 35, 19)]
    [InlineData("TiffJpegArithmeticAlpha", 35, 19)]
    [InlineData("TiffJpegArithmeticLowAlpha", 35, 19)]
    [InlineData("TiffJpegLegacy", 0, 0)]
    [InlineData("TiffJpegChroma16", 0, 0)]
    [InlineData("TiffJpegLossless12", 35, 19)]
    [InlineData("TiffJpegLossless16", 35, 19)]
    [InlineData("TiffJpegLossless", 35, 19)]
    [InlineData("TiffExtraSamples", 0, 0)]
    [InlineData("TiffJpegLowAlpha", 35, 19)]
    [InlineData("TiffJpegAlpha", 35, 19)]
    [InlineData("TiffJpegExtended", 35, 19)]
    [InlineData("TiffJpeg", 35, 19)]
    [InlineData("TiffJpegPlanar", 67, 35)]
    [InlineData("TiffJpegCosited", 0, 0)]
    public void JpegTiffResourcesRetainRasterSvgAndPdfPaint(string folder, int width, int height) {
        string corpus = Path.Combine(AppContext.BaseDirectory, "Fixtures", folder);
        bool hasAlphaCorpus = folder == "TiffJpegArithmeticMultiscan" || folder == "TiffJpegArithmeticExtra" || folder == "TiffJpegArithmeticLosslessChroma" || folder == "TiffJpegArithmeticLosslessColor" || folder == "TiffJpegArithmetic12" || folder == "TiffJpegArithmeticAlpha" || folder == "TiffJpegArithmeticLowAlpha" || folder == "TiffJpegAlpha" || folder == "TiffJpegLowAlpha" || folder == "TiffExtraSamples" || folder == "TiffJpegLossless" || (folder == "TiffJpegLossless16" || folder == "TiffJpegLossless12");
        // The pictures of a set take turns between the two formats, which only differ in the markup around them.
        var format = XpsFormat.OpenXps;
        foreach (string row in File.ReadLines(Path.Combine(corpus, "manifest.csv")).Skip(1)) {
            string[] fields = row.Split(',');
            format = format == XpsFormat.Xps ? XpsFormat.OpenXps : XpsFormat.Xps;
            if (folder == "TiffJpegChroma16" || folder == "TiffJpegChromaPrecision") { width = int.Parse(fields[1]); height = int.Parse(fields[2]); fields[0] += ".tif"; }
            if (folder == "TiffJpegLegacy") { width = int.Parse(fields[1]); height = int.Parse(fields[2]); }
            if (folder == "TiffExtraSamples") { width = int.Parse(fields[5]); height = int.Parse(fields[6]); }
            if (folder == "TiffJpegCosited") { width = int.Parse(fields[7]); height = int.Parse(fields[8]); }
            var document = XpsDocument.Create(new XpsCreateOptions { Format = format });
            string resource = document.AddResource("Images/source.tif", File.ReadAllBytes(Path.Combine(corpus, fields[0])), "image/tiff");
            document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(width * 3), global::OfficeIMO.OfficeLength.Pixels(height * 3))).PlaceImageResource(resource, 0, 0, width * 3, height * 3);
            bool isCmyk = folder == "TiffJpegLegacy" ? fields[3] == "5" :
                (folder == "TiffJpeg" || folder == "TiffJpegExtended" || hasAlphaCorpus) && fields[1] == "5";
            if (isCmyk) {
                var originalPage = document.Pages[0];
                Assert.Throws<NotSupportedException>(() => originalPage.ToDrawing());
                byte[] profile = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IccColorCorpus", "littlecms-cmyk-lut.icc"));
                string profileUri = document.AddResource("Profiles/source.icc", profile, "application/vnd.ms-color.iccprofile");
                var markup = originalPage.GetMarkup();
                markup.Descendants().Single(e => e.Name.LocalName == "ImageBrush").SetAttributeValue("ImageSource",
                    "{ColorConvertedBitmap " + resource + " " + profileUri + "}");
                originalPage.ReplaceMarkup(markup);
            }
            var page = XpsDocument.Load(document.ToBytes()).Pages[0];
            var pageDrawing = page.ToDrawing();
            if (hasAlphaCorpus) {
                Assert.True(OfficeTiffCodec.TryDecode(File.ReadAllBytes(Path.Combine(corpus, fields[0])), out var source));
                var transparent = OfficeDrawingRasterRenderer.Render(pageDrawing);
                for (int ay = 0; ay < height; ay++) for (int ax = 0; ax < width; ax++)
                    Assert.Equal(source!.GetPixel(ax, ay).A, transparent.GetPixel(ax * 3 + 1, ay * 3 + 1).A);
            }
            var svg = page.ToSvg();
            Assert.Empty(svg.Diagnostics);
            Assert.True(OfficeSvgDrawingReader.TryRead(Encoding.UTF8.GetBytes(svg.Svg), out var drawing));
            var pdfDrawing = PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).Pages[0].ToDrawing();
            foreach (var background in (folder == "TiffJpegArithmeticMultiscan" || folder == "TiffJpegArithmeticExtra" || folder == "TiffJpegArithmeticLosslessChroma" || folder == "TiffJpegArithmeticLosslessColor" || folder == "TiffJpegArithmetic12" || folder == "TiffJpegArithmeticLowAlpha" || folder == "TiffJpegLowAlpha" || folder == "TiffExtraSamples" || folder == "TiffJpegLossless" || (folder == "TiffJpegLossless16" || folder == "TiffJpegLossless12")) ? new[] { OfficeColor.White, OfficeColor.Black } : new[] { OfficeColor.White }) {
                var native = OfficeDrawingRasterRenderer.Render(pageDrawing, background: background);
                var svgImage = OfficeDrawingRasterRenderer.Render(drawing!, background: background);
                var pdfImage = OfficeDrawingRasterRenderer.Render(pdfDrawing, scale: 4D / 3D, background: background);
                for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) {
                    var expected = native.GetPixel(x * 3 + 1, y * 3 + 1);
                    foreach (var image in new[] { svgImage, pdfImage }) {
                        var actual = image.GetPixel(x * 3 + 1, y * 3 + 1);
                        Assert.True(Math.Abs(actual.R - expected.R) <= 1 && Math.Abs(actual.G - expected.G) <= 1 &&
                            Math.Abs(actual.B - expected.B) <= 1 && actual.A == 255, $"{fields[0]} at {x},{y}");
                    }
                }
            }
        }
    }
}
