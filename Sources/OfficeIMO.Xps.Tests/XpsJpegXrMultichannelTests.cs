using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using Xunit;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsJpegXrMultichannelTests {
    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void MultichannelProfilesPreserveChannelsAndAlphaAcrossPackageSvgAndPdf(XpsFormat format) {
        string corpus = Path.Combine(AppContext.BaseDirectory, "Fixtures", "JpegXr");
        foreach (string row in File.ReadLines(Path.Combine(corpus, "nchannel-manifest.csv")).Skip(1)) {
            string[] fields = row.Split(',');
            byte[] profileBytes = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "IccColorCorpus", $"littlecms-{fields[5]}clr-mab.icc"));
            Assert.True(OfficeIccColorProfile.TryCreate(profileBytes, out var profile));
            byte[] encoded = File.ReadAllBytes(Path.Combine(corpus, fields[0]));
            int width = int.Parse(fields[1]), height = int.Parse(fields[2]);
            byte[] expected = JpegXrTestFixture.ConvertDeviceReference(
                File.ReadAllBytes(Path.Combine(corpus, Path.ChangeExtension(fields[0], ".nchannel"))), int.Parse(fields[3]), int.Parse(fields[4]), profile!);
            foreach (bool embedded in new[] { false, true }) {
                var document = XpsDocument.Create(new XpsCreateOptions { Format = format });
                byte[] source = embedded ? JpegXrTestFixture.WithField(encoded, 0x8773, 7, profileBytes) : encoded;
                string imageUri = document.AddResource("Images/source.jxr", source, "image/jxr");
                var page = document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(width * 3), global::OfficeIMO.OfficeLength.Pixels(height * 3))).PlaceImageResource(imageUri, 0, 0, width * 3, height * 3).Page;
                if (!embedded) {
                    string profileUri = document.AddResource("Profiles/source.icc", profileBytes, "application/vnd.ms-color.iccprofile");
                    var markup = page.GetMarkup();
                    markup.Descendants().Single(e => e.Name.LocalName == "ImageBrush").SetAttributeValue("ImageSource",
                        "{ColorConvertedBitmap " + imageUri + " " + profileUri + "}");
                    page.ReplaceMarkup(markup);
                }
                document = XpsDocument.Load(document.ToBytes());
                var svg = document.Pages[0].ToSvg(); Assert.Empty(svg.Diagnostics);
                string data = (string)XDocument.Parse(svg.Svg).Descendants().Single(e => e.Name.LocalName == "image").Attribute("href")!;
                Assert.True(OfficeRasterImageDecoder.TryDecode(Convert.FromBase64String(data.Substring(data.IndexOf(',') + 1)), out var normalized));
                Assert.Equal(expected, normalized!.GetPixels());
                if (!embedded && width == 35 && fields[0].Contains("frequency", StringComparison.Ordinal)) {
                    var pdfPage = Assert.Single(PdfDocument.Load(new System.IO.MemoryStream(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).Pages);
                    var raster = OfficeDrawingRasterRenderer.Render(pdfPage.ToDrawing(), scale: 4D / 3D, background: OfficeColor.White);
                    for (int y = 0; y < height; y++) for (int x = 0; x < width; x++) {
                        int offset = (y * width + x) * 4;
                        int Composite(int c) => (expected[offset + c] * expected[offset + 3] + 255 * (255 - expected[offset + 3]) + 127) / 255;
                        var pixel = raster.GetPixel(x * 3 + 1, y * 3 + 1);
                        Assert.InRange(Math.Abs(pixel.R - Composite(0)), 0, 1);
                        Assert.InRange(Math.Abs(pixel.G - Composite(1)), 0, 1);
                        Assert.InRange(Math.Abs(pixel.B - Composite(2)), 0, 1);
                    }
                }
            }
        }
    }

    [Fact]
    public void UnprofiledMultichannelReportsItsMissingColorContract() {
        var document = XpsDocument.Create();
        byte[] encoded = File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "JpegXr", "n8-8-frequency-a0.jxr"));
        string uri = document.AddResource("Images/source.jxr", encoded, "image/jxr");
        var page = document.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(35), global::OfficeIMO.OfficeLength.Pixels(33))).PlaceImageResource(uri, 0, 0, 35, 33).Page;
        Assert.Throws<NotSupportedException>(() => page.ToSvg());
        var svg = page.ToSvg(new OfficeIMO.OfficeImageExportOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });
        Assert.Contains(svg.Diagnostics, d => d.Contains("N-channel image requires a usable ICC profile", StringComparison.Ordinal));
    }
}
