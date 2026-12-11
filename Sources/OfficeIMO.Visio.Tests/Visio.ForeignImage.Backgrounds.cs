using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public partial class VisioForeignImageRenderingTests {
    [Fact]
    public void BackgroundCropMirroringAndPhysicalScaleAgreeAcrossRasterSvgAndDrawingAfterReopening() {
        using var input = Fixture();
        XDocument xml = XDocument.Load(input);
        XElement foreign = xml.Descendants(Ns + "Foreign").Single();
        foreign.Element(Ns + "ImgOffsetX")!.Value = "-1";
        foreign.Element(Ns + "ImgWidth")!.Value = "4";
        xml.Descendants(Ns + "XForm").Single().Add(new XElement(Ns + "FlipX", "1"));
        VisioDocument source = Load(xml);
        VisioPage background = source.Pages[0];
        background.PageScale = new VisioScaleSetting(.5, VisioMeasurementUnit.Inches);
        source.AddPage("Foreground", OfficeLength.Inches(4), OfficeLength.Inches(3)).BackgroundPage(background);
        foreach (VisioDocument document in new[] { source,
            VisioDocument.LoadLegacyXml(new MemoryStream(source.ToLegacyXmlResult().Value)).Value,
            VisioDocument.Load(new MemoryStream(source.ToBytes())) }) {
            byte[] before = document.ToLegacyXmlResult().Value;
            var options = new VisioImageExportOptions { Scale = 0.75D, Supersampling = 1, Content = VisioImageContent.All & ~(VisioImageContent.ShapeText | VisioImageContent.StencilArtwork) };
            OfficeRasterImage reference = DecodeBackground(document.Pages[0].ToImage(options).Bytes);
            OfficeRasterImage native = DecodeBackground(document.Pages[1].ToImage(options).Bytes);
            OfficeRasterImage drawing = DecodeBackground(OfficeDrawingRasterRenderer.ToPng(document.Pages[1].ToDrawing().Value, background: OfficeColor.White));
            byte[] svgBytes = Encoding.UTF8.GetBytes(document.Pages[1].ToSvgText(new VisioImageExportOptions { Scale = 0.75D, Content = VisioImageContent.All & ~VisioImageContent.ShapeText }));
            Assert.True(VisioSvgPreviewRasterizer.TryRasterize(svgBytes, null, null, null, null, null, null, null, default, out OfficeRasterImage? svg));
            foreach ((int x, int y) in new[] { (54, 54), (90, 54), (54, 90), (90, 90) }) {
                Assert.Equal(reference.GetPixel(x, y), native.GetPixel(x, y + 72));
                Assert.Equal(reference.GetPixel(x, y), drawing.GetPixel(x, y + 72));
                Assert.Equal(reference.GetPixel(x, y), svg!.GetPixel(x, y + 72));
            }
            Assert.Throws<InvalidDataException>(() => document.ToDrawings(new VisioDrawingOptions { MaximumTotalImagePixels = 16 * 16 }));
            Assert.Equal(before, document.ToLegacyXmlResult().Value);
        }
    }

    private static OfficeRasterImage DecodeBackground(byte[] bytes) {
        Assert.True(OfficeRasterImageDecoder.TryDecode(bytes, out OfficeRasterImage? image)); return image!;
    }
}
