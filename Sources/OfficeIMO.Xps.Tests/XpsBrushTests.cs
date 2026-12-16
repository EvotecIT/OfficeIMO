using System.Xml.Linq;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsBrushTests {
    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void ResourceKeysUseTheNativeDialectNamespace(XpsFormat format) {
        var doc = XpsDocument.Create(new XpsCreateOptions { Format = format }); var page = doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(100))); var markup = page.GetMarkup(); var ns = markup.Name.Namespace;
        markup.Add(new XElement(ns + "FixedPage.Resources", new XElement(ns + "ResourceDictionary",
            new XElement(ns + "SolidColorBrush", new XAttribute(XName.Get("Key", ns.NamespaceName + "/resourcedictionary-key"), "brush"), new XAttribute("Color", "#FF123456")))),
            new XElement(ns + "Path", new XAttribute("Data", "M0,0H50V50H0Z"), new XAttribute("Fill", "{StaticResource brush}")));
        page.ReplaceMarkup(markup); Assert.True(page.ToSvg().IsComplete); Assert.Contains("#123456", page.ToSvg().Svg);
    }
    [Fact]
    public void EarlyMicrosoftImageBrushFillSpellingRetainsNativeCoverage() {
        var doc = XpsBrushFixtures.Create("image-None", XpsFormat.Xps); var page = doc.Pages[0];
        var markup = page.GetMarkup(); var brush = markup.Descendants(markup.Name.Namespace + "ImageBrush").Single();
        brush.SetAttributeValue("Stretch", "Fill"); page.ReplaceMarkup(markup);
        var raster = Raster(page);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(12, 12)); Assert.Equal(OfficeColor.Blue, raster.GetPixel(27, 12));
        Assert.Equal(OfficeColor.Green, raster.GetPixel(12, 27));
        brush.SetAttributeValue("Stretch", "Uniform"); page.ReplaceMarkup(markup);
        Assert.Throws<NotSupportedException>(() => page.ToSvg());
    }
    [Theory]
    [InlineData("image-Tile", false)]
    [InlineData("image-FlipX", true)]
    [InlineData("image-FlipY", false)]
    [InlineData("image-FlipXY", true)]
    [InlineData("visual-Tile", false)]
    [InlineData("visual-FlipX", true)]
    [InlineData("visual-FlipY", false)]
    [InlineData("visual-FlipXY", true)]
    public void TilesRepeatWithNativeFlipParity(string scenario, bool flipped) {
        var page = XpsBrushFixtures.Create(scenario).Pages[0];
        var raster = Raster(page);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(15, 15));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(25, 15));
        Assert.Equal(flipped ? OfficeColor.Blue : OfficeColor.Red, raster.GetPixel(35, 15));
        Assert.Equal(flipped ? OfficeColor.Red : OfficeColor.Blue, raster.GetPixel(45, 15));
        Assert.Equal(OfficeColor.Green, raster.GetPixel(15, 25));
        bool flipY = scenario.EndsWith("FlipY", StringComparison.Ordinal) || scenario.EndsWith("FlipXY", StringComparison.Ordinal);
        Assert.Equal(flipY ? OfficeColor.Green : OfficeColor.Red, raster.GetPixel(15, 35));
    }
    [Theory]
    [InlineData("image-None")]
    [InlineData("visual-None")]
    public void NonTiledBrushOnlyPaintsItsViewport(string scenario) {
        var raster = Raster(XpsBrushFixtures.Create(scenario).Pages[0]);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(15, 15));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(25, 15));
        Assert.NotEqual(OfficeColor.Red, raster.GetPixel(35, 15));
    }
    [Theory]
    [InlineData("image-None", XpsFormat.Xps)]
    [InlineData("visual-None", XpsFormat.Xps)]
    [InlineData("image-None", XpsFormat.OpenXps)]
    [InlineData("visual-None", XpsFormat.OpenXps)]
    public void NonTiledBrushStrokesUseNativeCoverage(string scenario, XpsFormat format) {
        var doc = XpsBrushFixtures.Create(scenario, format); var page = doc.Pages[0];
        var xml = page.GetMarkup(); var ns = xml.Name.Namespace; var path = xml.Elements().Single();
        path.SetAttributeValue("Data", "M15,15H45V45H15Z");
        path.SetAttributeValue("Fill", "#FFFFFFFF"); path.SetAttributeValue("StrokeThickness", "10");
        var brushProperty = path.Element(ns + "Path.Fill")!; brushProperty.Name = ns + "Path.Stroke";
        var brush = brushProperty.Elements().Single(); brush.SetAttributeValue("Viewport", "10,10,40,40");
        page.ReplaceMarkup(xml);
        var raster = Raster(XpsDocument.Load(doc.ToBytes()).Pages[0]);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(20, 15));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(40, 15));
        Assert.Equal(OfficeColor.Green, raster.GetPixel(20, 45));
        Assert.Equal(OfficeColor.White, raster.GetPixel(30, 30));
        Assert.NotEqual(OfficeColor.Red, raster.GetPixel(5, 15));
        Assert.NotEmpty(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        // Brush opacity is applied once at joins, and transforms move both tile
        // and coverage with the path while retaining its unpainted interior.
        path.SetAttributeValue("RenderTransform", "1,0,0,1,20,10"); brush.SetAttributeValue("Opacity", "0.5");
        page.ReplaceMarkup(xml); raster = Raster(page);
        var corner = raster.GetPixel(32, 22);
        Assert.True((corner.A >= 126 && corner.A <= 129) || (corner.A == 255 && corner.G >= 126 && corner.G <= 129), $"Corner RGBA: {corner.R},{corner.G},{corner.B},{corner.A}");
        Assert.Equal(OfficeColor.White, raster.GetPixel(50, 40));
        path.SetAttributeValue("StrokeDashArray", "2 1"); page.ReplaceMarkup(xml); raster = Raster(page);
        Assert.InRange(raster.GetPixel(42, 22).G, (byte)126, (byte)129);
        Assert.Equal(OfficeColor.White, raster.GetPixel(60, 22));
    }
    [Fact]
    public void DocumentPageWithManySmallBrushStrokesUsesLocalCoverageSurfaces() {
        var doc = XpsBrushFixtures.Create("visual-None"); var page = doc.Pages[0]; var xml = page.GetMarkup(); var ns = xml.Name.Namespace;
        xml.SetAttributeValue("Width", "816"); xml.SetAttributeValue("Height", "1056");
        var path = xml.Elements().Single(); path.SetAttributeValue("Data", "M10,10H30V30H10Z"); path.SetAttributeValue("StrokeThickness", "5");
        path.Element(ns + "Path.Fill")!.Name = ns + "Path.Stroke";
        for (int i = 1; i < 30; i++) { var copy = new XElement(path); copy.SetAttributeValue("RenderTransform", "1,0,0,1,0," + i * 30); xml.Add(copy); }
        page.ReplaceMarkup(xml); Assert.NotNull(page.ToDrawing()); Assert.NotEmpty(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }
    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void GradientTransformSurvivesPackageAndPdfConversion(XpsFormat format) {
        var doc = XpsDocument.Load(XpsBrushFixtures.Create("gradient", format).ToBytes());
        var raster = Raster(doc.Pages[0]);
        Assert.True(raster.GetPixel(21, 40).R > raster.GetPixel(59, 40).R);
        Assert.True(raster.GetPixel(59, 40).B > raster.GetPixel(21, 40).B);
        Assert.NotEmpty(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }
    [Theory]
    [InlineData("mask")]
    [InlineData("mask-transformed")]
    public void OpacityMasksUseAlphaAndFollowTheLocalCoordinateSpace(string scenario) {
        var raster = Raster(XpsBrushFixtures.Create(scenario).Pages[0]);
        // Black is opaque in an alpha mask; a luminosity mask would erase both samples.
        Assert.True(raster.GetPixel(90, 40).R > 200);
        Assert.True(raster.GetPixel(10, 40).G > raster.GetPixel(90, 40).G || raster.GetPixel(10, 40).A < raster.GetPixel(90, 40).A);
    }
    [Theory]
    [InlineData("image-mask")]
    [InlineData("visual-mask")]
    public void TiledBrushMasksUseBrushAlpha(string scenario) {
        var raster = Raster(XpsBrushFixtures.Create(scenario).Pages[0]);
        foreach (int y in new[] { 15, 25 }) {
            var pixel = raster.GetPixel(15, y);
            Assert.True((pixel.A >= 126 && pixel.A <= 129) || (pixel.G >= 126 && pixel.G <= 129));
        }
    }
    [Fact]
    public void TileTransformMovesThePatternOrigin() {
        var raster = Raster(XpsBrushFixtures.Create("visual-transformed").Pages[0]);
        Assert.Equal(OfficeColor.Red, raster.GetPixel(20, 20));
        Assert.Equal(OfficeColor.Blue, raster.GetPixel(30, 20));
    }
    [Fact]
    public void VisualBrushReferencesAndCyclesRemainBounded() {
        var doc = XpsBrushFixtures.Create("visual-Tile", XpsFormat.OpenXps); var page = doc.Pages[0]; var xml = page.GetMarkup(); var ns = xml.Name.Namespace;
        XNamespace key = "http://schemas.openxps.org/oxps/v1.0/resourcedictionary-key";
        var brush = xml.Descendants(ns + "VisualBrush").Single(); var visual = brush.Element(ns + "VisualBrush.Visual")!.Elements().Single(); visual.Remove(); visual.SetAttributeValue(key + "Key", "visual");
        brush.Element(ns + "VisualBrush.Visual")!.Remove(); brush.SetAttributeValue("Visual", "{StaticResource visual}");
        xml.AddFirst(new XElement(ns + "FixedPage.Resources", new XElement(ns + "ResourceDictionary", visual))); page.ReplaceMarkup(xml);
        Assert.Equal(OfficeColor.Red, Raster(page).GetPixel(15, 15));
        // A resource visual referencing the same brush must terminate before expansion.
        brush.Remove(); brush.SetAttributeValue(key + "Key", "brush"); xml.Elements().First().Elements().Single().Add(brush);
        visual.Elements().First().SetAttributeValue("Fill", "{StaticResource brush}");
        xml.Elements().Last().SetAttributeValue("Fill", "{StaticResource brush}"); xml.Elements().Last().Elements().Remove(); page.ReplaceMarkup(xml);
        Assert.Throws<InvalidDataException>(() => page.ToSvg());
    }
    [Fact]
    public void CanvasMaskAppliesOnceToOverlappingChildren() {
        var doc = XpsDocument.Create(); var page = doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(80), global::OfficeIMO.OfficeLength.Pixels(60))); var xml = page.GetMarkup(); var ns = xml.Name.Namespace;
        XElement Path() => new(ns + "Path", new XAttribute("Data", "M10,10H60V50H10Z"), new XAttribute("Fill", "#FFFF0000"));
        xml.Add(new XElement(ns + "Canvas", new XAttribute("OpacityMask", "#80000000"), Path(), Path())); page.ReplaceMarkup(xml);
        var pixel = Raster(page).GetPixel(30, 30);
        Assert.True((pixel.A >= 126 && pixel.A <= 129) || (pixel.G >= 126 && pixel.G <= 129));
    }

    [Fact]
    public void GroupOpacityAndMaskComposeAfterOverlappingChildren() {
        var pixel = Raster(XpsBrushFixtures.Create("mask-group-opacity").Pages[0]).GetPixel(30, 30);
        Assert.True((pixel.A >= 63 && pixel.A <= 65) || (pixel.G >= 190 && pixel.G <= 193));
    }

    [Fact]
    public void ZeroAreaBrushPaintsNothingAndVisualExpansionIsBounded() {
        var page = XpsBrushFixtures.Create("visual-Tile").Pages[0]; var xml = page.GetMarkup(); var ns = xml.Name.Namespace;
        var brush = xml.Descendants(ns + "VisualBrush").Single(); brush.SetAttributeValue("Viewport", "0,0,0,10"); page.ReplaceMarkup(xml);
        Assert.NotEqual(OfficeColor.Red, Raster(page).GetPixel(15, 15));
        brush.SetAttributeValue("Viewport", "0,0,10,10");
        var path = xml.Elements().Single();
        // Repeated vector tiles cannot retain unlimited expanded SVG nodes.
        var visual = brush.Element(ns + "VisualBrush.Visual")!.Elements().Single();
        for (int i = 0; i < 400; i++) visual.Add(new XElement(ns + "Path", new XAttribute("Data", "M0,0L1,1"), new XAttribute("Fill", "#FF000000")));
        for (int i = 0; i < 260; i++) xml.Add(new XElement(path));
        page.ReplaceMarkup(xml);
        Assert.Throws<InvalidDataException>(() => page.ToSvg(new OfficeIMO.OfficeImageExportOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report }));
    }

    private static OfficeRasterImage Raster(XpsPage page) {
        Assert.True(page.ToSvg().IsComplete);
        Assert.True(OfficeRasterImageDecoder.TryDecode(page.ToImage().Bytes, out var raster));
        return raster!;
    }
}
