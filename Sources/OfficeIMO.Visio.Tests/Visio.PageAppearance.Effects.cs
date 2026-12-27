using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

public sealed partial class VisioPageAppearanceTests {
    private const string Shadow = "<Cell N='ShdwPattern' V='1'/><Cell N='ShdwForegnd' V='#334455'/><Cell N='ShdwForegndTrans' V='0'/><Cell N='ShapeShdwType' V='1'/>" +
        "<Cell N='ShapeShdwOffsetX' V='0.25'/><Cell N='ShapeShdwOffsetY' V='-0.125'/>";

    [Theory]
    [InlineData("0", false, true)]
    [InlineData("1", false, true)]
    [InlineData("0", true, true)]
    [InlineData("1", true, false)]
    public void ShapeCastsItsShadowUnlessItIsAMemberThatOnlyShowsItOnItsOwn(string show, bool member, bool casts) {
        // A fill that is fully transparent still casts a shadow.
        string shape = $"<Shape ID='2' Type='Shape'>{(member ? Frame.Replace("N='PinX' V='2'", "N='PinX' V='1'").Replace("N='PinY' V='2'", "N='PinY' V='0.5'") : Frame)}{Shadow}<Cell N='ShapeShdwShow' V='{show}'/><Cell N='FillPattern' V='1'/><Cell N='FillForegnd' V='#112233'/><Cell N='FillForegndTrans' V='1'/><Cell N='LinePattern' V='0'/>{Outline}</Shape>";
        VisioPage page = Open(member ? $"<Shape ID='1' Type='Group'>{Frame}<Shapes>{shape}</Shapes></Shape>" : shape).Pages[0];

        XElement? drawn = XElement.Parse(page.ToSvgText()).Descendants(Svg + "path").SingleOrDefault(path => (string?)path.Attribute("fill") == "#334455");
        Assert.Equal(casts, drawn != null);
        Assert.Equal(casts, page.ToDrawing().Shapes.Any(item => item.Shape.FillColor == OfficeColor.Parse("#334455")));
        // The outline starts at 1 inch across and 1.5 inches up a page of 4 inches; the shadow is moved right and down.
        if (casts) Assert.StartsWith("M 120 252", (string?)drawn!.Attribute("d"), StringComparison.Ordinal);
    }

    [Fact]
    public void ThemeEffectGivesAShapeItsShadow() {
        XDocument theme = XDocument.Parse("<a:theme xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:themeElements><a:clrScheme name='Sample'><a:dk1><a:srgbClr val='000000'/></a:dk1><a:lt1><a:srgbClr val='FFFFFF'/></a:lt1><a:accent1><a:srgbClr val='4672C4'/></a:accent1>" +
            "<a:extLst><a:ext><vt:schemeID xmlns:vt='http://schemas.microsoft.com/office/visio/2012/theme' schemeEnum='59'/></a:ext></a:extLst></a:clrScheme><a:fmtScheme name='Sample'><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst>" +
            "<a:outerShdw blurRad='50800' dist='91440' dir='5400000'><a:srgbClr val='102030'><a:alpha val='50000'/></a:srgbClr></a:outerShdw></a:effectLst></a:effectStyle></a:effectStyleLst>" +
            "<a:extLst><a:ext><vt:schemeID xmlns:vt='http://schemas.microsoft.com/office/visio/2012/theme' schemeEnum='59'/></a:ext></a:extLst></a:fmtScheme></a:themeElements></a:theme>");
        VisioShape Shape(string effect) => new("shape" + effect) {
            ThemeCells = new Dictionary<string, string> { ["ColorSchemeIndex"] = "59", ["EffectSchemeIndex"] = "59", ["QuickStyleEffectsMatrix"] = effect, ["ShdwPattern"] = "Themed" }
        };
        VisioShape plain = Shape("1"), raised = Shape("2");

        new VisioThemeResolver(new[] { theme }, null).Apply(new[] { plain, raised }, default);

        Assert.Null(plain.Shadow);
        VisioShadow shadow = raised.Shadow!;
        Assert.Equal(OfficeColor.FromRgba(0x10, 0x20, 0x30, 128), shadow.Color);
        Assert.Equal((0D, -0.1D, 1D / 18D), (Math.Round(shadow.OffsetX, 6), Math.Round(shadow.OffsetY, 6), shadow.Blur));
    }

    [Fact]
    public void ShapesWithSimilarIdsKeepTheirOwnSoftShadow() {
        string Shape(string id) => $"<Shape ID='{id}' Type='Shape'>{Frame}{Shadow}<Cell N='ShapeShdwBlur' V='0.1'/><Cell N='FillPattern' V='1'/><Cell N='FillForegnd' V='#112233'/>{Outline}</Shape>";
        XElement svg = XElement.Parse(Open(Shape("a b") + Shape("a_b") + Shape("a.b")).Pages[0].ToSvgText());

        string[] filters = svg.Descendants(Svg + "filter").Select(filter => (string)filter.Attribute("id")!).ToArray();
        Assert.Equal(3, filters.Distinct().Count());
        Assert.Equal(filters.Select(id => "url(#" + id + ")"), svg.Descendants(Svg + "g").Select(group => (string?)group.Attribute("filter")).Where(value => value != null));
    }

    [Fact]
    public void SoftShadowHasTheDashesAndArrowheadsOfItsTransparentLine() {
        string Line(string pattern, string arrow) => "<Shape ID='1' NameU='Dynamic connector' Type='Shape'>" + Frame + Shadow + "<Cell N='ShapeShdwBlur' V='0.02'/><Cell N='ObjType' V='2'/><Cell N='BeginX' V='1'/><Cell N='BeginY' V='2'/><Cell N='EndX' V='3'/><Cell N='EndY' V='2'/>" +
            $"<Cell N='LineWeight' V='0.04'/><Cell N='LinePattern' V='{pattern}'/><Cell N='LineColorTrans' V='1'/><Cell N='EndArrow' V='{arrow}'/><Cell N='EndArrowSize' V='6'/><Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row><Row T='LineTo' IX='2'><Cell N='X' V='2'/><Cell N='Y' V='0'/></Row></Section></Shape>";
        int Dark(string line) {
            OfficeRasterImage image = VisualBaselineTestSupport.DecodePng(Open(line).Pages[0].ToImage(new VisioImageExportOptions { Scale = 1D }).Bytes, "The page could not be read.");
            return Enumerable.Range(0, image.Width * image.Height).Count(index => image.GetPixel(index % image.Width, index / image.Width).R < 0x80);
        }

        int plain = Dark(Line("1", "0"));
        Assert.True(plain > 0);
        Assert.InRange(Dark(Line("2", "0")), 1, plain * 9 / 10);
        Assert.True(Dark(Line("1", "4")) > plain * 3 / 2);
    }

    [Fact]
    public void RectangularGradientKeepsItsLastColorOutsideTheFrame() {
        // The outline goes on for 0.8 inches to the right of a frame that ends at 3 inches.
        VisioPage page = Gradient("10", right: "1.4");

        foreach (byte[] png in new[] { page.ToImage(new VisioImageExportOptions { Scale = 1D }).Bytes, OfficeDrawingRasterRenderer.ToPng(page.ToDrawing()) }) {
            OfficeRasterImage image = VisualBaselineTestSupport.DecodePng(png, "The page could not be read.");
            Assert.Equal(OfficeColor.Black, image.GetPixel((int)(image.Width * 3.6D / 4D), image.Height / 2));
        }
        XElement pattern = XElement.Parse(page.ToSvgText()).Descendants(Svg + "pattern").Single();
        Assert.True(Number(pattern, "x") + Number(pattern, "width") >= 3.8D * 96D);
    }

    [Fact]
    public void AnArrowheadThatCoversItsLineKeepsItsShadow() {
        VisioPage page = Open("<Shape ID='1' NameU='Dynamic connector' Type='Shape'>" + Shadow + "<Cell N='ObjType' V='2'/><Cell N='PinX' V='2'/><Cell N='PinY' V='2'/><Cell N='Width' V='0.1'/><Cell N='Height' V='0'/><Cell N='LocPinX' V='0.05'/><Cell N='LocPinY' V='0'/>" +
            "<Cell N='BeginX' V='1.95'/><Cell N='BeginY' V='2'/><Cell N='EndX' V='2.05'/><Cell N='EndY' V='2'/><Cell N='LineWeight' V='0.01'/><Cell N='LinePattern' V='1'/><Cell N='EndArrow' V='15'/><Cell N='EndArrowSize' V='6'/>" +
            "<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row><Row T='LineTo' IX='2'><Cell N='X' V='0.1'/><Cell N='Y' V='0'/></Row></Section></Shape>").Pages[0];

        XElement shadow = Assert.Single(XElement.Parse(page.ToSvgText()).Descendants(Svg + "g"), group => group.Attribute("data-officeimo-shadow") != null);
        Assert.Single(shadow.Descendants(Svg + "path"));
    }

    [Fact]
    public void ARegionCutToABoxKeepsItsCorners() {
        List<OfficePoint> cut = VisioDrawingProjection.CutToBox(new[] { new OfficePoint(4, 1), new OfficePoint(0, 3), new OfficePoint(6, -3) }, 0D, 0D, 4D, 4D);

        Assert.Equal(new[] { (0D, 3D), (3D, 0D), (4D, 0D), (4D, 1D) }, cut.Select(point => (Math.Round(point.X, 9), Math.Round(point.Y, 9))).Distinct().OrderBy(point => point));
    }

    [Theory]
    [InlineData("9", 1)]
    [InlineData("22", 1)]
    [InlineData("29", 3)]
    [InlineData("8", 1)]
    public void ArrowheadIsDrawnWithItsOwnShape(string arrow, int parts) {
        VisioPage page = Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='LinePattern' V='1'/><Cell N='EndArrow' V='{arrow}'/>{Outline.Replace("<Row T='RelLineTo' IX='4'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>", "")}</Shape>").Pages[0];

        OfficeConversionReport? report = null;
        page.ToDrawing(new VisioDrawingOptions { OnReport = value => report = value });
        // Kind 8 is one whose shape is not known.
        Assert.Equal(arrow == "8", report!.Diagnostics.Any(diagnostic => diagnostic.Code == "VISIO_DRAWING_ARROW_KIND"));
        Assert.Equal(parts, XElement.Parse(page.ToSvgText()).Descendants(Svg + "path").Count(path => path.Attribute("data-officeimo-connector-arrow") != null));
    }

    [Theory]
    [InlineData("3", 2, 2)]
    [InlineData("7", 1.05, 1.05)]
    [InlineData("2", 1.05, 2.95)]
    [InlineData("4", 2, 1.05)]
    [InlineData("10", 2, 2)]
    [InlineData("12", 1.05, 1.05)]
    public void GradientRunsFromItsOwnCenterToTheFarCorner(string direction, double centerX, double centerDown) {
        VisioPage page = Gradient(direction);
        OfficeConversionReport? report = null;
        OfficeDrawing drawing = page.ToDrawing(new VisioDrawingOptions { OnReport = value => report = value });
        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_FILL_GRADIENT");

        // The shape is a square from 1 to 3 inches, and its red falls with the distance from the gradient's center.
        foreach (byte[] png in new[] { page.ToImage(new VisioImageExportOptions { Scale = 1D }).Bytes, OfficeDrawingRasterRenderer.ToPng(drawing) }) {
            Assert.True(OfficeRasterImageDecoder.TryDecode(png, out OfficeRasterImage? image));
            double scale = image!.Width / 4D;
            double Red(double inches, double down) => image.GetPixel((int)(inches * scale), (int)(down * scale)).R;
            Assert.InRange(Red(centerX, centerDown), 225D, 255D);
            Assert.InRange(Red(centerX > 1.5D ? 2.95D : 4D - centerX, centerDown > 2.5D ? 1.05D : 2.95D), 0D, 30D);
            // Rectangular gradients end along the whole far edge, round ones only in its corner.
            if (direction == "12") Assert.InRange(Red(2.95D, 1.05D), 0D, 30D);
            if (direction == "7") Assert.InRange(Red(2.95D, 1.05D), 60D, 110D);
        }
    }

    [Fact]
    public void TextWhoseFrameHasNoHeightIsKeptInADrawing() {
        OfficeConversionReport? report = null;
        Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='TxtHeight' V='0'/><Cell N='TopMargin' V='0.1'/><Cell N='BottomMargin' V='0.1'/><Text>Order</Text></Shape>").Pages[0]
            .ToDrawing(new VisioDrawingOptions { OnReport = value => report = value });

        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Code is "VISIO_DRAWING_TEXT_FRAME" or "VISIO_DRAWING_TEXT_CLIPPED");
    }

    [Fact]
    public void BulletThatHangsOutFurtherThanTheTextIsIndentedStaysInsideTheFrame() {
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}{Lined}<Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/><Cell N='IndFirst' V='-0.5'/><Cell N='IndLeft' V='0.25'/><Cell N='Bullet' V='1'/></Row></Section><Text>Item</Text></Shape>"));

        Assert.Equal(96D, X(svg, "1", "\u2022"), 1);
        Assert.Equal(96D * 1.25D, X(svg, "1", "Item"), 1);
    }

    [Fact]
    public void LineBreakAtTheEndOfATextAddsNoLine() {
        double Down(string text) => Number(Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Text>{text}</Text></Shape>")).Descendants(Svg + "text").First(), "y");

        Assert.Equal(Down("Item"), Down("Item\n"), 3);
        Assert.NotEqual(Down("Item"), Down("Item\n\n"), 3);
    }

    [Fact]
    public void MirroredConnectorTurnsItsTextTheOtherWay() {
        VisioDocument document = Open("<Shape ID='1' NameU='Dynamic connector' Type='Shape'>" + Frame + "<Cell N='FlipX' V='1'/><Cell N='ObjType' V='2'/>" +
            "<Cell N='BeginX' V='3'/><Cell N='BeginY' V='1.5'/><Cell N='EndX' V='1'/><Cell N='EndY' V='2.5'/><Cell N='TxtAngle' V='0.5'/>" +
            "<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row><Row T='LineTo' IX='2'><Cell N='X' V='2'/><Cell N='Y' V='1'/></Row></Section><Text>Signs</Text></Shape>");

        foreach (VisioDocument candidate in new[] { document, VisioDocument.Load(new MemoryStream(document.ToBytes())) })
            Assert.Equal(-0.5D, Assert.Single(candidate.Pages[0].Connectors).TextStyle!.TextAngle!.Value, 6);
    }

    private static VisioPage Gradient(string direction, string right = "1") => Open($"<Shape ID='1' Type='Shape'>{Frame.Replace("N='Height' V='1'", "N='Height' V='2'").Replace("N='LocPinY' V='0.5'", "N='LocPinY' V='1'")}" +
        "<Cell N='LinePattern' V='0'/><Cell N='FillPattern' V='1'/><Cell N='FillForegnd' V='#ff0000'/><Cell N='FillGradientEnabled' V='1'/>" +
        $"<Cell N='FillGradientDir' V='{direction}'/><Section N='FillGradient'><Row IX='0'><Cell N='GradientStopColor' V='#ff0000'/><Cell N='GradientStopPosition' V='0'/></Row>" +
        "<Row IX='1'><Cell N='GradientStopColor' V='#000000'/><Cell N='GradientStopPosition' V='1'/></Row></Section>" +
        Outline.Replace("<Row T='RelLineTo' IX='4'><Cell N='X' V='0'/>", "<Row T='RelLineTo' IX='4'><Cell N='X' V='0'/><Cell N='Y' V='1'/></Row><Row T='RelLineTo' IX='5'><Cell N='X' V='0'/>").Replace("N='X' V='1'", $"N='X' V='{right}'") + "</Shape>").Pages[0];
}
