using System.IO.Compression;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Visio;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Checks what Visio leaves to masters, styles and defaults when it stores a page.</summary>
public sealed partial class VisioPageAppearanceTests {
    private const string Namespace = "http://schemas.microsoft.com/office/visio/2012/main";
    private static readonly XNamespace Svg = "http://www.w3.org/2000/svg";
    private const string Frame = "<Cell N='PinX' V='2'/><Cell N='PinY' V='2'/><Cell N='Width' V='2'/><Cell N='Height' V='1'/><Cell N='LocPinX' V='1'/><Cell N='LocPinY' V='0.5'/>";
    private const string Outline = "<Section N='Geometry' IX='0'><Row T='RelMoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>" +
        "<Row T='RelLineTo' IX='2'><Cell N='X' V='1'/><Cell N='Y' V='0'/></Row><Row T='RelLineTo' IX='3'><Cell N='X' V='1'/><Cell N='Y' V='1'/></Row>" +
        "<Row T='RelLineTo' IX='4'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row></Section>";

    [Theory]
    [InlineData("", true)]
    [InlineData("<Cell N='DisplayMode' V='1'/>", false)]
    public void GroupsDrawTheirTextOverTheirMembersUnlessTheyAskOtherwise(string displayMode, bool over) {
        XElement svg = Render(Open($"<Shape ID='1' Type='Group'>{Frame}{displayMode}<Text>Caption</Text><Shapes>" +
            $"<Shape ID='2' Type='Shape'>{Frame}<Cell N='FillForegnd' V='#112233'/><Cell N='FillPattern' V='1'/>{Outline}</Shape></Shapes></Shape>"));

        List<XElement> drawn = svg.Descendants().ToList();
        int caption = drawn.FindIndex(element => element.Name == Svg + "text"), member = drawn.FindIndex(element => (string?)element.Attribute("fill") == "#112233");
        Assert.True(caption >= 0 && member >= 0);
        Assert.Equal(over, caption > member);
    }

    [Fact]
    public void TextKeepsItsLeadingSpacesSeparatedLinesAndTheMarginsOfItsStyle() {
        const string paragraph = "<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row></Section><Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/></Row></Section>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' TextStyle='9'>{Frame}{paragraph}<Text>Plain</Text></Shape>" +
            $"<Shape ID='2' Type='Shape' TextStyle='9'>{Frame}{paragraph}<Text>    Moved\u2028below</Text></Shape>",
            style: "<StyleSheet ID='9' NameU='Wide margin' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0.25'/></StyleSheet>"));

        // The shape starts one inch from the page's left edge; the drawing has 96 pixels per inch.
        double plain = X(svg, "1", "Plain");
        Assert.Equal(96D * 1.25D, plain, 1);
        Assert.Equal(plain, X(svg, "2", "below"), 1);
        XElement moved = Texts(svg, "2").First(text => text.Value.Contains("Moved", StringComparison.Ordinal));
        Assert.True(moved.Value.StartsWith("    ", StringComparison.Ordinal) || X(moved) > plain + 8D);
    }

    [Fact]
    public void WordsBreakAfterAHyphenAndNotWhereTheirStyleChanges() {
        const string rows = "<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row><Row IX='1'><Cell N='Size' V='0.1666666666666667'/><Cell N='Color' V='#aa0000'/></Row></Section><Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/></Row></Section>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' TextStyle='9'>{Frame}<Cell N='TxtWidth' V='1.1'/>{rows}<Text>Browser-defined</Text></Shape>" +
            $"<Shape ID='2' Type='Shape' TextStyle='9'>{Frame}<Cell N='TxtWidth' V='1.1'/>{rows}<Text>Storage a<cp IX='1'/>ccount</Text></Shape>" +
            $"<Shape ID='3' Type='Shape' TextStyle='9'>{Frame}<Cell N='TxtWidth' V='1.1'/>{rows}<Text>Browser<cp IX='1'/>-<cp IX='0'/>defined</Text></Shape>" +
            $"<Shape ID='4' Type='Shape' TextStyle='9'>{Frame}<Cell N='TxtWidth' V='1.1'/>{rows}<Text>The circuit/tunnel</Text></Shape>",
            style: "<StyleSheet ID='9' NameU='Body' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0'/></StyleSheet>"));

        Assert.Equal(new[] { "Browser-", "defined" }, Lines(svg, "1"));
        Assert.Equal(new[] { "Storage", "account" }, Lines(svg, "2"));
        Assert.Equal(new[] { "Browser-", "defined" }, Lines(svg, "3"));
        Assert.Equal(new[] { "The circuit/", "tunnel" }, Lines(svg, "4"));
    }

    [Fact]
    public void ResizedInstanceUsesTheMastersValueWhereVisioStoredNoneOfItsOwn() {
        string master = $"<Shape ID='5' Type='Shape'>{Frame}<Cell N='TxtWidth' V='1.5' F='MAX(LEN(TheText),Width)'/>{Outline}<Text>Name</Text></Shape>";
        // Visio marks the pin it derived from the new width as inherited, and stores only the row that differs.
        VisioDocument document = Open("<Shape ID='1' Type='Shape' Master='7'><Cell N='PinX' V='2'/><Cell N='PinY' V='2'/><Cell N='Width' V='1'/><Cell N='LocPinX' V='0.5' F='Inh'/>" +
            "<Section N='Geometry' IX='0'><Row T='RelLineTo' IX='2'><Cell N='X' V='0.5'/></Row></Section></Shape>", master);

        Assert.Equal(1.5D, document.Pages[0].Shapes.Single().TextStyle!.TextWidth!.Value.ToInches(), 6);
        string path = Render(document).Descendants(Svg + "path").First(element => element.Attribute("data-officeimo-preserved-geometry") != null).Attribute("d")!.Value;
        // Page height 4 inches: the outline starts at 1.5 in, turns at half the width and ends at the top right corner.
        Assert.StartsWith("M 144 240 L 192 240 L 240 144", path, StringComparison.Ordinal);
    }

    [Fact]
    public void MemberDeletedFromAnInstanceStaysDeletedAfterSaving() {
        string Member(int id, string color) => $"<Shape ID='{id}' Type='Shape'>{Frame}<Cell N='FillForegnd' V='{color}'/><Cell N='FillPattern' V='1'/>{Outline}</Shape>";
        VisioDocument document = Open($"<Shape ID='1' Type='Group' Master='7'>{Frame}<Shapes><Shape ID='2' MasterShape='6'/><Shape ID='3' MasterShape='8' Del='1'/></Shapes></Shape>",
            $"<Shape ID='5' Type='Group'>{Frame}<Shapes>{Member(6, "#112233")}{Member(8, "#445566")}</Shapes></Shape>");

        foreach (VisioDocument candidate in new[] { document, VisioDocument.Load(new MemoryStream(document.ToBytes())) }) {
            string svg = candidate.Pages[0].ToSvgText();
            Assert.Contains("#112233", svg, StringComparison.OrdinalIgnoreCase);
            Assert.DoesNotContain("#445566", svg, StringComparison.OrdinalIgnoreCase);
        }

        document.Pages[0].AddRectangle(OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), OfficeLength.Inches(1), "New");
        document.Pages[0].SelectShapes(shape => shape.Children.Count > 0).Duplicate();
        using var saved = new ZipArchive(new MemoryStream(document.ToBytes()));
        List<XElement> written = PackageEntries.ReadXml(saved, "visio/pages/page1.xml").Descendants(XName.Get("Shape", Namespace)).ToList();
        Assert.Equal(new[] { "8", "8" }, written.Where(shape => (string?)shape.Attribute("Del") == "1").Select(shape => (string?)shape.Attribute("MasterShape")));
        Assert.Equal(written.Count, written.Select(shape => (string?)shape.Attribute("ID")).Distinct().Count());
    }

    [Fact]
    public void TextFarTallerThanItsFrameIsKeptInADrawing() {
        string text = string.Join("\n", Enumerable.Range(1, 100).Select(line => "Line " + line));
        VisioDocument document = Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='TxtHeight' V='0.2'/><Text>{text}</Text></Shape>");

        OfficeConversionReport? report = null;
        document.Pages[0].ToDrawing(new VisioDrawingOptions { OnReport = value => report = value });

        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_TEXT_CLIPPED");
    }

    [Fact]
    public void OutlinesTakenFromMastersCountTowardsThePointLimit() {
        string shape = "Type='Shape' Master='7'>" + Frame + "<Section N='Geometry' IX='0'><Row T='RelLineTo' IX='2'><Cell N='X' V='0.5'/></Row></Section></Shape>";
        VisioDocument document = Open($"<Shape ID='1' {shape}<Shape ID='2' {shape}", $"<Shape ID='5' Type='Shape'>{Frame}{Outline.Replace("<Row", "<Cell N='NoShow' V='1'/><Row")}</Shape>");

        // Two shapes take four rows and their cells from a master that draws nothing, so no point is ever counted.
        Assert.Throws<OfficeLimitExceededException>(() => document.Pages[0].ToDrawing(new VisioDrawingOptions { MaxGeometryPoints = 8 }));
        document.Pages[0].ToDrawing(new VisioDrawingOptions { MaxGeometryPoints = 100 });
    }

    [Fact]
    public void AShadowDoesNotCountTheOutlinesOfAMasterAgain() {
        string cells = "<Cell N='NoFill' V='0'/><Cell N='NoLine' V='0'/><Cell N='NoShow' V='0'/><Cell N='NoSnap' V='0'/><Cell N='NoQuickDrag' V='0'/>";
        VisioDocument document = Open($"<Shape ID='1' Type='Shape' Master='7'>{Frame}{Shadow}<Cell N='FillPattern' V='1'/><Cell N='FillForegnd' V='#112233'/><Cell N='LinePattern' V='0'/></Shape>",
            $"<Shape ID='5' Type='Shape'>{Frame}{Outline.Replace("<Section N='Geometry' IX='0'>", "<Section N='Geometry' IX='0'>" + cells)}</Shape>");

        // The master has nine rows and cells. The shape and its shadow draw at most five points each.
        OfficeConversionReport? report = null;
        OfficeDrawing drawing = document.Pages[0].ToDrawing(new VisioDrawingOptions { MaxGeometryPoints = 12, OnReport = value => report = value });

        Assert.DoesNotContain(report!.Diagnostics, diagnostic => diagnostic.Code == "VISIO_DRAWING_SHADOW_LIMIT");
        Assert.Contains(drawing.Shapes, item => item.Shape.FillColor == OfficeColor.Parse("#334455"));
    }

    [Fact]
    public void ATransparentLineDrawsNoArrowheadButItsShadowHasOne() {
        OfficeDrawing Scene(string arrow) => Open($"<Shape ID='1' Type='Shape'>{Frame}{Shadow}<Cell N='FillPattern' V='0'/><Cell N='LineWeight' V='0.02'/><Cell N='LinePattern' V='1'/><Cell N='LineColorTrans' V='1'/><Cell N='EndArrow' V='{arrow}'/>" +
            "<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row><Row T='LineTo' IX='2'><Cell N='X' V='2'/><Cell N='Y' V='0'/></Row></Section></Shape>").Pages[0].ToDrawing();

        Assert.Single(Scene("0").Shapes);
        Assert.Equal(2, Scene("4").Shapes.Count);
        Assert.All(Scene("4").Shapes, item => Assert.Equal(OfficeColor.Parse("#334455"), item.Shape.FillColor ?? item.Shape.StrokeColor));
    }

    [Theory]
    [InlineData("2", 1)]
    [InlineData("41", 0)]
    public void ArrowheadShortensTheLineButNotTheFill(string arrow, int filledHeads) {
        string open = Outline.Replace("<Row T='RelLineTo' IX='4'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>", "");
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='FillForegnd' V='#112233'/><Cell N='FillPattern' V='1'/><Cell N='EndArrow' V='{arrow}'/>{open}</Shape>"));

        List<XElement> paths = svg.Descendants(Svg + "path").ToList();
        XElement fill = paths.First(path => (string?)path.Attribute("fill") == "#112233");
        Assert.Contains("288 144", (string?)fill.Attribute("d"));
        Assert.DoesNotContain(paths, path => path.Attribute("data-officeimo-connector-arrow") == null && path.Attribute("stroke") is { Value: not "none" }
            && path.Attribute("d")!.Value.Contains("288 144", StringComparison.Ordinal));
        Assert.Equal(filledHeads, paths.Count(path => path.Attribute("data-officeimo-connector-arrow") != null && (string?)path.Attribute("fill") != "none"));
    }

    [Fact]
    public void GradientStopThatVisioLeavesOutIsWhite() {
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='FillPattern' V='1'/><Cell N='FillGradientEnabled' V='1'/>" +
            $"<Section N='FillGradient'><Row IX='1'><Cell N='GradientStopColor' V='#ebebeb'/><Cell N='GradientStopPosition' V='1'/></Row></Section>{Outline}</Shape>"));

        Assert.Equal(new[] { "#FFFFFF", "#EBEBEB" }, svg.Descendants(Svg + "stop").Select(stop => ((string?)stop.Attribute("stop-color"))!.ToUpperInvariant()));
    }

    [Fact]
    public void DeletedGradientDoesNotTakeTheStopsOfItsMaster() {
        const string gradient = "<Cell N='FillForegnd' V='#112233'/><Cell N='FillPattern' V='1'/><Cell N='FillGradientEnabled' V='1'/><Section N='FillGradient'><Row IX='1'><Cell N='GradientStopColor' V='#ebebeb'/><Cell N='GradientStopPosition' V='1'/></Row></Section>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' Master='7'>{Frame}<Section N='FillGradient' Del='1'/></Shape>", $"<Shape ID='5' Type='Shape'>{Frame}{gradient}{Outline}</Shape>"));

        Assert.Empty(svg.Descendants(Svg + "stop"));
        Assert.Contains(svg.Descendants(Svg + "path"), path => (string?)path.Attribute("fill") == "#112233");
    }

    [Fact]
    public void BitmapWhosePixelOffsetLeavesOutItsColorMasksIsRead() {
        byte[] bitmap = new byte[70];
        void Put(int at, params byte[] bytes) => bytes.CopyTo(bitmap, at);
        Put(0, (byte)'B', (byte)'M', 70); Put(10, 54); Put(14, 40); Put(18, 1); Put(22, 1); Put(26, 1, 0, 32, 0, 3); Put(34, 4);
        Put(54, 0, 0, 0xFF, 0, 0, 0xFF, 0, 0, 0xFF); Put(66, 0x33, 0x22, 0x11, 0xFF);

        Assert.True(OfficeBmpReader.TryDecode(bitmap, out OfficeRasterImage? image));
        Assert.Equal(OfficeColor.FromRgb(0x11, 0x22, 0x33), image!.GetPixel(0, 0));
    }

    private const string Lined = "<Cell N='LeftMargin' V='0'/><Cell N='RightMargin' V='0'/><Cell N='TopMargin' V='0'/><Cell N='VerticalAlign' V='0'/>";

    [Fact]
    public void TextLinesUpWithVisiosBaselinesTabStopsAndBullets() {
        // 16 pixel text: lines are 19.2 pixels apart, with the baseline three quarters down each of them.
        string Rows(string paragraph) => $"<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row></Section><Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/>{paragraph}</Row></Section>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}{Lined}{Rows("<Cell N='SpBefore' V='0.25'/>")}<Text>First\nSecond</Text></Shape>" +
            $"<Shape ID='2' Type='Shape' TextStyle='9'>{Frame}{Lined}{Rows("")}<Section N='Tabs'><Row IX='0'><Cell N='Position0' V='1.25'/><Cell N='Alignment0' V='0'/></Row></Section><Text><tp IX='0'/>A\tB</Text></Shape>" +
            $"<Shape ID='3' Type='Shape'>{Frame}{Lined}{Rows("<Cell N='IndFirst' V='-0.5'/><Cell N='IndLeft' V='0.5'/><Cell N='Bullet' V='1'/>")}<Text>Item</Text></Shape>",
            style: "<StyleSheet ID='9' NameU='Body' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0'/></StyleSheet>"));

        // The first paragraph has no space above it; the second has a quarter of an inch.
        Assert.Equal(144D + 14.4D, Number(Texts(svg, "1").First(text => text.Value == "First"), "y"), 1);
        Assert.Equal(144D + 19.2D + 24D + 14.4D, Number(Texts(svg, "1").First(text => text.Value == "Second"), "y"), 1);
        Assert.Equal(96D * 2.25D, X(svg, "2", "B"), 1);
        Assert.Equal(96D * 1.5D, X(svg, "3", "Item"), 1);
    }

    [Fact]
    public void SpaceThatDoesNotFitDoesNotStartALine() {
        const string rows = "<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row></Section><Section N='Paragraph'><Row IX='0'><Cell N='HorzAlign' V='0'/></Row></Section>";
        string words = string.Join("", Enumerable.Range(0, 40).Select(i => {
            // One of these widths holds the word but not the space behind it.
            string width = (0.4D + i * 0.01D).ToString(System.Globalization.CultureInfo.InvariantCulture);
            return $"<Shape ID='{i + 1}' Type='Shape' TextStyle='9'>{Frame}{Lined}<Cell N='TxtWidth' V='{width}'/>{rows}<Text>Endpoint \nsubnet</Text></Shape>";
        }));
        XElement svg = Render(Open(words, style: "<StyleSheet ID='9' NameU='Body' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0'/></StyleSheet>"));

        double[] gaps = Enumerable.Range(1, 40).Select(id => Texts(svg, id.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToList()).Where(texts => texts[0].Value.StartsWith("Endpoint", StringComparison.Ordinal))
            .Select(texts => Number(texts[texts.Count - 1], "y") - Number(texts[0], "y")).ToArray();
        // The narrowest boxes break the word itself, so one of the next ones holds it without the space.
        Assert.InRange(gaps.Length, 5, 39);
        Assert.All(gaps, gap => Assert.Equal(19.2D, gap, 1));
    }

    [Fact]
    public void HiddenTextIsLeftOutAndVerticalTextIsTurned() {
        string master = $"<Shape ID='5' Type='Shape'>{Frame}<Cell N='HideText' V='1'/><Text>Heading</Text></Shape>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' Master='7'>{Frame}</Shape><Shape ID='2' Type='Shape' Master='7'>{Frame}<Cell N='HideText' V='0'/><Cell N='TextDirection' V='1'/></Shape>", master));

        Assert.DoesNotContain(svg.Descendants(Svg + "g").Where(group => (string?)group.Attribute("data-visio-shape-id") == "1").Descendants(Svg + "text"), _ => true);
        Assert.Contains(Texts(svg, "2").First().AncestorsAndSelf(), element => ((string?)element.Attribute("transform"))?.Contains("rotate(90", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void SplineRowsSteerTheCurveInsteadOfLyingOnIt() {
        VisioDocument document = Open($"<Shape ID='1' Type='Shape'>{Frame}<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>" +
            "<Row T='SplineStart' IX='2'><Cell N='X' V='0'/><Cell N='Y' V='1'/><Cell N='A' V='0'/><Cell N='B' V='0'/><Cell N='C' V='1'/><Cell N='D' V='3'/></Row>" +
            "<Row T='SplineKnot' IX='3'><Cell N='X' V='2'/><Cell N='Y' V='1'/><Cell N='A' V='0'/></Row><Row T='SplineKnot' IX='4'><Cell N='X' V='2'/><Cell N='Y' V='0'/><Cell N='A' V='0'/></Row></Section></Shape>");

        Assert.True(VisioShapeGeometry.TryGetPreservedClosedPaths(document.Pages[0].Shapes.Single(), out List<VisioShapeGeometryPath> paths));
        // A cubic curve with these four points reaches three quarters of the height halfway.
        Assert.Equal(0.75D, paths.Single().Points.Max(point => point.Y), 3);
        Assert.Equal((2D, 0D), paths.Single().Points.Last());
    }

    [Theory]
    [InlineData("", "28")]
    [InlineData("<Cell N='FillGradientEnabled' V='1'/>", "28")]
    public void GradientFillPatternRunsFromTheForegroundToTheBackground(string enabled, string pattern) {
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape' FillStyle='9'>{Frame}<Cell N='FillPattern' V='{pattern}'/>{enabled}{Outline}</Shape>",
            style: "<StyleSheet ID='9' NameU='Shaded' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='FillForegnd' V='#112233'/><Cell N='FillBkgnd' V='#c0c0c0'/><Cell N='FillBkgndTrans' V='0.8'/></StyleSheet>"));

        Assert.Equal("0.2", (string?)svg.Descendants(Svg + "stop").Last().Attribute("stop-opacity"));
        Assert.Equal(new[] { "#112233", "#C0C0C0" }, svg.Descendants(Svg + "stop").Select(stop => ((string?)stop.Attribute("stop-color"))!.ToUpperInvariant()));
    }

    [Fact]
    public void WidthOfZeroIsAHairlineInAFileAndNoLineInTheApi() {
        string line = "<Cell N='LineWeight' V='0'/><Cell N='LinePattern' V='1'/><Cell N='LineColor' V='#112233'/>";
        VisioDocument document = Open($"<Shape ID='1' Type='Shape' Master='7'>{Frame}</Shape><Shape ID='2' Type='Shape'>{Frame}{line}{Outline}</Shape>", $"<Shape ID='5' Type='Shape'>{Frame}{line}{Outline}</Shape>");
        Assert.Equal(new[] { true, true }, Lines());

        OfficeDrawing arrow = Open($"<Shape ID='1' Type='Shape'>{Frame}{line}<Cell N='EndArrow' V='22'/><Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row><Row T='LineTo' IX='2'><Cell N='X' V='2'/><Cell N='Y' V='0'/></Row></Section></Shape>").Pages[0].ToDrawing();
        OfficeShape[] strokes = arrow.Elements.OfType<OfficeDrawingShape>().Select(element => element.Shape).Where(shape => shape.StrokeColor != null).ToArray();
        Assert.Equal(2, strokes.Length);
        Assert.All(strokes, stroke => Assert.True(stroke.StrokeWidth > 0D));

        document.Pages[0].Shapes[0].StrokeWidth = OfficeLength.Inches(0);
        Assert.Equal(new[] { false, true }, Lines());
        // Visio would draw a hairline for the width alone, so the saved shape has no line at all.
        document = VisioDocument.Load(new MemoryStream(document.ToBytes()));
        Assert.Equal(new[] { false, true }, Lines());
        Assert.Equal(OfficeLength.Inches(0), document.Pages[0].Shapes[1].StrokeWidth);

        bool[] Lines() => new[] { "1", "2" }.Select(id => Render(document).Descendants(Svg + "g").Single(group => (string?)group.Attribute("data-visio-shape-id") == id)
            .Descendants(Svg + "path").Any(path => ((string?)path.Attribute("stroke"))?.ToUpperInvariant() == "#112233")).ToArray();
    }

    [Fact]
    public void DatabaseShapeHasItsGradientInImages() {
        VisioDocument document = VisioDocument.Create();
        var shape = new VisioShape("1") { NameU = "Database", PinXInches = 2D, PinYInches = 2D, WidthInches = 2D, HeightInches = 1D, LocPinXInches = 1D, LocPinYInches = 0.5D, FillPattern = 28, FillColor = OfficeColor.FromRgb(255, 0, 0), LinePattern = 0 };
        shape.PreservedCellElements.Add(new XElement(XName.Get("Cell", Namespace), new XAttribute("N", "FillBkgnd"), new XAttribute("V", "#0000ff")));
        document.AddPage("Page", OfficeLength.Inches(4), OfficeLength.Inches(4)).ShapeList.Add(shape);
        Assert.Equal("database", VisioShapeGeometry.ResolveRenderKind(document.Pages[0].Shapes.Single()));

        Assert.True(OfficePngReader.TryDecode(document.Pages[0].ToImage(new VisioImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes, out OfficeRasterImage? image));
        OfficeColor[] column = Enumerable.Range(0, image!.Height).Select(y => image.GetPixel(image.Width / 2, y)).Where(color => color.G < 100).ToArray();
        Assert.True(Math.Abs(column[0].R - column[column.Length - 1].R) > 150);
    }

    [Fact]
    public void GroupWithoutMembersKeepsItsDisplayMode() {
        XElement svg = Render(Open($"<Shape ID='1' Type='Group'>{Frame}<Cell N='DisplayMode' V='0'/><Text>Hidden</Text></Shape><Shape ID='2' Type='Shape'>{Frame}<Cell N='DisplayMode' V='0'/><Text>Shown</Text></Shape>"));

        Assert.Equal(new[] { "Shown" }, svg.Descendants(Svg + "text").Select(text => text.Value));
    }

    [Theory]
    [InlineData("0", 1)]
    [InlineData("2", -1)]
    public void TextOfALineStaysOnTheSideItIsAlignedTo(string alignment, int side) {
        // The text box of a line has no height, so its text grows away from the line.
        XElement svg = Render(Open("<Shape ID='1' Type='Shape' TextStyle='9'><Cell N='OneD' V='1'/><Cell N='PinX' V='3'/><Cell N='PinY' V='2'/><Cell N='Width' V='2'/><Cell N='Height' V='0'/><Cell N='LocPinX' V='1'/><Cell N='LocPinY' V='0'/>" +
            "<Cell N='BeginX' V='2'/><Cell N='BeginY' V='2'/><Cell N='EndX' V='4'/><Cell N='EndY' V='2'/><Cell N='TxtPinX' V='1'/><Cell N='TxtPinY' V='0'/><Cell N='TxtWidth' V='2'/><Cell N='TxtHeight' V='0'/>" +
            $"<Cell N='TxtLocPinX' V='1'/><Cell N='TxtLocPinY' V='0'/><Cell N='TopMargin' V='0.1'/><Cell N='BottomMargin' V='0.1'/><Cell N='VerticalAlign' V='{alignment}'/><Text>Signs</Text></Shape>",
            style: "<StyleSheet ID='9' NameU='Body' LineStyle='0' FillStyle='0' TextStyle='0'><Cell N='LeftMargin' V='0'/></StyleSheet>"));

        double line = Number(svg, "height") - 2D * 96D;
        double middle = Number(svg.Descendants(Svg + "text").Single(), "y") - 4D;
        Assert.InRange((middle - line) * side, 9.6D, 24D);
    }

    [Fact]
    public void LineStopsAtAHollowArrowheadAcrossShortSegments() {
        string Point(int index, string x) => $"<Row T='LineTo' IX='{index}'><Cell N='X' V='{x}'/><Cell N='Y' V='0'/></Row>";
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='EndArrow' V='41'/><Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>" +
            $"{Point(2, "1.98")}{Point(3, "1.99")}{Point(4, "2")}</Section></Shape>"));

        XElement line = svg.Descendants(Svg + "path").First(path => path.Attribute("data-officeimo-connector-arrow") == null && path.Attribute("stroke") is { Value: not "none" });
        double end = System.Text.RegularExpressions.Regex.Matches((string)line.Attribute("d")!, "[0-9.]+").Cast<System.Text.RegularExpressions.Match>()
            .Select(match => double.Parse(match.Value, System.Globalization.CultureInfo.InvariantCulture)).Where((_, index) => index % 2 == 0).Max();
        // The segments of a hundredth of an inch lie inside the arrowhead, whose size is 1.5 times 0.035 in plus the line weight.
        Assert.InRange(end, 288D - 8D, 288D - 3D);
    }

    [Fact]
    public void LineInsideAHollowArrowheadIsNotDrawn() {
        string Connector(string end) => $"<Shape ID='1' Type='Shape'><Cell N='OneD' V='1'/><Cell N='BeginX' V='1'/><Cell N='BeginY' V='1'/><Cell N='EndX' V='{end}'/><Cell N='EndY' V='1'/><Cell N='LineWeight' V='0.01'/><Cell N='EndArrow' V='22'/><Cell N='EndArrowSize' V='2'/></Shape>";
        int Lines(string end) => Render(Open(Connector(end))).Descendants(Svg + "path").Count(path => path.Attribute("data-officeimo-connector-arrow") == null && path.Attribute("stroke") is { Value: not "none" });
        int Heads(string end) => Render(Open(Connector(end))).Descendants(Svg + "path").Count(path => path.Attribute("data-officeimo-connector-arrow") != null);

        // The diamond is 0.2 inches long.
        Assert.Equal((1, 1), (Lines("2"), Heads("2")));
        Assert.Equal((0, 1), (Lines("1.1"), Heads("1.1")));
    }

    [Fact]
    public void FillFormulaOfACopiedConnectorFollowsTheCopy() {
        VisioDocument document = Open($"<Shape ID='1' Type='Shape'>{Frame}{Outline}</Shape><Shape ID='2' Type='Shape'><Cell N='OneD' V='1'/><Cell N='BeginX' V='1'/><Cell N='BeginY' V='1'/><Cell N='EndX' V='3'/><Cell N='EndY' V='1'/><Cell N='FillForegnd' V='#112233' F='Sheet.1!FillForegnd'/></Shape>");
        VisioPage page = document.Pages[0];
        VisioShape end = page.AddRectangle(OfficeLength.Inches(3), OfficeLength.Inches(3), OfficeLength.Inches(1), OfficeLength.Inches(1), "End");
        page.ReconnectConnectorStart(page.Connectors[0], page.Shapes.Single(shape => shape.Id == "1"));
        page.ReconnectConnectorEnd(page.Connectors[0], end);
        page.SelectShapes(_ => true).Duplicate();

        using var saved = new ZipArchive(new MemoryStream(document.ToBytes()));
        string[] formulas = PackageEntries.ReadXml(saved, "visio/pages/page1.xml").Descendants(XName.Get("Cell", Namespace))
            .Where(cell => (string?)cell.Attribute("N") == "FillForegnd" && ((string?)cell.Attribute("F"))?.StartsWith("Sheet.", StringComparison.Ordinal) == true).Select(cell => (string)cell.Attribute("F")!).ToArray();
        Assert.Equal(2, formulas.Distinct().Count());
        Assert.Contains("Sheet.1!FillForegnd", formulas);
    }

    [Fact]
    public void CurveThatLeavesAHollowArrowheadAndReturnsStaysVisible() {
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Cell N='LineWeight' V='0.01'/><Cell N='BeginArrow' V='41'/><Cell N='BeginArrowSize' V='2'/><Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row>" +
            "<Row T='RelCubBezTo' IX='2'><Cell N='X' V='0.01'/><Cell N='Y' V='0'/><Cell N='A' V='0'/><Cell N='B' V='0.3'/><Cell N='C' V='0.01'/><Cell N='D' V='0.3'/></Row>" +
            "<Row T='LineTo' IX='3'><Cell N='X' V='2'/><Cell N='Y' V='0'/></Row></Section></Shape>"));

        // The line comes before its arrowhead, which is a circle.
        XElement line = svg.Descendants(Svg + "path").First(path => path.Attribute("stroke") is { Value: not "none" });
        Assert.Contains("C", (string)line.Attribute("d")!, StringComparison.Ordinal);
    }

    [Fact]
    public void LineBreakSplitByAFormatMarkerIsOneBreak() {
        XElement svg = Render(Open($"<Shape ID='1' Type='Shape'>{Frame}<Section N='Character'><Row IX='0'><Cell N='Size' V='0.1666666666666667'/></Row><Row IX='1'><Cell N='Size' V='0.1666666666666667'/></Row></Section><Text>A&#13;<cp IX='1'/>&#10;B</Text></Shape>"));

        Assert.Equal(19.2D, Number(Texts(svg, "1").First(text => text.Value == "B"), "y") - Number(Texts(svg, "1").First(text => text.Value == "A"), "y"), 1);
    }

    [Fact]
    public void ConnectorTakesItsFrameFromTheMasterWhereItStoresNone() {
        string master = "<Shape ID='5' Type='Shape'><Cell N='PinX' V='1.5'/><Cell N='PinY' V='1.5'/><Cell N='Width' V='1'/><Cell N='Height' V='-1'/><Cell N='LocPinX' V='0.5'/><Cell N='LocPinY' V='-0.5'/><Cell N='BeginX' V='1'/><Cell N='BeginY' V='2'/><Cell N='EndX' V='2'/><Cell N='EndY' V='1'/><Cell N='ObjType' V='2'/>" +
            "<Section N='Geometry' IX='0'><Row T='MoveTo' IX='1'><Cell N='X' V='0'/><Cell N='Y' V='0'/></Row><Row T='LineTo' IX='2'><Cell N='X' V='0'/><Cell N='Y' V='-1'/></Row><Row T='LineTo' IX='3'><Cell N='X' V='1'/><Cell N='Y' V='-1'/></Row></Section></Shape>";
        VisioDocument document = Open("<Shape ID='1' Type='Shape' Master='7'><Cell N='PinX' V='2.5'/><Cell N='PinY' V='2.5'/><Cell N='BeginX' V='2'/><Cell N='BeginY' V='3'/><Cell N='EndX' V='3'/><Cell N='EndY' V='2'/>" +
            "<Section N='Geometry' IX='0'><Row T='LineTo' IX='2'><Cell N='X' V='0.5'/><Cell N='Y' V='0'/></Row></Section></Shape>", master);

        string svg = document.Pages[0].ToSvgText();
        Assert.Contains("M 192 96", svg, StringComparison.Ordinal);
        Assert.Contains("288 192", svg, StringComparison.Ordinal);
    }

    [Fact]
    public void MemberWithoutAThemeOfItsOwnHasTheOneOfItsGroup() {
        XDocument theme = XDocument.Parse("<a:theme xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:themeElements><a:clrScheme name='Sample'><a:dk1><a:srgbClr val='000000'/></a:dk1><a:lt1><a:srgbClr val='FFFFFF'/></a:lt1><a:dk2><a:srgbClr val='000000'/></a:dk2><a:lt2><a:srgbClr val='FFFFFF'/></a:lt2><a:accent1><a:srgbClr val='4672C4'/></a:accent1>" +
            "<a:extLst><a:ext><vt:schemeID xmlns:vt='http://schemas.microsoft.com/office/visio/2012/theme' schemeEnum='59'/></a:ext></a:extLst></a:clrScheme></a:themeElements></a:theme>");
        // Style sheets leave every shape at index 0, no theme.
        VisioShape Shape(string id) => new(id) { ThemeCells = new Dictionary<string, string> { ["ColorSchemeIndex"] = "0", ["FillForegnd"] = "Themed" } };
        VisioShape group = Shape("1"), member = Shape("2"), plain = Shape("3");
        group.ThemeCells = new Dictionary<string, string> { ["ColorSchemeIndex"] = "59", ["FillForegnd"] = "Themed" };
        plain.PreservedCellElements.Add(new XElement(XName.Get("Cell", Namespace), new XAttribute("N", "ColorSchemeIndex"), new XAttribute("V", "0")));
        foreach (VisioShape child in new[] { member, plain }) { group.ChildList.Add(child); }

        new VisioThemeResolver(new[] { theme }, null).Apply(new[] { group }, default);

        Assert.Equal(OfficeColor.FromRgb(0x46, 0x72, 0xC4), member.FillColor);
        Assert.Equal(OfficeColor.White, plain.FillColor);
    }

    private static XElement Render(VisioDocument document) => XDocument.Parse(document.Pages[0].ToSvgText()).Root!;

    private static IEnumerable<XElement> Texts(XElement svg, string shapeId) => svg.Descendants(Svg + "g")
        .Single(group => (string?)group.Attribute("data-visio-shape-id") == shapeId).Descendants(Svg + "text");

    private static string[] Lines(XElement svg, string shapeId) => Texts(svg, shapeId).GroupBy(text => (string?)text.Attribute("y"))
        .Select(line => string.Concat(line.Select(text => text.Value)).Trim()).ToArray();

    private static double Number(XElement text, string name) => double.Parse(text.Attribute(name)!.Value, System.Globalization.CultureInfo.InvariantCulture);
    private static double X(XElement text) => Number(text, "x");
    private static double X(XElement svg, string shapeId, string value) => X(Texts(svg, shapeId).First(text => text.Value == value));

    /// <summary>Opens a one-page file with the given shapes, and optionally the shape of master 7 and a style sheet.</summary>
    private static VisioDocument Open(string shapes, string? master = null, string? style = null) {
        VisioDocument source = VisioDocument.Create();
        source.AddPage("Page", OfficeLength.Inches(4), OfficeLength.Inches(4));
        using var stream = new MemoryStream();
        byte[] bytes = source.ToBytes();
        stream.Write(bytes, 0, bytes.Length);
        using (var package = new ZipArchive(stream, ZipArchiveMode.Update, leaveOpen: true)) {
            string page = package.Entries.Single(entry => entry.FullName.EndsWith("/page1.xml", StringComparison.Ordinal)).FullName;
            Write(page, $"<PageContents xmlns='{Namespace}' xml:space='preserve'><Shapes>{shapes}</Shapes></PageContents>");
            if (style != null) Change("visio/document.xml", document => document.Descendants(XName.Get("StyleSheets", Namespace)).Single().Add(Parse(style)));
            if (master != null) {
                const string relationships = "http://schemas.openxmlformats.org/officeDocument/2006/relationships", types = "http://schemas.microsoft.com/visio/2010/relationships/";
                const string package2006 = "http://schemas.openxmlformats.org/package/2006/relationships";
                Write("visio/masters/masters.xml", $"<Masters xmlns='{Namespace}' xmlns:r='{relationships}'><Master ID='7' NameU='Sample'><PageSheet/><Rel r:id='rId1'/></Master></Masters>");
                Write("visio/masters/master1.xml", $"<MasterContents xmlns='{Namespace}'><Shapes>{master}</Shapes></MasterContents>");
                Write("visio/masters/_rels/masters.xml.rels", $"<Relationships xmlns='{package2006}'><Relationship Id='rId1' Type='{types}master' Target='master1.xml'/></Relationships>");
                Write(page.Replace("pages/", "pages/_rels/") + ".rels", $"<Relationships xmlns='{package2006}'><Relationship Id='rId1' Type='{types}master' Target='../masters/master1.xml'/></Relationships>");
                Change("visio/_rels/document.xml.rels", document => {
                    document.Root!.Elements().Where(relation => ((string)relation.Attribute("Type")!).EndsWith("/masters", StringComparison.Ordinal)).Remove();
                    document.Root.Add(new XElement(XName.Get("Relationship", package2006), new XAttribute("Id", "rIdMasters"), new XAttribute("Type", types + "masters"), new XAttribute("Target", "masters/masters.xml")));
                });
                Change("[Content_Types].xml", document => {
                    foreach (string part in new[] { "masters", "master1" }) {
                        document.Root!.Elements().Where(type => (string?)type.Attribute("PartName") == $"/visio/masters/{part}.xml").Remove();
                        document.Root.Add(new XElement(document.Root.Name.Namespace + "Override", new XAttribute("PartName", $"/visio/masters/{part}.xml"),
                            new XAttribute("ContentType", $"application/vnd.ms-visio.{part.TrimEnd('1')}+xml")));
                    }
                });
            }

            void Write(string name, string xml) {
                package.GetEntry(name)?.Delete();
                using Stream part = package.CreateEntry(name).Open();
                byte[] content = System.Text.Encoding.UTF8.GetBytes(xml);
                part.Write(content, 0, content.Length);
            }
            void Change(string name, Action<XDocument> change) {
                XDocument document;
                using (Stream part = package.GetEntry(name)!.Open()) document = XDocument.Load(part);
                change(document);
                Write(name, document.ToString(SaveOptions.DisableFormatting));
            }
        }
        stream.Position = 0;
        return VisioDocument.Load(stream);
    }

    private static XElement Parse(string xml) {
        XElement element = XElement.Parse(xml);
        foreach (XElement item in element.DescendantsAndSelf()) item.Name = XName.Get(item.Name.LocalName, Namespace);
        return element;
    }
}
