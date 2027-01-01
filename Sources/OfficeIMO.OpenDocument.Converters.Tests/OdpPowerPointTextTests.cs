using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OdpPowerPointTextTests {
    private const string Box = "svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"8cm\" svg:height=\"2cm\"";
    private const string NumberBox = "svg:x=\"2cm\" svg:y=\"18cm\" svg:width=\"8cm\" svg:height=\"2cm\"";

    [Fact]
    public void AShapeThatEndsAtTheSlideEdgeIsDrawn() {
        using PowerPointDocument target = Convert(string.Empty, string.Empty,
            "<draw:rect svg:x=\"20cm\" svg:y=\"7cm\" svg:width=\"8cm\" svg:height=\"2cm\"><text:p>Edge</text:p></draw:rect>", out _);
        string svg = Encoding.UTF8.GetString(target.ToImages(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg })[0].Bytes);
        Assert.Contains("Edge", svg);
    }

    [Fact]
    public void ShapesGroupsObjectsAndCommentsKeepTheirText() {
        using PowerPointDocument target = Convert(string.Empty, string.Empty,
            "<office:forms><form:form><form:checkbox form:id=\"c1\" form:label=\"Agree\"/></form:form></office:forms>" +
            "<draw:custom-shape " + Box + "><text:p>Rounded</text:p><draw:enhanced-geometry draw:type=\"round-rectangle\"/></draw:custom-shape>" +
            "<draw:g><draw:rect " + Box + "><text:p>Grouped</text:p></draw:rect></draw:g>" +
            "<draw:a><draw:circle svg:cx=\"5cm\" svg:cy=\"5cm\" svg:r=\"1cm\"><svg:desc>A dot</svg:desc><text:p>Linked</text:p></draw:circle></draw:a>" +
            "<draw:connector svg:x1=\"9cm\" svg:y1=\"1cm\" svg:x2=\"1cm\" svg:y2=\"1cm\"><text:p>Arrow</text:p></draw:connector>" +
            "<draw:control draw:control=\"c1\" " + Box + "/>" +
            "<draw:frame " + Box + "><draw:object><math:math><math:mi>x</math:mi></math:math></draw:object></draw:frame>" +
            "<office:annotation svg:x=\"1cm\" svg:y=\"1cm\"><dc:creator>Ann</dc:creator><dc:date>2026-01-02T03:04:05Z</dc:date><text:p>Check</text:p></office:annotation>", out _);
        PowerPointSlide slide = target.Slides.Single();

        Assert.Equal(new[] { "Rounded", "Grouped", "Linked", "Arrow", "\u2610 Agree", "x" }, slide.TextBoxes.Select(box => box.Text));
        PowerPointTextBox circle = slide.TextBoxes.ElementAt(2);
        Assert.Equal("A dot", circle.AltText);
        Assert.Equal(4D, circle.Left.ToCentimeters(), 3);
        PowerPointClassicComment comment = Assert.Single(slide.ClassicComments);
        Assert.Equal(("Check", "Ann"), (comment.Text, comment.Author.Name));
    }

    [Fact]
    public void HiddenTextStaysHiddenAndLongCommentsAreShortened() {
        using PowerPointDocument target = Convert(string.Empty, string.Empty,
            "<draw:line presentation:visibility=\"hidden\" svg:x1=\"1cm\" svg:y1=\"1cm\" svg:x2=\"9cm\" svg:y2=\"1cm\"><text:p>Secret</text:p></draw:line>" +
            "<draw:frame presentation:visibility=\"hidden\" " + Box + "><draw:text-box><text:p>Hidden box</text:p></draw:text-box></draw:frame>" +
            "<draw:frame presentation:visibility=\"hidden\" " + Box + "><draw:object><math:math><math:mi>x</math:mi></math:math></draw:object></draw:frame>" +
            "<draw:frame " + Box + "><draw:object><office:document><office:body><office:chart><chart:chart><chart:title><text:p>Sales</text:p></chart:title></chart:chart></office:chart></office:body></office:document></draw:object>" +
            "<draw:image draw:mime-type=\"image/png\"><office:binary-data>AAAA</office:binary-data></draw:image></draw:frame>" +
            "<draw:g presentation:visibility=\"hidden\"><draw:rect " + Box + "><text:p>Member</text:p></draw:rect></draw:g>" +
            "<draw:rect " + Box + "><text:p>Slide <text:page-number>9</text:page-number></text:p></draw:rect>" +
            "<draw:rect " + Box + "><text:p><text:page-number/></text:p></draw:rect>" +
            "<draw:rect " + Box + "><text:p><text:page-number text:fixed=\"true\">7</text:page-number><text:page-number text:select-page=\"next\">8</text:page-number>" +
            "<text:page-number text:page-adjust=\"2\">9</text:page-number><text:page-number style:num-format=\"i\">iv</text:page-number></text:p></draw:rect>" +
            "<office:annotation><dc:creator>" + new string('n', 60) + "</dc:creator><dc:date>2026-01-02T03:04:05</dc:date><text:p>" + new string('t', 32001) + "</text:p></office:annotation>", out OdfConversionReport report);
        PowerPointSlide slide = target.Slides.Single();

        Assert.Equal(new[] { ("Secret", true), ("Hidden box", true), ("x", true), ("Sales", false), ("Member", true), ("Slide 1", false), ("1", false), ("789iv", false) }, slide.TextBoxes.Select(box => (box.Text, box.Hidden)));
        PowerPointClassicComment comment = Assert.Single(slide.ClassicComments);
        Assert.Equal((32000, 52), (comment.Text.Length, comment.Author.Name.Length));
        Assert.Contains(report.Mappings, mapping => mapping.Feature == "annotations" && mapping.Status == OdfConversionMappingStatus.Approximated);
    }

    [Fact]
    public void ChartWordsAreWrittenOnlyWithoutItsPicture() {
        const string chart = "<draw:object><office:document><office:body><office:chart><chart:chart><chart:title><text:p>Sales</text:p></chart:title>" +
            "<table:table table:name=\"local-table\"><table:table-rows><table:table-row><table:table-cell office:value-type=\"string\"><text:p>North</text:p></table:table-cell>" +
            "</table:table-row></table:table-rows></table:table></chart:chart></office:chart></office:body></office:document></draw:object>";
        const string picture = "<draw:image><office:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==</office:binary-data></draw:image>";
        using PowerPointDocument target = Convert(string.Empty, string.Empty,
            "<draw:frame " + Box + ">" + chart + picture + "</draw:frame><draw:frame " + Box + ">" + chart + "</draw:frame>" +
            "<draw:frame " + Box + "><draw:object><office:document><office:body><office:text><text:p>Summary</text:p></office:text></office:body></office:document></draw:object></draw:frame>", out _);
        PowerPointSlide slide = target.Slides.Single();

        Assert.Contains("Sales", Assert.Single(slide.Images).AltText);
        Assert.Equal(new[] { "Sales; North", "Summary" }, slide.TextBoxes.Select(box => box.Text));
    }

    [Fact]
    public void ASlideShowsTheMasterTextFooterAndNumberItTurnsOn() {
        const string footer = "<draw:frame presentation:class=\"footer\" " + Box + "><draw:text-box><text:p><presentation:footer/></text:p></draw:text-box></draw:frame>";
        using PowerPointDocument target = Convert(
            "<style:style style:name=\"dp1\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:display-footer=\"true\" presentation:display-page-number=\"true\"/></style:style>" +
            "<style:style style:name=\"dp2\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:display-footer=\"false\" presentation:display-page-number=\"true\"/></style:style>",
            "<draw:rect " + Box + "><svg:desc>Stamp</svg:desc><text:p>Confidential</text:p></draw:rect>" + footer +
            "<draw:frame presentation:class=\"title\" " + Box + "><draw:text-box><text:p>Click to add a title</text:p></draw:text-box></draw:frame>" +
            "<draw:frame presentation:class=\"page-number\" " + NumberBox + "><draw:text-box><text:p>Page <text:page-number>&lt;number&gt;</text:page-number></text:p></draw:text-box></draw:frame>",
            string.Empty, out OdfConversionReport report,
            "<presentation:footer-decl presentation:name=\"f\">Quarterly</presentation:footer-decl>",
            "<draw:page draw:style-name=\"dp1\" draw:master-page-name=\"Standard\" presentation:use-footer-name=\"f\"/>" +
            "<draw:page draw:style-name=\"dp2\" draw:master-page-name=\"Standard\" presentation:use-footer-name=\"f\"/>");

        // Both slides take the text of the master page from their layout. Each slide saves its own number.
        PowerPointTextBox stamp = Assert.Single(target.Slides[0].Layout!.Shapes.OfType<PowerPointTextBox>(), static box => box.Text == "Confidential");
        Assert.Equal("Stamp", stamp.AltText);
        Assert.Equal(new[] { "Quarterly", "Page 1" }, target.Slides[0].TextBoxes.Select(box => box.Text));
        PowerPointTextBox number = Assert.Single(target.Slides[1].TextBoxes);
        Assert.Equal(("Page 2", PowerPointParagraphInlineKind.Field), (number.Text, number.Paragraphs[0].InlineNodes[1].Kind));
        Assert.Single(target.Slides[1].Layout!.Shapes.OfType<PowerPointTextBox>(), static box => box.Text == "Confidential");
        Assert.Contains(report.Mappings, mapping => mapping.Feature == "slide-headers-footers" && mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    [Fact]
    public void ShapesKeepTheirOutlinePaintLineAndAngleAndSlidesTheirMasterBackground() {
        using PowerPointDocument target = Convert(
            "<style:style style:name=\"back\" style:family=\"drawing-page\"><style:drawing-page-properties draw:fill=\"gradient\" draw:fill-gradient-name=\"Dusk\"/></style:style>" +
            "<style:style style:name=\"arrow\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"gradient\" draw:fill-gradient-name=\"Dusk\" draw:stroke=\"none\"/></style:style>" +
            "<style:style style:name=\"line\" style:family=\"graphic\"><style:graphic-properties draw:stroke=\"dash\" draw:stroke-dash=\"Long\" svg:stroke-color=\"#ff0000\" svg:stroke-width=\"0.1cm\" draw:marker-end=\"Tip\" draw:marker-end-width=\"0.4cm\"/></style:style>",
            "<draw:rect draw:style-name=\"arrow\" svg:x=\"0cm\" svg:y=\"19cm\" svg:width=\"28cm\" svg:height=\"1cm\"/>",
            "<draw:custom-shape draw:style-name=\"arrow\" svg:width=\"4cm\" svg:height=\"2cm\" draw:transform=\"rotate (0.5235987756) translate (5cm 5cm)\">" +
            "<draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:type=\"non-primitive\" draw:modifiers=\"60\" draw:enhanced-path=\"M 0 0 L ?f0 0 100 50 ?f0 100 0 100 Z N\"><draw:equation draw:name=\"f0\" draw:formula=\"$0 \"/></draw:enhanced-geometry></draw:custom-shape>" +
            "<draw:line draw:style-name=\"line\" svg:x1=\"2cm\" svg:y1=\"15cm\" svg:x2=\"12cm\" svg:y2=\"15cm\"/>", out _,
            styleDefinitions: "<draw:gradient draw:name=\"Dusk\" draw:style=\"linear\" draw:start-color=\"#102030\" draw:end-color=\"#f0e0d0\"/>" +
            "<draw:stroke-dash draw:name=\"Long\" draw:style=\"rect\" draw:dots1=\"1\" draw:dots1-length=\"0.8cm\" draw:distance=\"0.3cm\"/>" +
            "<draw:marker draw:name=\"Tip\" svg:viewBox=\"0 0 20 30\" svg:d=\"m10 0-10 30h20z\"/>", masterStyle: "back");
        using var saved = new MemoryStream(); target.Save(saved);
        using var package = new ZipArchive(new MemoryStream(saved.ToArray()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        XDocument slide = XDocument.Load(part);
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", p = "http://schemas.openxmlformats.org/presentationml/2006/main";

        Assert.NotNull(slide.Descendants(p + "bg").Single().Descendants(a + "gradFill").Single());
        XElement[] shapes = slide.Descendants(p + "spPr").ToArray();
        Assert.Equal(2, shapes.Length); // The strip of the master page is on the layout.
        Assert.Single(target.Slides[0].Layout!.Shapes, static shape => shape.Fill?.GradientStops?.Count > 1);
        Assert.Single(shapes[0].Descendants(a + "custGeom"));
        Assert.Single(shapes[0].Elements(a + "gradFill"));
        Assert.Equal(330 * 60000, (int)shapes[0].Element(a + "xfrm")!.Attribute("rot")!);
        XElement line = shapes[1].Element(a + "ln")!;
        Assert.True(line.Element(a + "prstDash") != null || line.Element(a + "custDash") != null);
        Assert.Single(line.Elements(a + "tailEnd"));
    }

    [Fact]
    public void AShapeThatStartsWithOneLineKeepsItsOtherParts() {
        using PowerPointDocument target = Convert("<style:style style:name=\"cross\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"none\" draw:stroke=\"solid\" svg:stroke-color=\"#ff0000\"/></style:style>", string.Empty,
            "<draw:custom-shape draw:style-name=\"cross\" " + Box + "><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:enhanced-path=\"M 0 0 L 100 100 N M 0 100 L 100 0 N\"/></draw:custom-shape>", out _);
        using var saved = new MemoryStream(); target.Save(saved);
        using var package = new ZipArchive(new MemoryStream(saved.ToArray()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement geometry = Assert.Single(XDocument.Load(part).Descendants(a + "custGeom"));
        Assert.Equal((2, 2), (geometry.Descendants(a + "moveTo").Count(), geometry.Descendants(a + "lnTo").Count()));
    }

    [Fact]
    public void LinesInScaledGroupsAndPictureFilledShapesAreDrawnWhole() {
        using PowerPointDocument target = Convert("<style:style style:name=\"picture\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"bitmap\" draw:fill-image-name=\"Dot\" draw:stroke=\"none\"/></style:style>", string.Empty,
            "<draw:g draw:transform=\"scale (2 2)\"><draw:line svg:x1=\"1cm\" svg:y1=\"3cm\" svg:x2=\"5cm\" svg:y2=\"1cm\"/></draw:g>" +
            "<draw:custom-shape draw:style-name=\"picture\" " + Box + "><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:enhanced-path=\"M 0 0 L 100 50 0 100 Z N\"/></draw:custom-shape>", out _,
            styleDefinitions: "<draw:fill-image draw:name=\"Dot\"><office:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==</office:binary-data></draw:fill-image>");
        PowerPointShape line = target.Slides[0].Shapes[0];
        Assert.Equal((2D, 2D, 8D, 4D), (Math.Round(line.Left.ToCentimeters(), 3), Math.Round(line.Top.ToCentimeters(), 3), Math.Round(line.Width.ToCentimeters(), 3), Math.Round(line.Height.ToCentimeters(), 3)));
        using var saved = new MemoryStream(); target.Save(saved);
        using var package = new ZipArchive(new MemoryStream(saved.ToArray()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement geometry = Assert.Single(XDocument.Load(part).Descendants(a + "custGeom"));
        Assert.Single(geometry.Parent!.Elements(a + "blipFill"));
        Assert.Null(Assert.Single(geometry.Descendants(a + "path")).Attribute("fill"));
    }

    [Fact]
    public void APictureThatFillsAMirroredShapeIsMirrored() {
        var halves = new OfficeRasterImage(2, 1);
        halves.SetPixel(0, 0, OfficeColor.Red);
        halves.SetPixel(1, 0, OfficeColor.Blue);
        using PowerPointDocument source = Convert("<style:style style:name=\"picture\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"bitmap\" draw:fill-image-name=\"Halves\" style:repeat=\"stretch\"/></style:style>", string.Empty,
            "<draw:rect draw:style-name=\"picture\" " + Box + "/>", out _,
            styleDefinitions: "<draw:fill-image draw:name=\"Halves\"><office:binary-data>" + System.Convert.ToBase64String(halves.ToBytes(OfficeImageExportFormat.Png)) + "</office:binary-data></draw:fill-image>");
        source.Slides[0].Shapes[0].HorizontalFlip = true;

        using var package = new ZipArchive(new MemoryStream(source.ConvertToOdpWithEvidence().Value.ToBytes()));
        using Stream picture = Assert.Single(package.Entries, static entry => entry.FullName.StartsWith("Pictures/", StringComparison.Ordinal)).Open();
        using var bytes = new MemoryStream();
        picture.CopyTo(bytes);
        OfficeRasterImage mirrored = OfficeRasterImage.Load(bytes.ToArray());
        Assert.Equal((OfficeColor.Blue, OfficeColor.Red), (mirrored.GetPixel(0, 0), mirrored.GetPixel(1, 0)));

        // A picture that stays upright while its shape turns does not in ODP.
        source.Slides[0].Shapes[0].Rotation = 90D;
        Assert.DoesNotContain(source.ConvertToOdpWithEvidence().Report.Mappings, static mapping => mapping.Feature == "shape-appearance");
        using PowerPointDocument upright = OfficeIMO.OpenDocument.Converters.Tests.PowerPointOdpPlaybackTests.Edit(source, static root =>
            root.Descendants().Single(static element => element.Name.LocalName == "blipFill").SetAttributeValue("rotWithShape", "0"));
        Assert.Contains(upright.ConvertToOdpWithEvidence().Report.Mappings, static mapping => mapping.Feature == "shape-appearance");
    }

    [Theory]
    [InlineData("M 0 0 L 60 0 60 60 0 60 Z M 40 40 L 100 40 100 100 40 100 Z N", true)]
    [InlineData("M 0 0 L 100 0 100 100 0 100 Z M 20 20 L 80 20 80 80 20 80 Z N", false)]
    public void OutlinesThatCrossAreReportedAndHolesAreNot(string path, bool reported) {
        using PowerPointDocument target = Convert("<style:style style:name=\"red\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#ff0000\" draw:stroke=\"none\"/></style:style>", string.Empty,
            "<draw:custom-shape draw:style-name=\"red\" " + Box + "><draw:enhanced-geometry svg:viewBox=\"0 0 100 100\" draw:enhanced-path=\"" + path + "\"/></draw:custom-shape>", out OdfConversionReport report);
        Assert.Equal(reported, report.HasSkippedOrUnsupported);
    }

    [Theory]
    [InlineData("draw:stroke=\"solid\"", true, false, null)]
    [InlineData("draw:stroke=\"dash\" draw:stroke-dash=\"Dots\" svg:stroke-opacity=\"25%\"", true, true, 0.25D)]
    [InlineData("draw:stroke=\"solid\" svg:stroke-opacity=\"0%\"", true, false, 0D)]
    [InlineData("draw:stroke=\"none\"", false, false, null)]
    [InlineData("", false, false, null)]
    public void APictureKeepsTheOutlineItDeclares(string stroke, bool framed, bool dashed, double? opacity) {
        using PowerPointDocument target = Convert("<style:style style:name=\"framed\" style:family=\"graphic\"><style:graphic-properties " + stroke + " svg:stroke-color=\"#ff0000\" svg:stroke-width=\"0.1cm\"/></style:style>", string.Empty,
            "<draw:frame draw:style-name=\"framed\" " + Box + "><draw:image><office:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==</office:binary-data></draw:image></draw:frame>", out _,
            styleDefinitions: "<draw:stroke-dash draw:name=\"Dots\" draw:style=\"rect\" draw:dots1=\"1\" draw:dots1-length=\"0.8cm\" draw:distance=\"0.3cm\"/>");
        PowerPointShape picture = Assert.Single(target.Slides[0].Shapes);
        Assert.Equal(framed ? "FF0000" : null, picture.StrokeColor?.ToRgbHex());
        using var saved = new MemoryStream(); target.Save(saved);
        using var package = new ZipArchive(new MemoryStream(saved.ToArray()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        Assert.Equal(dashed, XDocument.Load(part).Descendants().Any(element => element.Name.LocalName is "prstDash" or "custDash"));
        Assert.Equal(opacity, picture.StrokeOpacity);
    }

    [Fact]
    public void NumberedItemsCountOnThroughParagraphsWithoutALabel() {
        const string list = "<text:list-style style:name=\"steps\"><text:list-level-style-number text:level=\"1\" style:num-format=\"1\" style:num-suffix=\".\" text:start-value=\"3\"/></text:list-style>";
        using PowerPointDocument target = Convert(list, string.Empty, "<draw:frame " + Box + "><draw:text-box><text:list text:style-name=\"steps\"><text:list-item><text:p>One</text:p></text:list-item>" +
            "<text:list-item><text:p>Two</text:p><text:p>More</text:p></text:list-item><text:list-item><text:p>Three</text:p></text:list-item></text:list></draw:text-box></draw:frame>", out _);
        // PowerPoint counts on while the start value stays the same, and starts again after a paragraph without a number.
        Assert.Equal(new int?[] { 3, 3, null, 5 }, target.Slides[0].TextBoxes.Single().Paragraphs.Select(paragraph => paragraph.NumberingStartAt));
        string svg = Encoding.UTF8.GetString(target.ToImages(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg })[0].Bytes);
        string text = string.Join(" ", XDocument.Parse(svg).Descendants(XNamespace.Get("http://www.w3.org/2000/svg") + "text").Select(element => element.Value));
        Assert.Equal(new[] { "3.", "4.", "5." }, text.Split(' ').Where(word => word.EndsWith(".", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void TextBoxesArePaintedOnlyWithBasicFormatting(bool formatting) {
        OdpDocument source = OdpDocument.Create();
        OdpTextBox box = source.AddSlide().AddTextBox(OdfTestGeometry.Cm(1, 1, 8, 2), "Text");
        box.FillColor = OfficeColor.Parse("#336699");
        using PowerPointDocument target = source.ToPowerPoint(new OdpPowerPointExportOptions { IncludeBasicFormatting = formatting });
        Assert.Equal(formatting ? "336699" : null, target.Slides[0].TextBoxes.Single().FillColor?.ToRgbHex());
    }

    [Fact]
    public void MasterArtworkOverAFooterStaysOnTheSlide() {
        const string styles = "<style:style style:name=\"dp\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:display-footer=\"true\"/></style:style>" +
            "<style:style style:name=\"shade\" style:family=\"graphic\"><style:graphic-properties draw:fill=\"solid\" draw:fill-color=\"#ff0000\" draw:shadow=\"visible\"/></style:style>";
        using PowerPointDocument target = Convert(styles,
            "<draw:frame presentation:class=\"footer\" " + Box + "><draw:text-box><text:p><presentation:footer/></text:p></draw:text-box></draw:frame>" +
            "<draw:rect draw:name=\"Cover\" draw:style-name=\"shade\" " + Box + "/><draw:rect draw:name=\"Apart\" " + NumberBox + "/>", string.Empty, out OdfConversionReport report,
            "<presentation:footer-decl presentation:name=\"f\">Quarterly</presentation:footer-decl>",
            "<draw:page draw:style-name=\"dp\" draw:master-page-name=\"Standard\" presentation:use-footer-name=\"f\"/>");

        // A layout is behind the slide, where the footer would cover the rectangle.
        Assert.Equal("Cover", target.Slides[0].Shapes.Last().Name);
        Assert.Contains(target.Slides[0].Layout!.Shapes, static shape => shape.Name == "Apart");
        Assert.Contains(report.Mappings, static mapping => mapping.Feature == "shape-appearance" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Theory]
    [InlineData("PT5S", 5D)]
    [InlineData("P60D", null)]
    public void SlidesMoveOnByThemselvesOrTheReportSaysSo(string duration, double? seconds) {
        using PowerPointDocument target = Convert(
            "<style:style style:name=\"dp\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:transition-type=\"automatic\" presentation:duration=\"" + duration + "\"/></style:style>",
            string.Empty, string.Empty, out OdfConversionReport report, pages: "<draw:page draw:style-name=\"dp\" draw:master-page-name=\"Standard\"/>");
        Assert.Equal(seconds, target.Slides[0].TransitionAdvanceAfterSeconds);
        Assert.Equal(seconds == null, report.Mappings.Any(static mapping => mapping.Feature.Contains("transition") && mapping.Status == OdfConversionMappingStatus.Unsupported));
    }

    [Fact]
    public void NotesKeepTheIndentsOfTheirParagraphs() {
        using PowerPointDocument target = Convert(
            "<style:style style:name=\"in\" style:family=\"paragraph\"><style:paragraph-properties fo:margin-left=\"36pt\" fo:text-indent=\"-18pt\"/></style:style>", string.Empty,
            "<presentation:notes><draw:frame " + Box + "><draw:text-box><text:p text:style-name=\"in\">Remember</text:p></draw:text-box></draw:frame></presentation:notes>", out _);
        PowerPointParagraph paragraph = Assert.Single(target.Slides[0].Notes.Paragraphs, static item => item.Text == "Remember");
        Assert.Equal((36D, -18D), (paragraph.IndentStart!.Value.ToPoints(), paragraph.FirstLineIndent!.Value.ToPoints()));
    }

    [Fact]
    public void AnimationsBesideASlideTransitionAreReported() {
        using PowerPointDocument target = Convert(string.Empty, string.Empty, string.Empty, out OdfConversionReport report, pages:
            "<draw:page draw:id=\"page1\" draw:master-page-name=\"Standard\"><draw:rect xml:id=\"r1\" draw:id=\"r1\" " + Box + "/><anim:par presentation:node-type=\"timing-root\"><anim:par smil:begin=\"page1.begin\">" +
            "<anim:transitionFilter smil:type=\"fade\" smil:subtype=\"crossfade\"/><anim:set smil:targetElement=\"r1\" smil:attributeName=\"visibility\" smil:to=\"visible\"/></anim:par></anim:par></draw:page>");
        Assert.Equal(1, Assert.Single(report.Mappings, static mapping => mapping.Feature == "animations" && mapping.Status == OdfConversionMappingStatus.Unsupported).Count);
        Assert.DoesNotContain(report.Mappings, static mapping => mapping.Feature == "shape-appearance");
    }

    [Fact]
    public void AShapeTransitionInsideAnIterationIsReported() {
        using PowerPointDocument target = Convert(string.Empty, string.Empty, string.Empty, out OdfConversionReport report, pages:
            "<draw:page draw:id=\"page1\" draw:master-page-name=\"Standard\"><draw:rect xml:id=\"r1\" draw:id=\"r1\" " + Box + "/><anim:par presentation:node-type=\"timing-root\">" +
            "<anim:iterate smil:begin=\"r1.begin\" smil:targetElement=\"r1\"><anim:transitionFilter smil:type=\"fade\" smil:subtype=\"crossfade\"/></anim:iterate></anim:par></draw:page>");
        Assert.Equal(1, Assert.Single(report.Mappings, static mapping => mapping.Feature == "animations" && mapping.Status == OdfConversionMappingStatus.Unsupported).Count);
    }

    [Theory]
    [InlineData("irisWipe", "rectangle", "box(in)", 0)]
    [InlineData("fanWipe", "centerTop", "wedge", 1)]
    public void AReversedEffectWithoutACounterpartIsReported(string type, string subtype, string filter, int approximated) {
        using PowerPointDocument target = Convert(string.Empty, string.Empty, string.Empty, out OdfConversionReport report, pages:
            "<draw:page draw:id=\"page1\" draw:master-page-name=\"Standard\"><draw:rect xml:id=\"r1\" draw:id=\"r1\" " + Box + "/><anim:par presentation:node-type=\"timing-root\"><anim:seq presentation:node-type=\"main-sequence\">" +
            "<anim:par presentation:node-type=\"on-click\"><anim:transitionFilter smil:dur=\"1s\" smil:targetElement=\"r1\" smil:type=\"" + type + "\" smil:subtype=\"" + subtype + "\" smil:direction=\"reverse\"/></anim:par></anim:seq></anim:par></draw:page>");
        using var package = new ZipArchive(new MemoryStream(target.ToBytes()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        Assert.Equal(filter, (string?)Assert.Single(XDocument.Load(part).Descendants(), static element => element.Name.LocalName == "animEffect").Attribute("filter"));
        Assert.Equal(approximated, report.Mappings.Where(static mapping => mapping.Feature == "animation-timing").Sum(static mapping => mapping.Count));
    }

    [Theory]
    [InlineData("smil:begin=\"1s\"", 0)]
    [InlineData("smil:begin=\"other.end\"", 1)]
    [InlineData("smil:calcMode=\"discrete\"", 1)]
    public void AnActionWithoutAnEffectAroundItKeepsItsTimingOrIsReported(string timing, int approximated) {
        using PowerPointDocument target = Convert(string.Empty, string.Empty, string.Empty, out OdfConversionReport report, pages:
            "<draw:page draw:id=\"page1\" draw:master-page-name=\"Standard\"><draw:rect xml:id=\"r1\" draw:id=\"r1\" " + Box + "/><anim:par presentation:node-type=\"timing-root\"><anim:seq presentation:node-type=\"main-sequence\">" +
            "<anim:animateColor smil:dur=\"2s\" " + timing + " smil:targetElement=\"r1\" smil:attributeName=\"fillColor\" smil:from=\"#000000\" smil:to=\"#ff0000\"/></anim:seq></anim:par></draw:page>");
        using var package = new ZipArchive(new MemoryStream(target.ToBytes()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        // Only the action itself has a length, so nothing ends before it does.
        XElement time = Assert.Single(XDocument.Load(part).Descendants(), static element => (string?)element.Attribute("dur") == "2000");
        Assert.Equal("cBhvr", time.Parent!.Name.LocalName);
        Assert.Equal(approximated, report.Mappings.Where(static mapping => mapping.Feature == "animation-timing").Sum(static mapping => mapping.Count));
    }

    [Fact]
    public void ThePaintedBackgroundStaysBehindTheShapesOfTheMaster() {
        const string styles = "<style:style style:name=\"back\" style:family=\"drawing-page\"><style:drawing-page-properties draw:fill=\"gradient\" draw:fill-gradient-name=\"Glow\"/></style:style>";
        const string glow = "<draw:gradient draw:name=\"Glow\" draw:style=\"radial\" draw:start-color=\"#ffffff\" draw:end-color=\"#0000ff\"/>";
        string logo = "<draw:ellipse draw:name=\"Logo\" " + Box + "/>";
        using PowerPointDocument target = Convert(styles, logo, string.Empty, out _, styleDefinitions: glow, masterStyle: "back",
            pages: "<draw:page draw:master-page-name=\"Standard\"/><draw:page draw:master-page-name=\"Standard\"/><draw:page draw:master-page-name=\"Standard\" draw:style-name=\"back\"><draw:frame presentation:class=\"title\" " + Box + "><draw:text-box><text:p>Heading</text:p></draw:text-box></draw:frame></draw:page>");
        Assert.All(target.Slides.Take(2), static slide => Assert.Empty(slide.Shapes));
        // A slide with a background of its own has a layout of its own, under another name.
        Assert.Equal(new[] { "Standard", "Standard", "Standard 2" }, target.Slides.Select(static slide => slide.Layout!.Name));
        Assert.Equal(target.Slides[0].Layout!.Index, target.Slides[1].Layout!.Index);
        Assert.Equal(new[] { "Background", "Logo" }, target.Slides[0].Layout!.Shapes.Select(static shape => shape.Name));
        // A placeholder stays where a slide uses it, and no layout has a type that another presentation would replace with its own.
        Assert.Equal(PowerPointPlaceholderType.Title, Assert.Single(target.Slides[2].Layout!.Shapes, static shape => shape.Name is not ("Background" or "Logo")).ShapePlaceholderType);
        using (var package = new ZipArchive(new MemoryStream(target.ToBytes())))
            Assert.Equal(1, package.Entries.Count(static entry => {
                if (!entry.FullName.StartsWith("ppt/slideLayouts/slideLayout", StringComparison.Ordinal)) return false;
                using Stream part = entry.Open();
                return (string?)XDocument.Load(part).Root!.Attribute("type") == "title";
            }));
        Assert.Empty(target.ValidateDocument());

        // Shapes of a master that no slide shows are reported.
        OdpDocument source = OdpDocument.Create();
        OdpSlide slide = source.AddSlide("Own");
        source.MasterPages[0].Element.Add(new XElement(OdfNamespaces.Draw + "rect", new[] { "x", "y", "width", "height" }.Select(static name => new XAttribute(OdfNamespaces.Svg + name, "1cm"))));
        bool IsReported() => source.ConvertToPowerPointWithEvidence().Report.Mappings.Any(static mapping => mapping.Feature == "masters-layouts" && mapping.Status == OdfConversionMappingStatus.Approximated);
        Assert.False(IsReported());
        slide.Element.Attribute(OdfNamespaces.Draw + "master-page-name")!.Remove();
        Assert.True(IsReported());
    }

    [Fact]
    public void AVideoStaysWhenItsPictureCannotBeKept() {
        // A WebP picture, which slides cannot hold.
        const string picture = "UklGRhoAAABXRUJQVlA4TA0AAAAvAAAAEAcQERGIiP4HAA==";
        using PowerPointDocument target = Convert(string.Empty, string.Empty,
            "<draw:frame " + Box + "><draw:plugin xlink:href=\"https://example.com/clip.mp4\" draw:mime-type=\"video/mp4\"><draw:param draw:name=\"Mute\" draw:value=\"true\"/><draw:param draw:name=\"VolumeDB\" draw:value=\"-6\"/></draw:plugin>" +
            "<draw:image><office:binary-data>" + picture + "</office:binary-data></draw:image></draw:frame>", out OdfConversionReport report);
        Assert.True(Assert.Single(target.Slides[0].Shapes.OfType<PowerPointMedia>()).GetPlaybackOptions().Mute);
        Assert.Contains(report.Mappings, static mapping => mapping.Feature == "images" && mapping.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Contains(report.Mappings, static mapping => mapping.Feature == "media-playback" && mapping.Status == OdfConversionMappingStatus.Unsupported);
    }

    [Theory]
    [InlineData("", "en-GB")]
    [InlineData(" number:script=\"Latn\"", "en-Latn-GB")]
    public void ADateKeepsTheLanguageOfItsStyle(string script, string language) {
        using PowerPointDocument target = Convert(
            "<number:date-style xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" style:name=\"British\" number:language=\"en\" number:country=\"GB\"" + script + " number:automatic-order=\"true\">" +
            "<number:day/><number:text>/</number:text><number:month/><number:text>/</number:text><number:year number:style=\"long\"/></number:date-style>", string.Empty,
            "<draw:frame " + Box + "><draw:text-box><text:p><text:date style:data-style-name=\"British\">31/12/2026</text:date></text:p></draw:text-box></draw:frame>", out _);
        using var package = new ZipArchive(new MemoryStream(target.ToBytes()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        XElement field = Assert.Single(XDocument.Load(part).Descendants(a + "fld"));
        Assert.Equal(("31/12/2026", language), (field.Value, (string?)field.Element(a + "rPr")?.Attribute("lang")));

        // The language comes back, also when the whole paragraph states it.
        using PowerPointDocument inherited = OfficeIMO.OpenDocument.Converters.Tests.PowerPointOdpPlaybackTests.Edit(target, root => {
            XElement own = root.Descendants(a + "fld").Single();
            own.Element(a + "rPr")!.Attribute("lang")!.Remove();
            own.Parent!.Elements(a + "pPr").Remove();
            own.Parent.AddFirst(new XElement(a + "pPr", new XElement(a + "defRPr", new XAttribute("lang", language))));
        });
        foreach (PowerPointDocument source in new[] { target, inherited }) {
            XElement style = Assert.Single(source.ConvertToOdpWithEvidence().Value.Package.GetXml("content.xml").Descendants(OdfNamespaces.Number + "date-style"));
            Assert.Equal(language, string.Join("-", new[] { "language", "script", "country" }.Select(name => (string?)style.Attribute(OdfNamespaces.Number + name)).Where(static value => value != null)));
        }
    }

    [Fact]
    public void ABackgroundGradientBetweenTwoWideBordersKeepsItsHardEdges() {
        using PowerPointDocument target = Convert(
            "<style:style style:name=\"back\" style:family=\"drawing-page\"><style:drawing-page-properties draw:fill=\"gradient\" draw:fill-gradient-name=\"Band\"/></style:style>", string.Empty, string.Empty, out _,
            pages: "<draw:page draw:style-name=\"back\" draw:master-page-name=\"Standard\"/>",
            styleDefinitions: "<draw:gradient draw:name=\"Band\" draw:style=\"axial\" draw:start-color=\"#ffffff\" draw:end-color=\"#0000ff\" draw:border=\"100%\"/>");
        IReadOnlyList<OfficeGradientStop> stops = Assert.Single(target.Slides[0].Shapes, static shape => shape.Name == "Background").Fill!.GradientStops;
        Assert.Equal(new[] { 0D, 0.5D, 0.5D, 0.5D, 1D }, stops.Select(static stop => stop.Offset));
        Assert.Equal(OfficeColor.Blue, stops[3].Color);
    }

    [Fact]
    public void LinkedVideosKeepTheirPictureAndAngle() {
        const string picture = "<draw:image><office:binary-data>iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==</office:binary-data></draw:image>";
        using PowerPointDocument target = Convert(string.Empty, string.Empty,
            "<draw:frame svg:width=\"8cm\" svg:height=\"2cm\" draw:transform=\"rotate(-0.5235988) translate(6cm 5cm)\"><draw:plugin xlink:href=\"https://example.com/clip.mp4\" draw:mime-type=\"video/mp4\"/>" + picture + "</draw:frame>", out _);
        PowerPointMedia media = Assert.Single(target.Slides[0].Shapes.OfType<PowerPointMedia>());
        Assert.Equal(30D, media.Rotation!.Value, 2);
        byte[] preview = System.Convert.FromBase64String(picture.Substring(picture.IndexOf("iVB", StringComparison.Ordinal)).Split('<')[0]);
        using var package = new ZipArchive(new MemoryStream(target.ToBytes()));
        Assert.Contains(package.Entries.Where(static entry => entry.FullName.StartsWith("ppt/media/", StringComparison.Ordinal)), entry => {
            using var bytes = new MemoryStream();
            using Stream part = entry.Open();
            part.CopyTo(bytes);
            return bytes.ToArray().SequenceEqual(preview);
        });
    }

    [Theory]
    [InlineData("<number:month/><number:text>/</number:text><number:day/><number:text>/</number:text><number:year number:style=\"long\"/>", OdfConversionMappingStatus.Converted)]
    [InlineData("<number:year number:style=\"long\"/>", OdfConversionMappingStatus.Approximated)]
    [InlineData("<number:month number:style=\"long\" number:textual=\"true\"/><number:text> | </number:text><number:day/><number:text> | </number:text><number:year number:style=\"long\"/>", OdfConversionMappingStatus.Approximated)]
    public void ACurrentDateInAnotherFormIsReported(string form, OdfConversionMappingStatus status) {
        using PowerPointDocument target = Convert(
            "<style:style style:name=\"dp\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:display-date-time=\"true\"/></style:style>" +
            "<number:date-style xmlns:number=\"urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0\" style:name=\"D\" number:language=\"en\" number:country=\"US\">" + form + "</number:date-style>",
            "<draw:frame presentation:class=\"date-time\" " + Box + "><draw:text-box><text:p><presentation:date-time/></text:p></draw:text-box></draw:frame>", string.Empty, out OdfConversionReport report,
            "<presentation:date-time-decl presentation:name=\"d\" presentation:source=\"current-date\" style:data-style-name=\"D\">2026</presentation:date-time-decl>",
            "<draw:page draw:style-name=\"dp\" draw:master-page-name=\"Standard\" presentation:use-date-time-name=\"d\"/>");
        Assert.Equal("2026", Assert.Single(target.Slides[0].TextBoxes).Text);
        Assert.Equal(status, Assert.Single(report.Mappings, static mapping => mapping.Feature == "slide-headers-footers").Status);
    }

    [Fact]
    public void AnimationsKeepOneDelayTheirStepsAndColorsAndLooseOnesAreReported() {
        const string effect = "<anim:par smil:begin=\"1s\" presentation:node-type=\"after-previous\" presentation:preset-class=\"emphasis\" presentation:preset-id=\"ooo-emphasis-fill-color\">";
        using PowerPointDocument target = Convert(string.Empty, string.Empty, string.Empty, out OdfConversionReport report, pages:
            "<draw:page draw:id=\"page1\" draw:master-page-name=\"Standard\"><draw:rect xml:id=\"r1\" draw:id=\"r1\" " + Box + "/><anim:par presentation:node-type=\"timing-root\"><anim:seq presentation:node-type=\"main-sequence\">" +
            effect + "<anim:animateColor smil:dur=\"1s\" smil:targetElement=\"r1\" smil:attributeName=\"fillColor\" smil:from=\"hsl(-90,50%,40%)\" smil:to=\"#336699\"/>" +
            "<anim:animateColor smil:dur=\"1s\" smil:targetElement=\"r1\" smil:attributeName=\"fillColor\" smil:by=\"hsl(-90,0%,-10%)\"/>" +
            "<anim:animate smil:dur=\"1s\" smil:targetElement=\"r1\" smil:attributeName=\"x\" smil:calcMode=\"discrete\" smil:from=\"x\" smil:to=\"x+0.1\"/></anim:par>" +
            "</anim:seq></anim:par><anim:animate smil:dur=\"1s\" smil:targetElement=\"r1\" smil:attributeName=\"x\" smil:from=\"x\" smil:to=\"x+0.1\"/></draw:page>");
        Assert.Equal(1, Assert.Single(report.Mappings, static mapping => mapping.Feature == "animations" && mapping.Status == OdfConversionMappingStatus.Unsupported).Count);
        Assert.Empty(target.ValidateDocument());

        using var package = new ZipArchive(new MemoryStream(target.ToBytes()));
        using Stream part = package.GetEntry("ppt/slides/slide1.xml")!.Open();
        XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main", p = "http://schemas.openxmlformats.org/presentationml/2006/main";
        XElement timing = Assert.Single(XDocument.Load(part).Descendants(p + "timing"));
        Assert.Single(timing.Descendants(p + "cond"), static condition => (string?)condition.Attribute("delay") == "1000");
        Assert.Equal("discrete", (string?)Assert.Single(timing.Descendants(p + "anim")).Attribute("calcmode"));
        Assert.Equal(new[] { "16200000", "50000", "40000" }, Assert.Single(timing.Descendants(a + "hslClr")).Attributes().Select(static item => item.Value));
        Assert.Equal(new[] { "-5400000", "0", "-10000" }, Assert.Single(timing.Descendants(p + "hsl")).Attributes().Select(static item => item.Value));
    }

    private static PowerPointDocument Convert(string styles, string master, string page, out OdfConversionReport report, string declarations = "", string? pages = null, string styleDefinitions = "", string masterStyle = "") {
        string file = "<office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:anim=\"urn:oasis:names:tc:opendocument:xmlns:animation:1.0\" xmlns:smil=\"urn:oasis:names:tc:opendocument:xmlns:smil-compatible:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
            "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" " +
            "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" xmlns:xlink=\"http://www.w3.org/1999/xlink\" " +
            "xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\" xmlns:math=\"http://www.w3.org/1998/Math/MathML\" office:version=\"1.3\" " +
            "office:mimetype=\"application/vnd.oasis.opendocument.presentation\"><office:styles>" + styleDefinitions + "</office:styles><office:automatic-styles>" + styles +
            "<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"28cm\" fo:page-height=\"21cm\"/></style:page-layout></office:automatic-styles>" +
            "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\"" + (masterStyle.Length == 0 ? "" : " draw:style-name=\"" + masterStyle + "\"") + ">" + master + "</style:master-page></office:master-styles>" +
            "<office:body><office:presentation>" + declarations + (pages ?? "<draw:page draw:master-page-name=\"Standard\">" + page + "</draw:page>") +
            "</office:presentation></office:body></office:document>";
        OdfConversionResult<PowerPointDocument> result = OdpDocument.Load(new MemoryStream(Encoding.UTF8.GetBytes(file))).ConvertToPowerPointWithEvidence();
        report = result.Report;
        // The saved file must open again with the same text.
        using PowerPointDocument converted = result.Value;
        var saved = new MemoryStream();
        converted.Save(saved);
        saved.Position = 0;
        return PowerPointDocument.Load(saved);
    }
}
