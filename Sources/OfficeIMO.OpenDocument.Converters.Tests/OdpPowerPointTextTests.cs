using System.Text;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class OdpPowerPointTextTests {
    private const string Box = "svg:x=\"2cm\" svg:y=\"3cm\" svg:width=\"8cm\" svg:height=\"2cm\"";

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

        Assert.Equal(new[] { "Rounded", "Grouped", "Linked", "Arrow", "Agree", "x" }, slide.TextBoxes.Select(box => box.Text));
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

        Assert.Equal(new[] { ("Secret", true), ("x", true), ("Sales", false), ("Member", true), ("Slide 1", false), ("1", false), ("789iv", false) }, slide.TextBoxes.Select(box => (box.Text, box.Hidden)));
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
            "<style:style style:name=\"dp2\" style:family=\"drawing-page\"><style:drawing-page-properties presentation:display-footer=\"false\"/></style:style>",
            "<draw:rect " + Box + "><svg:desc>Stamp</svg:desc><text:p>Confidential</text:p></draw:rect>" + footer +
            "<draw:frame presentation:class=\"title\" " + Box + "><draw:text-box><text:p>Click to add a title</text:p></draw:text-box></draw:frame>" +
            "<draw:frame presentation:class=\"page-number\" " + Box + "><draw:text-box><text:p>Page <text:page-number>&lt;number&gt;</text:page-number></text:p></draw:text-box></draw:frame>",
            string.Empty, out OdfConversionReport report,
            "<presentation:footer-decl presentation:name=\"f\">Quarterly</presentation:footer-decl>",
            "<draw:page draw:style-name=\"dp1\" draw:master-page-name=\"Standard\" presentation:use-footer-name=\"f\"/>" +
            "<draw:page draw:style-name=\"dp2\" draw:master-page-name=\"Standard\" presentation:use-footer-name=\"f\"/>");

        Assert.Equal(new[] { "Confidential", "Quarterly", "Page 1" }, target.Slides[0].TextBoxes.Select(box => box.Text));
        Assert.Equal("Stamp", target.Slides[0].TextBoxes.First().AltText);
        Assert.Equal(new[] { "Confidential" }, target.Slides[1].TextBoxes.Select(box => box.Text));
        Assert.Contains(report.Mappings, mapping => mapping.Feature == "slide-headers-footers" && mapping.Status == OdfConversionMappingStatus.Unsupported && mapping.Count == 1);
    }

    private static PowerPointDocument Convert(string styles, string master, string page, out OdfConversionReport report, string declarations = "", string? pages = null) {
        string file = "<office:document xmlns:office=\"urn:oasis:names:tc:opendocument:xmlns:office:1.0\" xmlns:style=\"urn:oasis:names:tc:opendocument:xmlns:style:1.0\" " +
            "xmlns:text=\"urn:oasis:names:tc:opendocument:xmlns:text:1.0\" xmlns:draw=\"urn:oasis:names:tc:opendocument:xmlns:drawing:1.0\" xmlns:form=\"urn:oasis:names:tc:opendocument:xmlns:form:1.0\" " +
            "xmlns:fo=\"urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0\" xmlns:svg=\"urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0\" xmlns:dc=\"http://purl.org/dc/elements/1.1/\" " +
            "xmlns:presentation=\"urn:oasis:names:tc:opendocument:xmlns:presentation:1.0\" xmlns:table=\"urn:oasis:names:tc:opendocument:xmlns:table:1.0\" xmlns:chart=\"urn:oasis:names:tc:opendocument:xmlns:chart:1.0\" xmlns:math=\"http://www.w3.org/1998/Math/MathML\" office:version=\"1.3\" " +
            "office:mimetype=\"application/vnd.oasis.opendocument.presentation\"><office:automatic-styles>" + styles +
            "<style:page-layout style:name=\"pm1\"><style:page-layout-properties fo:page-width=\"28cm\" fo:page-height=\"21cm\"/></style:page-layout></office:automatic-styles>" +
            "<office:master-styles><style:master-page style:name=\"Standard\" style:page-layout-name=\"pm1\">" + master + "</style:master-page></office:master-styles>" +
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
