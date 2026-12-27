using System.Xml.Linq;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentOdgTextClippingTests {
    [Theory]
    [InlineData("left-margin")]
    [InlineData("right-margin")]
    [InlineData("both-margins")]
    [InlineData("tab")]
    public void UnwrappedFramesKeepFiniteParagraphAndTabConstraints(string constraint) {
        var document = OdgDocument.Create(); var page = document.AddPage();
        var shape = page.Shapes.AddTextBox(Bounds(40, 30), "END_MARKER", "Constrained");
        Configure(shape, OdfTextAreaVerticalAlignment.Top);
        var paragraph = shape.Paragraphs[0];
        if (constraint == "tab") {
            paragraph.Text = "A\tB";
            paragraph.TabStops(new[] { new OdfTabStop(OfficeLength.Points(60)) });
        } else {
            paragraph.IndentStart = OfficeLength.Points(constraint == "left-margin" ? 40 : constraint == "both-margins" ? 20 : 0);
            paragraph.IndentEnd = OfficeLength.Points(constraint == "right-margin" ? 40 : constraint == "both-margins" ? 20 : 0);
        }
        string[] before = XmlState(document); var result = page.ProjectDrawing();
        Assert.True(IsClipped(result.Report));
        Assert.Equal(paragraph.Text, Assert.Single(result.Value.Elements.OfType<OfficeDrawingRichText>()).PlainText);
        Assert.Throws<OdfConversionLossException>(() => page.ProjectDrawing().RequireSupported());
        if (constraint != "tab") Assert.DoesNotContain("END_MARKER", SvgText(result.Value));
        Assert.Equal(before, XmlState(document));
    }

    [Theory]
    [InlineData("left")]
    [InlineData("center")]
    [InlineData("right")]
    public void OrdinaryUnwrappedBodyCanStillOverhangItsFiniteFrame(string alignment) {
        var document = OdgDocument.Create(); var page = document.AddPage();
        var shape = page.Shapes.AddTextBox(Bounds(40, 30), "A long complete unwrapped caption", "Overhang");
        Configure(shape, OdfTextAreaVerticalAlignment.Top); shape.Paragraphs[0].Alignment = (OfficeAlignment)Enum.Parse(typeof(OfficeAlignment), alignment, true);
        var result = page.ProjectDrawing().RequireSupported();
        Assert.False(IsClipped(result.Report));
        // Each wrapped line is an element of its own, and which spaces end a line depends on the font.
        Assert.Equal(shape.Text.Replace(" ", string.Empty), SvgText(result.Value).Replace(" ", string.Empty));
    }

    [Theory]
    [InlineData("frame", 4, OdfTextAreaVerticalAlignment.Top, false)]
    [InlineData("frame", 20, OdfTextAreaVerticalAlignment.Top, false)]
    [InlineData("frame", 14, OdfTextAreaVerticalAlignment.Bottom, true)]
    [InlineData("frame", 40, OdfTextAreaVerticalAlignment.Middle, false)]
    [InlineData("rect", 4, OdfTextAreaVerticalAlignment.Top, false)]
    [InlineData("ellipse", 4, OdfTextAreaVerticalAlignment.Top, false)]
    [InlineData("line", 4, OdfTextAreaVerticalAlignment.Top, true)]
    [InlineData("connector", 4, OdfTextAreaVerticalAlignment.Top, true)]
    public void CondensedLineBoxesReportActualPlacedGlyphClipping(string kind, double height,
        OdfTextAreaVerticalAlignment vertical, bool clipped) {
        var document = OdgDocument.Create(); var page = document.AddPage();
        OdgShape shape = kind switch {
            "rect" => page.Shapes.AddRectangle(Bounds(140, height), "Body"),
            "ellipse" => page.Shapes.AddEllipse(Bounds(140, height), "Body"),
            "line" => page.Shapes.AddLine(OfficeLength.Points(20), OfficeLength.Points(30), OfficeLength.Points(160), OfficeLength.Points(30), "Body"),
            "connector" => page.Shapes.AddConnector(new OfficePoint(20, 30), new OfficePoint(160, 30)),
            _ => page.Shapes.AddTextBox(Bounds(140, height), "END_MARKER", "Body")
        };
        if (kind != "frame") shape.AddParagraph("END_MARKER");
        Configure(shape, vertical); shape.Paragraphs[0].LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(4));
        string[] before = XmlState(document); var result = page.ProjectDrawing();
        Assert.Equal(clipped, IsClipped(result.Report)); Assert.Contains("END_MARKER", SvgText(result.Value));
        if (clipped) Assert.Throws<OdfConversionLossException>(() => page.ProjectDrawing().RequireSupported());
        else Assert.False(page.ProjectDrawing().RequireSupported().Report.HasSkippedOrUnsupported);
        Assert.Equal(before, XmlState(document));
    }

    private static void Configure(OdgShape shape, OdfTextAreaVerticalAlignment vertical) {
        shape.Paragraphs[0].FontSize = OfficeLength.Points(12); shape.TextVerticalAlignment = vertical; shape.WrapText = false;
        shape.TextPadding = new OfficeInsets(OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(0));
    }
    private static bool IsClipped(OdfConversionReport report) => report.Mappings.Any(m =>
        m.Feature.EndsWith(":text-clipped", StringComparison.Ordinal) && m.Status == OdfConversionMappingStatus.Unsupported);
    private static OfficeRect Bounds(double width, double height) => new(OfficeLength.Points(20), OfficeLength.Points(30), OfficeLength.Points(width), OfficeLength.Points(height));
    private static string SvgText(OfficeDrawing drawing) => string.Concat(XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(drawing))
        .Descendants(XNamespace.Get("http://www.w3.org/2000/svg") + "text").Select(e => e.Value));
    private static string[] XmlState(OdfDocument document) => new[] { document.GetXml("content.xml").ToString(), document.GetXml("styles.xml").ToString() };
}
