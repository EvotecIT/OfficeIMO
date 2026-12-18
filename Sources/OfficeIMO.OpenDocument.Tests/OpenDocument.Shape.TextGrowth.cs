using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument.Testing;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentShapeTextGrowthTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void WidthGrowthHonorsHardBreaksAndKeepsSourceAndFixedHeight(bool flat, bool wrap) {
        var document = Create("Alpha beta gamma delta END\nShort", height: 60); var box = document.Pages[0].Shapes[0];
        box.AutoGrowWidth = true; box.WrapText = wrap;
        box.Paragraphs[0].IndentStart = OfficeLength.Points(8); box.Paragraphs[0].IndentEnd = OfficeLength.Points(6);
        box.Paragraphs[0].EnsureStyle().FirstLineIndent = OfficeLength.Points(4); box.Paragraphs[0].Alignment = OfficeAlignment.Right;
        using var stream = new MemoryStream();
        if (flat) document.Save(stream, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report }); else document.Save(stream);
        stream.Position = 0; var loaded = flat ? OdgDocument.Load(stream) : OdgDocument.Load(stream);
        string[] before = XmlState(loaded);
        var result = loaded.Pages[0].ProjectDrawing().RequireSupported();
        var paint = Paint(result); var text = Assert.Single(result.Value.Elements.OfType<OfficeDrawingRichText>());
        Assert.InRange(paint.Shape.Width, 160, 350); Assert.Equal(60, paint.Shape.Height);
        Assert.Equal(paint.Shape.Width, text.Width); Assert.Equal(paint.Shape.Height, text.Height);
        Assert.All(text.Paragraphs.SelectMany(p => p.Runs), r => Assert.Equal(12, r.FontSize.ToPoints()));
        var svg = XDocument.Parse(OfficeDrawingSvgExporter.ToSvg(result.Value));
        var lines = svg.Descendants(XNamespace.Get("http://www.w3.org/2000/svg") + "text").Select(e => e.Value).ToArray();
        Assert.Contains("Alpha beta gamma delta END", lines); Assert.Contains("Short", lines);
        Assert.Equal(40, loaded.Pages[0].Shapes[0].Bounds.Width.ToPoints()); Assert.Equal(before, XmlState(loaded));
    }

    [Fact]
    public void BothAxesGrowWidthBeforeHeightAndOnlyWrapAfterWidthCap() {
        var document = Create(string.Join(" ", Enumerable.Repeat("Alpha beta gamma delta", 4)), height: 24);
        var page = document.Pages[0]; var box = page.Shapes[0]; box.AutoGrowWidth = true; box.AutoGrowHeight = true;
        var probe = page.ProjectDrawing();
        Assert.True(!probe.Report.HasSkippedOrUnsupported, string.Join("\n", probe.Report.Mappings.Select(m => m.Feature + " " + m.Status + " " + m.Message)));
        var unrestricted = Paint(probe);
        Assert.True(unrestricted.Shape.Width > 400); Assert.Equal(24, unrestricted.Shape.Height);
        box.TextBoxMinimumWidth = OfficeLength.Points(40); box.TextBoxMaximumWidth = OfficeLength.Points(160);
        box.TextBoxMinimumHeight = OfficeLength.Points(24); box.TextBoxMaximumHeight = OfficeLength.Points(400);
        string[] before = XmlState(document);
        var capped = Paint(page.ProjectDrawing().RequireSupported());
        Assert.Equal(160, capped.Shape.Width); Assert.InRange(capped.Shape.Height, 24.001, 399);
        Assert.Equal(before, XmlState(document));
        box.TextBoxMaximumHeight = OfficeLength.Points(24);
        var clipped = page.ProjectDrawing(); Assert.Equal(24, Paint(clipped).Shape.Height); AssertClipped(clipped.Report);
        Assert.Throws<OdfConversionLossException>(() => page.ProjectDrawing().RequireSupported());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void WidthCapReportsHorizontalOrVerticalClippingWhenHeightIsFixed(bool wrap) {
        var document = Create("Alpha beta gamma delta END", height: 24); var page = document.Pages[0]; var box = page.Shapes[0];
        box.AutoGrowWidth = true; box.WrapText = wrap;
        box.TextBoxMinimumWidth = OfficeLength.Points(40); box.TextBoxMaximumWidth = OfficeLength.Points(60);
        string[] before = XmlState(document); var result = page.ProjectDrawing();
        Assert.Equal(60, Paint(result).Shape.Width); Assert.Equal(24, Paint(result).Shape.Height); AssertClipped(result.Report);
        Assert.Throws<OdfConversionLossException>(() => page.ProjectDrawing().RequireSupported());
        Assert.Equal(before, XmlState(document));
    }

    [Fact]
    public void WidthMeasurementUsesCompleteBodyAndCurrentFontBeforeAttachmentResolution() {
        var document = Create(OdfTextFittingTestFonts.Body, height: 40); var page = document.Pages[0]; var box = page.Shapes[0];
        box.AutoGrowWidth = true; box.Paragraphs[0].FontFamily = OdfTextFittingTestFonts.Family;
        var target = page.Shapes.AddRectangle(new OfficeRect(OfficeLength.Points(500), OfficeLength.Points(30), OfficeLength.Points(40), OfficeLength.Points(40)), "Target");
        var connector = page.Shapes.AddConnector(new OfficePoint(60, 50), new OfficePoint(500, 50));
        connector.StrokeColor = OfficeColor.Parse("#204060");
        connector.AttachStart(box.AddGluePoint(OdgGluePointAlignment.Right)); connector.AttachEnd(target.AddGluePoint(OdgGluePointAlignment.Left));
        string[] before = XmlState(document); double[] widths = new double[2];
        foreach (bool wide in new[] { false, true }) {
            var result = page.ProjectDrawing(OdfTextFittingTestFonts.Profile(wide), OfficeLossPolicy.Report).RequireSupported();
            var text = Assert.Single(result.Value.Elements.OfType<OfficeDrawingRichText>()); widths[wide ? 1 : 0] = text.Width;
            var line = Assert.Single(result.Value.Elements.OfType<OfficeDrawingShape>(), s => s.Shape.Kind == OfficeShapeKind.Line);
            Assert.InRange(Math.Abs(line.X + line.Shape.Points[0].X - (20 + text.Width)), 0, .001);
        }
        Assert.True(widths[1] > widths[0]); Assert.Equal(before, XmlState(document));
    }

    [Fact]
    public void BothAxesCanGrowFromZeroInstanceMinima() {
        var document = Create("Body", height: 24); var box = document.Pages[0].Shapes[0];
        box.AutoGrowWidth = true; box.AutoGrowHeight = true;
        box.TextBoxMinimumWidth = OfficeLength.Points(0); box.TextBoxMinimumHeight = OfficeLength.Points(0);
        var result = document.Pages[0].ProjectDrawing().RequireSupported();
        Assert.InRange(Paint(result).Shape.Width, 1, 39.999); Assert.InRange(Paint(result).Shape.Height, 1, 23.999);
    }

    [Fact]
    public void RightAlignedUnderlinedWidthGrowthContainsCompletePaint() {
        var document = Create("Alpha beta gamma delta END", height: 60); var page = document.Pages[0]; var box = page.Shapes[0];
        box.AutoGrowWidth = true; box.WrapText = false;
        box.Paragraphs[0].Alignment = OfficeAlignment.Right; box.Paragraphs[0].Underline = true;
        string[] before = XmlState(document);
        var result = page.ProjectDrawing().RequireSupported();
        Assert.False(result.Report.HasSkippedOrUnsupported); Assert.True(Paint(result).Shape.Width > 40);
        Assert.Contains("Alpha beta gamma delta END", OfficeDrawingSvgExporter.ToSvg(result.Value));
        Assert.Equal(before, XmlState(document));
    }

    [Fact]
    public void UnsupportedWidthGrowthKeepsOrdinaryFixedFrameAlignment() {
        var document = Create("Alpha beta gamma delta END", height: 60); var page = document.Pages[0]; var box = page.Shapes[0];
        box.WrapText = false; box.TextVerticalAlignment = OdfTextAreaVerticalAlignment.Middle;
        box.Paragraphs[0].Alignment = OfficeAlignment.Right; box.Paragraphs[0].Underline = true;
        string ordinary = OfficeDrawingSvgExporter.ToSvg(page.ProjectDrawing().Value);
        box.AutoGrowWidth = true; string[] before = XmlState(document);
        var result = page.ProjectDrawing();
        Assert.Contains(result.Report.Mappings, m => m.Feature.EndsWith(":text-auto-size", StringComparison.Ordinal) &&
            m.Status == OdfConversionMappingStatus.Unsupported);
        Assert.Equal(ordinary, OfficeDrawingSvgExporter.ToSvg(result.Value));
        Assert.Equal(40, Paint(result).Shape.Width); Assert.Equal(before, XmlState(document));
    }

    private static OdgDocument Create(string text, double height) {
        var document = OdgDocument.Create(); var box = document.AddPage().Shapes.AddTextBox(new OfficeRect(
            OfficeLength.Points(20), OfficeLength.Points(30), OfficeLength.Points(40), OfficeLength.Points(height)), text, "Growth");
        box.AutoGrowWidth = false; box.AutoGrowHeight = false; box.WrapText = true;
        box.TextVerticalAlignment = OdfTextAreaVerticalAlignment.Top;
        box.TextPadding = new OfficeInsets(OfficeLength.Points(2), OfficeLength.Points(2), OfficeLength.Points(2), OfficeLength.Points(2));
        box.Paragraphs[0].FontSize = OfficeLength.Points(12); box.FillColor = OfficeColor.Parse("#e0f0ff");
        return document;
    }
    private static OfficeDrawingShape Paint(OdfConversionResult<OfficeDrawing> result) => Shapes(result.Value).Single(s => s.Shape.Kind == OfficeShapeKind.Rectangle);
    private static System.Collections.Generic.IEnumerable<OfficeDrawingShape> Shapes(OfficeDrawing drawing) {
        foreach (var element in drawing.Elements) {
            if (element is OfficeDrawingShape shape) yield return shape;
            // A growing frame can extend beyond the page and retain its paint in a transformed group.
            else if (element is OfficeDrawingEffectGroup group)
                foreach (var child in Shapes(group.Drawing)) yield return child;
        }
    }
    private static string[] XmlState(OdfDocument document) => new[] { document.GetXml("content.xml").ToString(), document.GetXml("styles.xml").ToString() };
    private static void AssertClipped(OdfConversionReport report) => Assert.Contains(report.Mappings,
        m => m.Feature.EndsWith(":text-clipped", StringComparison.Ordinal) && m.Status == OdfConversionMappingStatus.Unsupported);
}
