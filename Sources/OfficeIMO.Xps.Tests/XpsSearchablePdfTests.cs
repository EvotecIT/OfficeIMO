using System.Xml.Linq;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Xps.Tests;

public sealed class XpsSearchablePdfTests {
    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void PdfRetainsUnicodeClustersAndSpacesWithoutChangingPaint(XpsFormat format) {
        var doc = Create(format); var page = doc.Pages[0];
        var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("UnicodeString", "fi A😀");
        run.SetAttributeValue("Indices", "(2:1)36,60;3,25;36,60;(2:1)36,60");
        page.ReplaceMarkup(xml);
        var spans = page.ToSvg().TextSpans;
        Assert.Equal(new[] { "fi ", "A", "😀" }, spans.Select(s => s.Text));
        var bytes = doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report });
        var pdf = PdfDocument.Load(new System.IO.MemoryStream(bytes));
        Assert.Equal("fi A😀", pdf.ExtractText().Trim());
        var expected = OfficeDrawingRasterRenderer.Render(page.ToDrawing());
        var actual = OfficeDrawingRasterRenderer.Render(PdfDocument.Load(new System.IO.MemoryStream(bytes)).Render.Drawing(1), 96D / 72D);
        for (int y = 0; y < expected.Height; y++) for (int x = 0; x < expected.Width; x++)
            Assert.InRange(Math.Abs(expected.GetPixel(x, y).R - actual.GetPixel(x, y).R), 0, 8);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeTransformsCarryClusterSelectionGeometry(bool sideways) {
        var doc = Create(XpsFormat.OpenXps); var page = doc.Pages[0];
        var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("IsSideways", sideways ? "true" : "false");
        run.SetAttributeValue("UnicodeString", "A"); page.ReplaceMarkup(xml);
        var original = Assert.Single(page.ToSvg().TextSpans);
        run.Remove(); run.SetAttributeValue("RenderTransform", "1,0.2,0.3,1,5,6");
        xml.Add(new XElement(xml.Name.Namespace + "Canvas", new XAttribute("RenderTransform", "0,1,-1,0,140,10"), run));
        page.ReplaceMarkup(xml);
        var transformed = Assert.Single(page.ToSvg().TextSpans);
        var matrix = new OfficeTransform(1, .2, .3, 1, 5, 6).Then(new OfficeTransform(0, 1, -1, 0, 140, 10));
        Assert.Equal(matrix.TransformPoint(original.TopLeft), transformed.TopLeft);
        Assert.Equal(matrix.TransformPoint(original.BottomRight), transformed.BottomRight);
        var pdf = PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        Assert.Equal("A", pdf.ExtractText().Trim());
    }

    [Theory]
    [InlineData(XpsFormat.Xps)]
    [InlineData(XpsFormat.OpenXps)]
    public void SidewaysSelectionUsesRunCellsAndRetainsExplicitOffsets(XpsFormat format) {
        var doc = Create(format); var page = doc.Pages[0];
        var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("IsSideways", "true");
        run.SetAttributeValue("UnicodeString", "Searchable"); page.ReplaceMarkup(xml);
        var spans = page.ToSvg().TextSpans;
        Assert.All(spans, span => {
            Assert.Equal(spans[0].TopLeft.Y, span.TopLeft.Y);
            Assert.Equal(spans[0].BottomLeft.Y, span.BottomLeft.Y);
        });
        run.SetAttributeValue("UnicodeString", "AA");
        run.SetAttributeValue("Indices", "36,100;36,100,0,25"); page.ReplaceMarkup(xml);
        spans = page.ToSvg().TextSpans;
        Assert.Equal(spans[0].TopLeft.Y - 6, spans[1].TopLeft.Y, 8);
        Assert.Equal("AA", PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText().Replace("\n", "").Trim());
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    public void ExplicitAdvancesKeepSelectionCellsAdjacentDespiteInkOverhang(bool rtl, bool sideways) {
        var doc = Create(XpsFormat.OpenXps); var page = doc.Pages[0];
        var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("UnicodeString", "AAA");
        run.SetAttributeValue("Indices", "36,50;36,70;36,90");
        run.SetAttributeValue("BidiLevel", rtl ? "1" : "0");
        run.SetAttributeValue("IsSideways", sideways ? "true" : "false");
        run.SetAttributeValue("OriginX", "100"); page.ReplaceMarkup(xml);
        var spans = page.ToSvg().TextSpans;
        double[] widths = { 12, 16.8, 21.6 };
        for (int i = 0; i < spans.Count; i++) {
            Assert.Equal(widths[i], Math.Abs(spans[i].BottomRight.X - spans[i].BottomLeft.X), 8);
            if (i > 0) Assert.Equal(spans[i - 1].BottomRight, spans[i].BottomLeft);
        }
        run.SetAttributeValue("RenderTransform", "1,0.2,0.3,1,5,6"); page.ReplaceMarkup(xml);
        spans = page.ToSvg().TextSpans;
        for (int i = 1; i < spans.Count; i++) Assert.Equal(spans[i - 1].BottomRight, spans[i].BottomLeft);
        Assert.Equal("AAA", PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText().Trim());
    }

    [Fact]
    public void RtlAndZeroAdvanceClustersKeepNativePositions() {
        var page = Create(XpsFormat.Xps).Pages[0]; var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("UnicodeString", "אב"); run.SetAttributeValue("Indices", "36,100;36,0,25,10");
        run.SetAttributeValue("BidiLevel", "1"); page.ReplaceMarkup(xml);
        var spans = page.ToSvg().TextSpans;
        Assert.Equal("אב", string.Concat(spans.Select(s => s.Text)));
        Assert.True(spans[0].BottomRight.X < spans[0].BottomLeft.X);
        Assert.True(spans[1].BottomRight.X < spans[1].BottomLeft.X);
        Assert.True(spans[1].TopLeft.X < spans[0].TopLeft.X);
        Assert.NotEmpty(page.Document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    [Fact]
    public void DecorativeVisualBrushTextDoesNotBecomeDuplicateSearchContent() {
        var doc = Create(XpsFormat.Xps); var page = doc.Pages[0]; var xml = page.GetMarkup();
        var run = xml.Elements().Single(); run.Remove(); var ns = xml.Name.Namespace;
        xml.Add(new XElement(ns + "Path", new XAttribute("Data", "M0,0H200V100H0Z"),
            new XElement(ns + "Path.Fill", new XElement(ns + "VisualBrush",
                new XAttribute("Viewbox", "0,0,200,100"), new XAttribute("Viewport", "0,0,200,100"),
                new XAttribute("ViewboxUnits", "Absolute"), new XAttribute("ViewportUnits", "Absolute"),
                new XElement(ns + "VisualBrush.Visual", run)))));
        page.ReplaceMarkup(xml);
        Assert.Empty(page.ToSvg().TextSpans);
        var pdf = PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))); Assert.Equal("", pdf.ExtractText().Trim());
    }

    [Fact]
    public void OffsetsMoveSelectionAndSingularTransformsRemoveIt() {
        var page = Create(XpsFormat.Xps).Pages[0]; var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("UnicodeString", "A"); run.SetAttributeValue("Indices", "36,100"); page.ReplaceMarkup(xml);
        var original = Assert.Single(page.ToSvg().TextSpans);
        run.SetAttributeValue("Indices", "36,100,50,25"); page.ReplaceMarkup(xml);
        var shifted = Assert.Single(page.ToSvg().TextSpans);
        Assert.Equal(original.TopLeft.X + 12, shifted.TopLeft.X, 8);
        Assert.Equal(original.TopLeft.Y - 6, shifted.TopLeft.Y, 8);
        run.SetAttributeValue("RenderTransform", "0,0,0,0,0,0"); page.ReplaceMarkup(xml);
        Assert.Empty(page.ToSvg().TextSpans);
    }

    [Fact]
    public void SourceTextSurvivesClippingButGlyphOnlyRunsDoNotInventUnicode() {
        var doc = Create(XpsFormat.Xps); var page = doc.Pages[0]; var xml = page.GetMarkup(); var run = xml.Elements().Single();
        run.SetAttributeValue("Clip", "M0,0H1V1H0Z"); run.SetAttributeValue("Opacity", "0"); page.ReplaceMarkup(xml);
        Assert.Equal("Hello", PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText().Trim());
        run.Attribute("UnicodeString")!.Remove(); run.SetAttributeValue("Indices", "36,100"); page.ReplaceMarkup(xml);
        Assert.Empty(page.ToSvg().TextSpans);
        Assert.Equal("", PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText().Trim());
    }

    [Theory]
    [InlineData("  A  B  ")]
    [InlineData("    ")]
    public void WhitespaceMergingPreservesExactSourceText(string text) {
        var page = Create(XpsFormat.Xps).Pages[0]; var xml = page.GetMarkup();
        xml.Elements().Single().SetAttributeValue("UnicodeString", text); page.ReplaceMarkup(xml);
        Assert.Equal(text, string.Concat(page.ToSvg().TextSpans.Select(s => s.Text)));
        Assert.NotEmpty(page.Document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    [Fact]
    public void BlankPagesRetainTheirSequenceAndSizes() {
        var doc = XpsDocument.Create(); doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(100), global::OfficeIMO.OfficeLength.Pixels(200))); doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(300), global::OfficeIMO.OfficeLength.Pixels(400)));
        var pdf = PdfDocument.Load(new System.IO.MemoryStream(doc.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report })));
        Assert.Equal(2, pdf.Pages.Count);
        Assert.Equal(new OfficePageSize(OfficeLength.Points(75D), OfficeLength.Points(150D)), pdf.Pages[0].GetPageSize());
        Assert.Equal(new OfficePageSize(OfficeLength.Points(225D), OfficeLength.Points(300D)), pdf.Pages[1].GetPageSize());
    }

    private static XpsDocument Create(XpsFormat format) {
        var doc = XpsDocument.Create(new XpsCreateOptions { Format = format });
        string font = doc.AddFont(File.ReadAllBytes(Path.Combine(AppContext.BaseDirectory, "Fixtures", "RobotoFlex.ttf")));
        doc.AddPage(new global::OfficeIMO.OfficePageSize(global::OfficeIMO.OfficeLength.Pixels(200), global::OfficeIMO.OfficeLength.Pixels(160))).AddText("Hello", font, OfficeLength.Pixels(24), OfficeLength.Pixels(30), OfficeLength.Pixels(70));
        return doc;
    }
}
