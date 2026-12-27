using OfficeIMO.OpenDocument;
using OfficeIMO.OpenDocument.Odg.Pdf;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class DrawPdfStandardFontClippingTests {
    public static IEnumerable<object[]> StandardFontFaces() {
        foreach (string family in new[] { "Helvetica", "Times New Roman", "Courier" })
            foreach (bool bold in new[] { false, true })
                foreach (bool italic in new[] { false, true })
                    yield return new object[] { family, bold, italic };
    }

    [Theory]
    [MemberData(nameof(StandardFontFaces))]
    public void CondensedCaptionsUsePaintedGlyphsForEveryBuiltInFace(string family, bool bold, bool italic) {
        // Absolute line spacing can be smaller than the ink, which a line caption then really loses.
        Verify(CreateCaption("INVISIBLE_MARKER", family, bold, italic, 12), clipped: false, "INVISIBLE_MARKER");
        Verify(CreateCaption("INVISIBLE_MARKER", family, bold, italic, 4), clipped: true, "INVISIBLE_MARKER");
    }

    [Fact]
    public void InkFittingBelowOneEmDoesNotAcquireAnUnpaintedFontEnvelope() {
        // Adobe Helvetica metrics put caps and underscore within 11.58pt here.
        // Reader-substituted outlines can differ; this checks declared AFM bounds.
        // A full-font box or a seeded 12pt logical box wrongly rejects this frame.
        Verify(Create("AB_CD", 11.7, "Helvetica"), clipped: false, "AB_CD");
    }

    [Theory]
    [InlineData(0, true)]
    [InlineData(2, false)]
    public void AccentOverhangIsRejectedUntilParagraphMarginMovesItInside(double margin, bool clipped) {
        var source = Create("\u00C1", 20, "Helvetica");
        source.Pages[0].Shapes[0].Paragraphs[0].SpacingBefore = OfficeLength.Points(margin);
        Verify(source, clipped, "\u00C1");
    }

    private static OdgDocument Create(string text, double height, string family, bool bold = false, bool italic = false) {
        var source = OdgDocument.Create();
        var shape = source.AddPage().Shapes.AddTextBox(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(30),
            OfficeLength.Points(180), OfficeLength.Points(height)), text);
        var paragraph = shape.Paragraphs[0];
        paragraph.FontFamily = family; paragraph.Bold = bold; paragraph.Italic = italic;
        paragraph.FontSize = OfficeLength.Points(12); paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(4));
        shape.TextVerticalAlignment = OdfTextAreaVerticalAlignment.Top; shape.WrapText = false;
        shape.TextPadding = new OfficeInsets(OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(0), OfficeLength.Points(0));
        return source;
    }

    private static OdgDocument CreateCaption(string text, string family, bool bold, bool italic, double spacing) {
        var source = OdgDocument.Create();
        var paragraph = source.AddPage().Shapes.AddLine(OfficeLength.Points(20), OfficeLength.Points(60), OfficeLength.Points(200), OfficeLength.Points(60)).AddParagraph(text);
        paragraph.FontFamily = family; paragraph.Bold = bold; paragraph.Italic = italic;
        paragraph.FontSize = OfficeLength.Points(12); paragraph.LineSpacing = OfficeLineSpacing.Exact(OfficeLength.Points(spacing));
        return source;
    }

    private static void Verify(OdgDocument source, bool clipped, string text) {
        string[] before = XmlState(source);
        var result = source.ConvertToPdfWithEvidence(null, default);
        var report = Assert.IsType<OdfConversionReport>(Assert.Single(result.SourceConversionReports));
        Assert.Equal(clipped, report.Mappings.Any(m => m.Feature.EndsWith(":text-clipped", StringComparison.Ordinal)
            && m.Status == OdfConversionMappingStatus.Unsupported));
        var strict = new OdgPdfExportOptions { LossPolicy = OfficeLossPolicy.Fail };
        if (clipped) Assert.Throws<OdfConversionLossException>(() => source.ToPdf(strict).ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        else Assert.Contains(text, PdfDocument.Load(new System.IO.MemoryStream(source.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }))).ExtractText());
        Assert.Equal(before, XmlState(source));
    }

    private static string[] XmlState(OdgDocument source) => new[] {
        source.GetXml("content.xml").ToString(), source.GetXml("styles.xml").ToString()
    };
}
