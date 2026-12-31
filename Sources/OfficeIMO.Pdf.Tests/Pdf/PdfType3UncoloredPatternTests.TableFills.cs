using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public partial class PdfType3UncoloredPatternTests {
    [Fact]
    public void TableRulingPassKeepsOnlyCellFillsAFreshReadAgreesWith() {
        // A ruled grid around an uncolored triangular glyph painted with the page's tiling pattern.
        byte[] pdf = BuildUncoloredType3PatternPdf(
            pageContent: "0 0 0 RG 1 w 10 10 m 230 10 l S 10 60 m 230 60 l S 10 150 m 230 150 l S " +
                "10 10 m 10 150 l S 120 10 m 120 150 l S 230 10 m 230 150 l S " +
                "/Pattern cs /P1 scn BT /FType3 18 Tf 20 100 Td (A) Tj ET",
            pageColorSpaceResources: string.Empty,
            patternDictionary: "<< /Type /Pattern /PatternType 1 /PaintType 1 /TilingType 1 /BBox [0 0 5 5] /XStep 10 /YStep 10 /Resources << >>",
            patternContent: "1 0 0 rg 0 0 5 5 re f",
            glyphContent: "500 0 0 0 500 700 d1 0 0 m 500 0 l 250 700 l h f");
        PdfReadPage page = PdfReadDocument.Open(pdf).Pages[0];
        var context = new PdfUnderstandingPageContext(page, 1, new PdfTextLayoutOptions(), 10_000, 1_000);
        page.GetTableRulings(context, out _, out _);

        (double width, double height) = page.GetVisualPageSize();
        var fresh = new List<PdfLogicalTableCellStyleAnalysis.FillRectangle>();
        page.VisitIdentityVisualPrimitives(primitive => {
            if (PdfLogicalTableCellStyleAnalysis.TryCreateFill(primitive, Math.Max(1D, width * height), out var fill)) fresh.Add(fill);
        }, CancellationToken.None);
        List<PdfLogicalTableCellStyleAnalysis.FillRectangle>? kept = page.GetCollectedTablePaint()?.Fills;
        if (kept != null) Assert.Equal(Describe(fresh), Describe(kept));

        static IEnumerable<string> Describe(IEnumerable<PdfLogicalTableCellStyleAnalysis.FillRectangle> fills) =>
            fills.Select(fill => FormattableString.Invariant($"{fill.Left:F2} {fill.Top:F2} {fill.Right:F2} {fill.Bottom:F2} {fill.Color} {fill.PaintOrder}"));
    }
}
