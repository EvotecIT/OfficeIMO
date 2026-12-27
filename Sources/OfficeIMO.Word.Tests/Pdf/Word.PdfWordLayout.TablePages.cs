using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Tables that meet the end of a page. The text area runs from 36 to 805.9 points below the page's top.
public sealed partial class WordPdfWordLayoutTests {
    private const string PageAnchored = "<w:tblpPr w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"{0}\"/>";

    private static string Lines(string name, int count) => string.Concat(Enumerable.Range(1, count).Select(line => Exact(name + line, 20D)));

    private static int PageOf(PdfPigDocument pdf, string text) =>
        Assert.Single(pdf.GetPages(), page => page.GetWords().Any(word => word.Text == text)).Number;

    // A row set taller than the text area starts a page of its own and ends with the text area.
    [Theory]
    [InlineData(760D, 0)]
    [InlineData(780D, 40)]
    [InlineData(900D, 0)]
    [InlineData(900D, 120)]
    public void SaveAsPdf_RowSetTallerThanTheTextAreaFillsOnePage(double height, int spacing) {
        string table = Table(300D, Row(Cell(300D, Exact("CELL", 20D)), height),
            "<w:tblBorders><w:top w:val=\"single\" w:sz=\"8\"/><w:bottom w:val=\"single\" w:sz=\"8\"/></w:tblBorders>")
            .Replace("<w:tblBorders>", spacing > 0 ? $"<w:tblCellSpacing w:w=\"{spacing}\" w:type=\"dxa\"/><w:tblBorders>" : "<w:tblBorders>");
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + table + Exact("END", 20D));
        Assert.Equal((1, 2, 3), (PageOf(pdf, "TOP"), PageOf(pdf, "CELL"), PageOf(pdf, "END")));
        Assert.InRange(Below(pdf.GetPage(2), "CELL"), 36D, 75D);
    }

    // One line taller than the page cannot be divided: it starts the next page and runs past its end.
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void SaveAsPdf_CellLineTallerThanThePageRunsPastItsEnd(bool floating) {
        string table = Table(300D, Row(Cell(300D, Exact("TALL", 900D))),
            floating ? "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"/>" : null);
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + table + Exact("END", 20D));
        // Text has room beside the floating table.
        Assert.Equal((1, 2, floating ? 2 : 3), (PageOf(pdf, "TOP"), PageOf(pdf, "TALL"), PageOf(pdf, "END")));
    }

    // A page-anchored table that the rest of its page cannot hold goes to the next page in one piece.
    [Fact]
    public void SaveAsPdf_PageAnchoredTableWithoutRoomMovesWhole() {
        string rows = string.Concat(Enumerable.Range(1, 3).Select(row => Row(Cell(300D, Exact("R" + row, 20D)), 100D)));
        using PdfPigDocument pdf = Render(Exact("TOP", 600D) + Table(300D, rows, string.Format(PageAnchored, "8000")) + Exact("ANCHOR", 20D));
        Assert.Equal((2, 2, 2), (PageOf(pdf, "R1"), PageOf(pdf, "R2"), PageOf(pdf, "R3")));
        Assert.InRange(Below(pdf.GetPage(2), "R1"), 405D, 425D);
    }

    // Rows of a floating table divide between pages even when the row asks to stay whole.
    [Fact]
    public void SaveAsPdf_FloatingTableDividesARowThatMayNotSplit() {
        string row = Row(Cell(300D, Lines("L", 12)), 1D).Replace("<w:trPr>", "<w:trPr><w:cantSplit/>");
        using PdfPigDocument pdf = Render(Exact("TOP", 650D) +
            Table(300D, row, "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"/>") + Exact("ANCHOR", 20D));
        Assert.Equal((1, 2), (PageOf(pdf, "L1"), PageOf(pdf, "L12")));
    }

    // Lines before the anchor stand above and below a table placed over them on the page.
    [Fact]
    public void SaveAsPdf_EarlierLinesKeepClearOfAPageAnchoredTable() {
        using PdfPigDocument pdf = Render(Lines("T", 12) + Table(523D, Row(Cell(523D, Exact("CELL", 20D)), 60D), string.Format(PageAnchored, "2800")) + Exact("ANCHOR", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.True(Below(page, "T5") < 140D);
        Assert.InRange(Below(page, "CELL"), 140D, 160D);
        Assert.InRange(Below(page, "T6"), 200D, 222D);
        Assert.Equal(140D, Below(page, "ANCHOR") - Below(page, "T6"), 0.2D);
    }

    // A merge that ends in a row of exact height is cut there; no row grows for its text.
    [Fact]
    public void SaveAsPdf_MergeEndingInAnExactRowGrowsNoRow() {
        string Merged(string merge, string content, string side, string rule) =>
            Row(Cell(100D, content, merge) + Cell(200D, Exact(side, 20D)), 20D).Replace("<w:trHeight ", $"<w:trHeight w:hRule=\"{rule}\" ");
        using PdfPigDocument pdf = Render(Table(300D, Merged("<w:vMerge w:val=\"restart\"/>", Lines("M", 8), "FIRST", "atLeast") +
            Merged("<w:vMerge/>", "<w:p/>", "LAST", "exact")) + Exact("END", 20D));
        Assert.Equal(20D, Baseline(pdf, "FIRST") - Baseline(pdf, "LAST"), 0.6D);
        Assert.Equal(20D, Baseline(pdf, "LAST") - Baseline(pdf, "END"), 0.6D);
    }

    // The two lines of a double border stand around the column edge at the sides of the table as they do between columns,
    // and thin ones keep a gap as wide as one of them.
    [Theory]
    [InlineData(2)]
    [InlineData(12)]
    public void SaveAsPdf_DoubleBordersKeepTheColumnsOfTheTable(int size) {
        string sides = string.Concat(new[] { "top", "left", "bottom", "right", "insideH", "insideV" }.Select(side => $"<w:{side} w:val=\"double\" w:sz=\"{size}\" w:color=\"auto\"/>"));
        using PdfPigDocument pdf = Render(Table(300D, Row(Cell(150D, Exact("A", 20D)) + Cell(150D, Exact("B", 20D))), $"<w:tblBorders>{sides}</w:tblBorders>") + Exact("END", 20D));
        double[] lines = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()).Where(box => box is { Height: > 10D, Width: < 5D })
            .Select(box => box!.Value.Left).Distinct().OrderBy(left => left).ToArray();
        Assert.Equal(6, lines.Length);
        Assert.Equal(new[] { 150D, 150D, 150D, 150D }, lines.Skip(2).Zip(lines, (right, left) => Math.Round(right - left)));
        Assert.Equal(size / 4D, lines[1] - lines[0], 0.15D);
    }

    // Bold given by two kinds of style cancels out; bold set on the run itself always counts.
    [Theory]
    [InlineData("", "", false)]
    [InlineData("Strongly", "", true)]
    [InlineData("Strongly", "Heavy", false)]
    [InlineData("", "Heavy", true)]
    public void SaveAsPdf_BoldOfParagraphAndCharacterStylesCancelsOut(string paragraph, string run, bool bold) {
        const string styles = "<w:style w:type=\"paragraph\" w:styleId=\"Strongly\"><w:name w:val=\"Strongly\"/><w:rPr><w:b/></w:rPr></w:style>" +
            "<w:style w:type=\"character\" w:styleId=\"Heavy\"><w:name w:val=\"Heavy\"/><w:rPr><w:b/></w:rPr></w:style>";
        string Text(string text, string direct) => $"<w:p><w:pPr>{(paragraph.Length > 0 ? $"<w:pStyle w:val=\"{paragraph}\"/>" : null)}</w:pPr>" +
            $"<w:r><w:rPr>{(run.Length > 0 ? $"<w:rStyle w:val=\"{run}\"/>" : null)}{direct}</w:rPr><w:t>{text}</w:t></w:r></w:p>";
        using PdfPigDocument pdf = Render(Text("STYLED", string.Empty) + Text("DIRECT", "<w:b/>"), styles: styles);
        bool Bold(string text) => Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].FontName!.Contains("Bold", StringComparison.OrdinalIgnoreCase);
        Assert.Equal((bold, true), (Bold("STYLED"), Bold("DIRECT")));
    }
}
