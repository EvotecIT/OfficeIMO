using OfficeIMO.Word;
using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Frames and the rows they take out of a table, and what tables keep over a page end. The text area is 523.3 points wide
// and runs from 36 to 805.9 points below the page's top.
public sealed partial class WordPdfWordLayoutTests {
    private static string PageFrame(double top, double width = 0D, string wrap = "around") =>
        $"<w:framePr {(width > 0D ? $"w:w=\"{Twips(width)}\" " : null)}w:hSpace=\"180\" w:wrap=\"{wrap}\" w:vAnchor=\"page\" w:hAnchor=\"margin\" w:y=\"{Twips(top)}\"/>";

    private static string Framed(string name, int count, string frame) =>
        string.Concat(Enumerable.Range(1, count).Select(line => FramedParagraph(name + line, frame)));

    private static string FramedRows(string name, int count, double width, string frame) =>
        string.Concat(Enumerable.Range(1, count).Select(row => Row(Cell(width, FramedParagraph(name + row, frame)))));

    private static double Left(Page page, string text) =>
        Assert.Single(page.GetWords(), word => word.Text == text).Letters[0].StartBaseLine.X;

    // Word keeps a frame on one page, from its top when it is taller. What does not fit there is not continued on the next one.
    [Fact]
    public void SaveAsPdf_FrameTallerThanThePageDoesNotContinueOnTheNextOne() {
        using PdfPigDocument pdf = Render(Framed("F", 200, PageFrame(36D, 200D)) + Exact("END", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.InRange(Below(page, "F1"), 0D, 15D);
        Assert.Contains(page.GetWords(), word => word.Text == "END");
    }

    // The lines before a frame stand above and below it.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010)]
    [InlineData(WordCompatibilityMode.Word2013)]
    public void SaveAsPdf_EarlierLinesKeepClearOfAFrame(WordCompatibilityMode mode) {
        string framed = Framed("F", 5, PageFrame(140D, 523D));
        using PdfPigDocument pdf = RenderIn(mode, Lines("T", 12) + framed + Exact("END", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.True(Below(page, "T5") < 140D);
        Assert.InRange(Below(page, "F1"), 140D, 160D);
        Assert.InRange(Below(page, "T6"), 200D, 222D);
        Assert.Equal(140D, Below(page, "END") - Below(page, "T6"), 0.2D);
    }

    // Without a width of its own, a frame around one paragraph is as wide as its text and one around more as the text area.
    [Theory]
    [InlineData(1, true)]
    [InlineData(2, false)]
    public void SaveAsPdf_FrameAroundSeveralParagraphsTakesTheWholeWidth(int count, bool beside) {
        using PdfPigDocument pdf = Render(Framed("F", count, PageFrame(36D)) + Exact("END", 12D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.Equal(beside, Left(page, "END") > Left(page, "F1") + 10D);
        Assert.Equal(!beside, Below(page, "END") > Below(page, "F" + count) + 5D);
    }

    // A heading keeps its frame, so the text runs beside it and the heading stands at the frame's place.
    [Fact]
    public void SaveAsPdf_FramedHeadingStandsAtItsPlaceOnThePage() {
        string heading = FramedParagraph("HEADING", "<w:keepNext/><w:keepLines/>" + PageFrame(300D, 200D)).Replace("</w:pPr>", "<w:outlineLvl w:val=\"0\"/></w:pPr>");
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + heading + Exact("END", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.InRange(Below(page, "HEADING"), 300D, 315D);
        Assert.Equal(20D, Below(page, "END") - Below(page, "TOP"), 0.2D);
    }

    // Before Word 2013 layout, text goes beside a frame only where an inch is free. A floating table has no such limit.
    [Theory]
    [InlineData(60D, true, WordCompatibilityMode.Word2010, true)]
    [InlineData(75D, true, WordCompatibilityMode.Word2010, false)]
    [InlineData(60D, true, WordCompatibilityMode.Word2013, false)]
    [InlineData(60D, false, WordCompatibilityMode.Word2010, false)]
    public void SaveAsPdf_OlderLayoutLeavesTheNarrowRoomBesideAFrameEmpty(double free, bool frame, WordCompatibilityMode mode, bool below) {
        double width = 523.3D - 9D - free;
        string floating = frame ? FramedParagraph("FLOAT", PageFrame(36D, width))
            : Table(width, Row(Cell(width, Exact("FLOAT", 12D))), "<w:tblpPr w:leftFromText=\"180\" w:rightFromText=\"180\" w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"720\"/>");
        using PdfPigDocument pdf = RenderIn(mode, floating + Exact("END", 12D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.Equal(below, Below(page, "END") > Below(page, "FLOAT") + 5D);
        Assert.Equal(!below, Left(page, "END") > 300D);
    }

    // The rows that a frame takes out of a table stay together at their place on the page. They have less room below their
    // place in the text than they need, but the text moves below them.
    [Fact]
    public void SaveAsPdf_OlderLayoutKeepsFramedRowsTogetherOnTheirPage() {
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2010, Lines("T", 20) +
            Table(523D, FramedRows("F", 30, 523D, PageFrame(36D, 523D))) + Exact("END", 12D));
        Assert.Equal((1, 1, 1), (PageOf(pdf, "F1"), PageOf(pdf, "F30"), PageOf(pdf, "T1")));
        Assert.True(Below(pdf.GetPage(1), "T1") > Below(pdf.GetPage(1), "F30"));
    }

    // An indent wider than the cell leaves each letter a line of its own beyond the cell's edge, where it is not visible.
    [Theory]
    [InlineData(50D)]
    [InlineData(150D)]
    public void SaveAsPdf_IndentWiderThanTheCellKeepsItsWidth(double indent) {
        string cell = Exact("ABC", 20D).Replace("</w:pPr>", $"<w:ind w:left=\"{Twips(indent)}\"/></w:pPr>");
        using PdfPigDocument pdf = Render(Table(300D, Row(Cell(100D, cell) + Cell(200D, Exact("SIDE", 20D)))) + Exact("END", 20D));
        Letter first = pdf.GetPage(1).Letters.First(letter => letter.Value == "A");
        double start = pdf.GetPage(1).Letters.First(letter => letter.Value == "S").StartBaseLine.X - 100D;
        Assert.Equal(indent, first.StartBaseLine.X - start, 0.6D);
        Assert.Equal(indent > 95D ? 60D : 20D, Below(pdf.GetPage(1), "END") - Below(pdf.GetPage(1), "SIDE"), 0.6D);
    }

    // Below repeated header rows, Word 2013 layout starts the rest of a split row without room for the header's bottom line,
    // unless the row has a top line itself. Earlier layouts always leave that room.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, false, 0D)]
    [InlineData(WordCompatibilityMode.Word2013, true, 3D)]
    [InlineData(WordCompatibilityMode.Word2010, false, 3D)]
    public void SaveAsPdf_RestOfASplitRowStartsRightBelowTheRepeatedHeader(WordCompatibilityMode mode, bool top, double room) {
        string Lined(bool above) => $"<w:tcBorders>{(above ? "<w:top w:val=\"single\" w:sz=\"24\"/>" : null)}<w:bottom w:val=\"single\" w:sz=\"24\"/></w:tcBorders>";
        string header = Row(Cell(300D, Exact("HEAD", 20D), Lined(true))).Replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>");
        using PdfPigDocument pdf = RenderIn(mode, Table(300D, header + Row(Cell(300D, Lines("L", 50), Lined(top)))) + Exact("END", 20D));
        Page page = pdf.GetPage(2);
        string first = page.GetWords().Where(word => word.Text.StartsWith("L", StringComparison.Ordinal)).OrderByDescending(word => word.BoundingBox.Bottom).First().Text;
        // The grid of the table runs through the middle of the line, so half of it stays with the header.
        Assert.InRange(Below(page, first) - Below(page, "HEAD") - 20D, room - 0.1D, room + 1.6D);
    }

    // A paragraph of a merged cell ends on a page only where the space after it also fits there. Two rows of the merged cell,
    // 40 points, stand on the first page; Word 2013 layout then moves the lines that widow control keeps together.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 3D, 1, 1)]
    [InlineData(WordCompatibilityMode.Word2013, 8D, 2, 2)]
    [InlineData(WordCompatibilityMode.Word2010, 3D, 1, 1)]
    [InlineData(WordCompatibilityMode.Word2010, 8D, 1, 2)]
    public void SaveAsPdf_MergedCellParagraphNeedsRoomForTheSpaceAfterIt(WordCompatibilityMode mode, double after, int firstPage, int lastPage) {
        string text = "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"" + Twips(after) + "\" w:line=\"240\" w:lineRule=\"exact\"/></w:pPr>" +
            "<w:r><w:t>M1</w:t><w:br/><w:t>M2</w:t><w:br/><w:t>M3</w:t></w:r></w:p>";
        string rows = string.Concat(Enumerable.Range(1, 4).Select(row => Row(Cell(100D, row == 1 ? text : "<w:p/>",
            row == 1 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>") + Cell(200D, Exact("S" + row, 20D)))));
        using PdfPigDocument pdf = RenderIn(mode, Exact("TOP", 720D) + Table(300D, rows) + Exact("END", 20D));
        Assert.Equal((1, 2), (PageOf(pdf, "S2"), PageOf(pdf, "S3")));
        Assert.Equal((firstPage, lastPage), (PageOf(pdf, "M1"), PageOf(pdf, "M3")));
    }

    // The paragraph moves on also when a tall one stands before it in the cell; together they are higher than a page.
    [Theory]
    [InlineData(3D, 1)]
    [InlineData(30D, 2)]
    public void SaveAsPdf_SecondParagraphOfAMergedCellNeedsRoomForTheSpaceAfterIt(double after, int page) {
        string text = Exact("TALL", 730D) + Exact("M1", 20D).Replace("w:after=\"0\"", $"w:after=\"{Twips(after)}\"");
        string rows = string.Concat(Enumerable.Range(1, 3).Select(row => Row(Cell(100D, row == 1 ? text : "<w:p/>",
            row == 1 ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>") + Cell(200D, Exact("S" + row, row == 1 ? 755D : 40D)))));
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Table(300D, rows) + Exact("END", 20D));
        Assert.Equal((1, page), (PageOf(pdf, "TALL"), PageOf(pdf, "M1")));
    }

    // A row can replace the cell margins of its table at all sides; the margins of a single cell still win.
    [Fact]
    public void SaveAsPdf_RowReplacesTheSideMarginsOfItsTable() {
        const string margins = "<w:tblCellMar><w:left w:w=\"{0}\" w:type=\"dxa\"/><w:right w:w=\"{0}\" w:type=\"dxa\"/></w:tblCellMar>";
        string plain = Row(Cell(200D, Exact("PLAIN", 20D)) + Cell(100D, Exact("P2", 20D)));
        string replaced = Row(Cell(200D, Exact("MOVED", 20D)) + Cell(100D, Exact("OWN", 20D), "<w:tcMar><w:left w:w=\"40\" w:type=\"dxa\"/></w:tcMar>"))
            .Replace("<w:tr>", "<w:tr><w:tblPrEx>" + string.Format(margins, 400) + "</w:tblPrEx>");
        string table = Table(300D, plain + replaced).Replace("<w:tblLayout w:type=\"fixed\"/>", "<w:tblLayout w:type=\"fixed\"/>" + string.Format(margins, 100));
        using PdfPigDocument pdf = Render(table + Exact("END", 20D));
        Page page = pdf.GetPage(1);
        Assert.Equal(15D, Left(page, "MOVED") - Left(page, "PLAIN"), 0.3D);
        Assert.Equal(-3D, Left(page, "OWN") - Left(page, "P2"), 0.3D);
    }

    // Columns that the grid declares and no row reaches take no part in the table.
    [Fact]
    public void SaveAsPdf_GridColumnsWithoutCellsAreLeftOut() {
        string table = Table(200D, Row(Cell(100D, Exact("A", 20D)) + Cell(100D, Exact("B", 20D)))).Replace("</w:tblGrid>", "<w:gridCol w:w=\"2000\"/><w:gridCol w:w=\"2000\"/></w:tblGrid>");
        using PdfPigDocument pdf = Render(table + Exact("END", 20D));
        Assert.Equal(100D, Left(pdf.GetPage(1), "B") - Left(pdf.GetPage(1), "A"), 0.3D);
    }

    // Word draws a right-to-left table from the right edge of the text: alignment, indent and the left border count from there,
    // while cell margins keep their side of the page.
    [Theory]
    [InlineData("", "", 0D)]
    [InlineData("<w:jc w:val=\"left\"/>", "<w:tblInd w:w=\"400\" w:type=\"dxa\"/>", 20D)]
    [InlineData("<w:jc w:val=\"right\"/>", "", 223.3D)]
    public void SaveAsPdf_RightToLeftTableStartsAtTheRight(string alignment, string indent, double fromRight) {
        const string border = "<w:tcBorders><w:left w:val=\"single\" w:sz=\"24\" w:color=\"FF0000\"/></w:tcBorders><w:tcMar><w:left w:w=\"200\" w:type=\"dxa\"/></w:tcMar>";
        string table = Table(300D, Row(Cell(100D, Exact("A", 20D), border) + Cell(200D, Exact("B", 20D))))
            .Replace("<w:tblPr>", "<w:tblPr><w:bidiVisual/>").Replace("<w:tblLayout", alignment + indent + "<w:tblLayout");
        using PdfPigDocument pdf = Render(table + Exact("END", 20D));
        Page page = pdf.GetPage(1);
        double rightEdge = 36D + 523.3D - fromRight;
        Assert.Equal(rightEdge - 90D, Left(page, "A"), 1.6D);
        Assert.InRange(Left(page, "B"), rightEdge - 300D - 1.6D, rightEdge - 293D);
        var red = RedPath(pdf).GetBoundingRectangle()!.Value;
        Assert.Equal(rightEdge, (red.Left + red.Right) / 2D, 1.6D);
    }
}
