using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Hidden table rows.
public sealed partial class WordPdfWordLayoutTests {
    // Word leaves a hidden row out only when nothing in it is visible.
    [Theory]
    [InlineData(true, true, false, false)]
    [InlineData(true, false, false, true)]
    [InlineData(false, true, true, true)]
    [InlineData(true, true, true, true)]
    public void SaveAsPdf_HiddenRowWithNothingVisibleIsLeftOut(bool hidden, bool hiddenMark, bool visibleText, bool shown) {
        string mark = hiddenMark ? "<w:rPr><w:vanish/></w:rPr>" : string.Empty;
        string row = "<w:tr><w:trPr><w:trHeight w:val=\"600\"/>" + (hidden ? "<w:hidden/>" : null) + "</w:trPr><w:tc><w:tcPr><w:tcW w:w=\"4000\" w:type=\"dxa\"/></w:tcPr>" +
            $"<w:p><w:pPr>{mark}</w:pPr>" + (visibleText ? "<w:r><w:t>ROW</w:t></w:r>" : null) + "</w:p></w:tc></w:tr>";
        string first = Row(Cell(200D, Paragraph("FIRST", 240))), third = Row(Cell(200D, Paragraph("THIRD", 240)));
        using PdfPigDocument with = Render(Table(200D, first + row + third) + Paragraph("END", 240));
        using PdfPigDocument without = Render(Table(200D, first + third) + Paragraph("END", 240));
        double added = Baseline(without, "THIRD") - Baseline(with, "THIRD");
        if (shown) Assert.InRange(added, 29D, 32D);
        else Assert.Equal(0D, added, 0.01D);
        Assert.Equal(added, Baseline(without, "END") - Baseline(with, "END"), 0.01D);
    }

    private const string HiddenMark = "<w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr>";
    private const string HiddenStyles = "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"HiddenText\"><w:name w:val=\"HiddenText\"/><w:rPr><w:vanish/></w:rPr></w:style>" +
        "<w:style w:type=\"paragraph\" w:customStyle=\"1\" w:styleId=\"HiddenLine\"><w:name w:val=\"HiddenLine\"/><w:rPr><w:vanish/></w:rPr></w:style>";

    private static string HiddenRow(params string[] cells) =>
        "<w:tr><w:trPr><w:trHeight w:val=\"600\"/><w:hidden/></w:trPr>" + string.Concat(cells) + "</w:tr>";

    // Text and paragraph marks hidden by a style count as hidden, and an equation counts as text.
    [Theory]
    [InlineData("<w:p>" + HiddenMark + "<w:r><w:rPr><w:vanish/></w:rPr><w:t>ROW</w:t></w:r></w:p>", false)]
    [InlineData("<w:p>" + HiddenMark + "<w:r><w:rPr><w:rStyle w:val=\"HiddenText\"/></w:rPr><w:t>ROW</w:t></w:r></w:p>", false)]
    [InlineData("<w:p><w:pPr><w:pStyle w:val=\"HiddenLine\"/></w:pPr><w:r><w:t>ROW</w:t></w:r></w:p>", false)]
    [InlineData("<w:p><w:pPr><w:pStyle w:val=\"HiddenLine\"/></w:pPr></w:p>", false)]
    [InlineData("<w:p><w:pPr><w:pStyle w:val=\"HiddenLine\"/></w:pPr><w:r><w:rPr><w:vanish w:val=\"0\"/></w:rPr><w:t>ROW</w:t></w:r></w:p>", true)]
    [InlineData("<w:p>" + HiddenMark + "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath></w:p>", true)]
    [InlineData("<w:p>" + HiddenMark + "<m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><w:rPr><w:vanish/></w:rPr><m:t>x</m:t></m:r></m:oMath></w:p>", false)]
    [InlineData("<w:p><w:pPr><w:pStyle w:val=\"HiddenLine\"/></w:pPr><m:oMath xmlns:m=\"http://schemas.openxmlformats.org/officeDocument/2006/math\"><m:r><m:t>x</m:t></m:r></m:oMath></w:p>", false)]
    public void SaveAsPdf_HiddenRowFollowsTheStylesOfItsText(string paragraph, bool shown) {
        string first = Row(Cell(200D, Paragraph("FIRST", 240))), third = Row(Cell(200D, Paragraph("THIRD", 240)));
        using PdfPigDocument with = Render(Table(200D, first + HiddenRow(Cell(200D, paragraph)) + third) + Paragraph("END", 240), styles: HiddenStyles);
        using PdfPigDocument without = Render(Table(200D, first + third) + Paragraph("END", 240));
        double added = Baseline(without, "THIRD") - Baseline(with, "THIRD");
        if (shown) Assert.InRange(added, 29D, 32D);
        else Assert.Equal(0D, added, 0.01D);
    }

    // A hidden first or last row leaves the others in place, with their own heights.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SaveAsPdf_HiddenRowAtTheEdgeLeavesTheOtherRowsTheirHeight(bool first) {
        string hidden = HiddenRow(Cell(200D, "<w:p>" + HiddenMark + "</w:p>"));
        string rows = Row(Cell(200D, Paragraph("FIRST", 240)), 50D) + Row(Cell(200D, Paragraph("SECOND", 240)), 20D);
        using PdfPigDocument with = Render(Paragraph("TOP", 240) + Table(200D, first ? hidden + rows : rows + hidden) + Paragraph("END", 240));
        using PdfPigDocument without = Render(Paragraph("TOP", 240) + Table(200D, rows) + Paragraph("END", 240));
        foreach (string text in new[] { "FIRST", "SECOND", "END" }) Assert.Equal(Baseline(without, text), Baseline(with, text), 0.01D);
    }

    // A hidden row that may split over two pages does not let the rows that stay do so.
    [Fact]
    public void SaveAsPdf_HiddenRowDoesNotLetTheOtherRowsSplit() {
        string lines = string.Concat(Enumerable.Range(0, 40).Select(line => Paragraph("LINE" + line, 240)));
        string tall = Row(Cell(200D, lines)).Replace("<w:tr>", "<w:tr><w:trPr><w:cantSplit/></w:trPr>");
        string filler = string.Concat(Enumerable.Range(0, 30).Select(_ => Paragraph("FILL", 240)));
        using PdfPigDocument pdf = Render(filler + Table(200D, HiddenRow(Cell(200D, "<w:p>" + HiddenMark + "</w:p>")) + tall));
        Assert.DoesNotContain(pdf.GetPage(1).GetWords(), word => word.Text.StartsWith("LINE", StringComparison.Ordinal));
    }

    // A nested table that disappears does not widen the cell it was in.
    [Fact]
    public void SaveAsPdf_HiddenNestedTableDoesNotWidenItsCell() {
        string hidden = Table(400D, HiddenRow(Cell(400D, "<w:p>" + HiddenMark + "</w:p>")));
        using PdfPigDocument with = Render(Outer(hidden));
        using PdfPigDocument without = Render(Outer(string.Empty));
        Assert.Equal(Left(without), Left(with), 0.01D);

        static string Outer(string nested) => Table(200D, Row(Cell(100D, nested + Paragraph("FIRST", 240)) + Cell(100D, Paragraph("NEXT", 240))))
            .Replace("<w:tblW w:w=\"4000\" w:type=\"dxa\"/>", "<w:tblW w:w=\"0\" w:type=\"auto\"/>");
        static double Left(PdfPigDocument pdf) => Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "NEXT").BoundingBox.Left;
    }

    // A table with nothing but hidden rows disappears.
    [Fact]
    public void SaveAsPdf_TableOfHiddenRowsDisappears() {
        string hidden = HiddenRow(Cell(200D, "<w:p>" + HiddenMark + "</w:p>"));
        using PdfPigDocument with = Render(Paragraph("TOP", 240) + Table(200D, hidden + hidden) + Paragraph("END", 240));
        using PdfPigDocument without = Render(Paragraph("TOP", 240) + Paragraph("END", 240));
        Assert.Equal(Baseline(without, "END"), Baseline(with, "END"), 0.01D);
    }

    // A hidden row inside a vertical merge is kept, because the merge counts the rows of the source.
    [Fact]
    public void SaveAsPdf_HiddenRowInsideAVerticalMergeIsKept() {
        string hiddenCell = "<w:p>" + HiddenMark + "</w:p>";
        string Merge(string content, bool restart) => Cell(100D, content, restart ? "<w:vMerge w:val=\"restart\"/>" : "<w:vMerge/>");
        string first = Row(Merge(Paragraph("MERGED", 240), restart: true) + Cell(100D, Paragraph("FIRST", 240)));
        string last = Row(Merge(Paragraph(null, 240), restart: false) + Cell(100D, Paragraph("LAST", 240)));
        using PdfPigDocument pdf = Render(Table(200D, first + HiddenRow(Merge(hiddenCell, restart: false), Cell(100D, hiddenCell)) + last) + Paragraph("END", 240));
        foreach (string text in new[] { "MERGED", "FIRST", "LAST", "END" }) Assert.True(Baseline(pdf, text) > 0D);
    }

    // Word counts hidden rows when it gives the others their first-row and band formats. The row is kept when the table
    // shows such a format, so that the formats of the other rows do not move.
    [Theory]
    [InlineData("firstRow", "w:firstRow=\"1\" w:noHBand=\"1\"", true)]
    [InlineData("firstRow", "w:firstRow=\"0\" w:noHBand=\"1\"", false)]
    [InlineData("lastRow", "w:lastRow=\"1\" w:noHBand=\"1\"", true)]
    [InlineData("band1Horz", "w:firstRow=\"0\" w:noHBand=\"0\"", true)]
    [InlineData("band1Horz", "w:firstRow=\"0\" w:noHBand=\"1\"", false)]
    [InlineData("firstCol", "w:firstColumn=\"1\" w:noHBand=\"0\"", false)]
    public void SaveAsPdf_HiddenRowIsKeptWhenTheStyleFormatsRowsByPosition(string format, string look, bool kept) {
        string style = "<w:style w:type=\"table\" w:customStyle=\"1\" w:styleId=\"Positions\"><w:name w:val=\"Positions\"/>" +
            $"<w:tblStylePr w:type=\"{format}\"><w:tcPr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/></w:tcPr></w:tblStylePr></w:style>";
        string first = Row(Cell(200D, Paragraph("FIRST", 240))), last = Row(Cell(200D, Paragraph("LAST", 240)));
        string Styled(string rows) => Table(200D, rows).Replace("<w:tblPr>", "<w:tblPr><w:tblStyle w:val=\"Positions\"/>")
            .Replace("<w:tblLayout w:type=\"fixed\"/>", $"<w:tblLayout w:type=\"fixed\"/><w:tblLook {look}/>");
        using PdfPigDocument with = Render(Styled(first + HiddenRow(Cell(200D, "<w:p>" + HiddenMark + "</w:p>")) + last) + Paragraph("END", 240), styles: style);
        using PdfPigDocument without = Render(Styled(first + last) + Paragraph("END", 240), styles: style);
        double added = Baseline(without, "LAST") - Baseline(with, "LAST");
        if (kept) Assert.InRange(added, 29D, 32D);
        else Assert.Equal(0D, added, 0.01D);
    }

    // The rows of a table inside a cell follow the same rule.
    [Fact]
    public void SaveAsPdf_HiddenRowOfANestedTableTakesNoRoom() {
        string rows = Row(Cell(150D, Paragraph("INNER", 240))), hidden = HiddenRow(Cell(150D, "<w:p>" + HiddenMark + "</w:p>"));
        string Outer(string inner) => Table(200D, Row(Cell(200D, Table(150D, inner) + Paragraph(null, 240)))) + Paragraph("END", 240);
        using PdfPigDocument with = Render(Outer(rows + hidden));
        using PdfPigDocument without = Render(Outer(rows));
        foreach (string text in new[] { "INNER", "END" }) Assert.Equal(Baseline(without, text), Baseline(with, text), 0.01D);
    }

    // The rows of a header follow the same rule, so the body starts where the visible header ends.
    [Fact]
    public void SaveAsPdf_HiddenRowInTheHeaderTakesNoRoom() {
        string rows = string.Concat(Enumerable.Range(0, 3).Select(row => Row(Cell(200D, Paragraph("HEAD" + row, 240)))));
        string hidden = HiddenRow(Cell(200D, "<w:p>" + HiddenMark + "</w:p>"));
        using PdfPigDocument with = Render(Paragraph("BODY", 240), Table(200D, rows + hidden + hidden) + Paragraph("LAST", 240));
        using PdfPigDocument without = Render(Paragraph("BODY", 240), Table(200D, rows) + Paragraph("LAST", 240));
        Assert.Equal(Baseline(without, "BODY"), Baseline(with, "BODY"), 0.01D);
    }
}
