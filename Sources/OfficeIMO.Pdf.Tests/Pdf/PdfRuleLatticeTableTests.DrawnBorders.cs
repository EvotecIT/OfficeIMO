using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.Pdf;
using OfficeIMO.Pdf.Word;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

public sealed partial class PdfRuleLatticeTableTests {
    private static readonly double[] GridX = { 72, 172, 272, 372 };
    private static readonly double[] GridY = { 700, 680, 640, 620 };

    [Theory]
    [InlineData("3 w")]
    [InlineData("1 w 1 J [0 2.5] 0 d")]
    [InlineData("[2 1] 0 d")]
    public void HeavyAndDottedBordersCloseTheirCells(string style) {
        StringBuilder content = Ruled(GridX, GridY).Insert(0, "q " + style + "\n").Append("Q\n");

        AssertDrawnGrid(content);
    }

    [Fact]
    public void DashesWithWideGapsAreNoBorders() {
        StringBuilder content = Ruled(GridX, GridY).Insert(0, "q [6 6] 0 d\n").Append("Q\n");
        WriteCells(content);

        Assert.DoesNotContain(Read(content, "Courier").Tables, IsDrawnGrid);
    }

    [Theory]
    [InlineData(0.5, true)]
    // Corners cut this far show as a shape of its own.
    [InlineData(12, false)]
    public void FrameWithCutCornersClosesTheOuterCells(double cut, bool isGrid) {
        double left = GridX[0], right = GridX[3], top = GridY[0], bottom = GridY[3];
        var content = new StringBuilder("0 g ");
        // The frame is one filled path: its outline and, half a point inside, the outline of the hole.
        foreach (double inset in new[] { 0D, 0.5D }) {
            (double X, double Y)[] corners = {
                (left + inset + cut, bottom + inset), (right - inset - cut, bottom + inset), (right - inset, bottom + inset + cut), (right - inset, top - inset - cut),
                (right - inset - cut, top - inset), (left + inset + cut, top - inset), (left + inset, top - inset - cut), (left + inset, bottom + inset + cut)
            };
            for (int corner = 0; corner < corners.Length; corner++)
                content.Append(Number(corners[corner].X)).Append(' ').Append(Number(corners[corner].Y)).Append(corner == 0 ? " m " : " l ");
            content.Append("h ");
        }
        content.Append("f*\n");
        foreach (double boundary in new[] { GridY[1], GridY[2] }) Line(content, left, boundary, right, boundary);
        foreach (double boundary in new[] { GridX[1], GridX[2] }) Line(content, boundary, top, boundary, bottom);

        if (isGrid) AssertDrawnGrid(content);
        else {
            WriteCells(content);
            Assert.DoesNotContain(Read(content, "Courier").Tables, IsDrawnGrid);
        }
    }

    [Fact]
    public void BordersClippedToMitredStripsCloseTheirCells() {
        // Each cell strokes its own borders, clipped to its half of the line and cut slanting where two borders meet.
        var content = new StringBuilder("0.5 w\n");
        for (int row = 0; row < 3; row++) {
            for (int column = 0; column < 3; column++) {
                double left = GridX[column], right = GridX[column + 1], top = GridY[row], bottom = GridY[row + 1];
                Mitred(left, top, right, top, 0, -0.25);
                Mitred(left, bottom, right, bottom, 0, 0.25);
                Mitred(left, bottom, left, top, 0.25, 0);
                Mitred(right, bottom, right, top, -0.25, 0);
            }
        }

        AssertDrawnGrid(content);

        void Mitred(double x1, double y1, double x2, double y2, double insideX, double insideY) {
            double alongX = insideX == 0 ? 0.25 : 0, alongY = insideY == 0 ? 0.25 : 0;
            content.Append("q ").Append(Number(x1)).Append(' ').Append(Number(y1)).Append(" m ").Append(Number(x2)).Append(' ').Append(Number(y2)).Append(" l ")
                .Append(Number(x2 + insideX - alongX)).Append(' ').Append(Number(y2 + insideY - alongY)).Append(" l ")
                .Append(Number(x1 + insideX + alongX)).Append(' ').Append(Number(y1 + insideY + alongY)).Append(" l h W n ");
            Line(content, x1, y1, x2, y2);
            content.Append("Q\n");
        }
    }

    [Fact]
    public void ArrowHeadOnABorderLeavesItReadable() {
        // The larger shape of the same kind is covered by OpaqueSlantedShapeOverADividerKeepsTheGridFromBeingRead.
        StringBuilder content = Ruled(GridX, GridY).Append("0.2 0.4 0.8 rg 164 645 m 164 653 l 173 649 l h f\n");

        AssertDrawnGrid(content);
    }

    [Fact]
    public void DoubleBordersReadAsOne() {
        var content = new StringBuilder("0.5 w\n");
        foreach (double boundary in GridY) foreach (double side in new[] { 0D, 2D }) Line(content, GridX[0], boundary - side, GridX[3], boundary - side);
        foreach (double boundary in GridX) foreach (double side in new[] { 0D, 2D }) Line(content, boundary + side, GridY[0], boundary + side, GridY[3] - 2);

        AssertDrawnGrid(content);
    }

    [Fact]
    public void DividersOfAHeaderFilledInTheirOwnColourPartItsCells() {
        // The black fill of the header reaches over the lower end of its black dividers.
        StringBuilder content = new StringBuilder("0 g 72 680.5 300 4.5 re f\n");
        foreach (double[] cell in new[] { new[] { 72.5, 99.0 }, new[] { 172.5, 99.0 }, new[] { 272.5, 99.0 } })
            Fill(content, "0 g", cell[0], 685, cell[1], 15);
        Append(content, Ruled(GridX, GridY));
        for (int column = 0; column < 3; column++)
            content.Append("BT /F1 9 Tf 1 g 1 0 0 1 ").Append(Number(GridX[column] + 3)).Append(" 688 Tm (R0C").Append(column).Append(") Tj ET\n");
        WriteCells(content, firstRow: 1);

        Assert.Equal(CellTexts(3), DrawnGrid(content));
    }

    [Fact]
    public void WhiteGapsBetweenPaintedCellsPartThem() {
        var content = new StringBuilder();
        for (int row = 0; row < 3; row++) for (int column = 0; column < 3; column++)
            Fill(content, "0.8 0.9 0.85 rg", GridX[column] + 0.5, GridY[row + 1] + 0.5, GridX[column + 1] - GridX[column] - 1, GridY[row] - GridY[row + 1] - 1);
        Append(content, Ruled(GridX, GridY).Insert(0, "1 G "));

        AssertDrawnGrid(content);
    }

    [Theory]
    [InlineData(4, true)]
    // Two columns of text under a heading line, open at the foot.
    [InlineData(3, false)]
    public void RowCutByThePageBreakBelongsToTheTable(int levels, bool isGrid) {
        double[] y = new[] { 720D, 700, 640, 40 }.Skip(4 - levels).ToArray();
        var content = new StringBuilder();
        for (int row = 0; row + 1 < y.Length; row++) Line(content, 72, y[row], 540, y[row]);
        foreach (double border in new[] { 72D, 200, 540 }) Line(content, border, y[0], border, y[y.Length - 1]);
        var expected = new List<string[]>();
        for (int row = 0; row + 1 < y.Length; row++) {
            Write(content, 75, y[row] - 12, "Term " + row);
            expected.Add(new[] { "Term " + row, row == 0 ? "Meaning" : Paragraph(content, 203, y[row] - 12, 50) });
            if (row == 0) Write(content, 203, y[row] - 12, "Meaning");
        }

        if (isGrid) Assert.Equal(expected, DrawnGrid(content));
        else Assert.DoesNotContain(Read(content, "Courier").Tables, IsDrawnGrid);
    }

    [Fact]
    public void NotesInACellBelowTheColumnHeadingsStayInTheTable() {
        double[] x = { 72, 172, 272, 372 }, y = { 700, 660, 560 };
        var content = new StringBuilder();
        foreach (double boundary in y) Line(content, x[0], boundary, x[3], boundary);
        foreach (double border in new[] { x[0], x[3] }) Line(content, border, y[0], border, y[2]);
        foreach (double divider in new[] { x[1], x[2] }) Line(content, divider, y[0], divider, y[1]);
        Line(content, x[1], 680, x[3], 680);
        Write(content, 75, 686, "Visit"); Write(content, 175, 686, "Start"); Write(content, 275, 686, "End"); Write(content, 175, 666, "Day 1"); Write(content, 275, 666, "Day 9");
        string note = Paragraph(content, 75, 645, 50);

        Assert.Equal(new[] { new[] { "Visit", "Start", "End" }, new[] { "", "Day 1", "Day 9" }, new[] { note, "", "" } }, DrawnGrid(content));
        Assert.Equal(3, Assert.Single(Read(content, "Courier").Tables).Cells.Single(cell => cell.Text == note).ColumnSpan);
    }

    [Fact]
    public void OneDividedRowUnderItsTitleIsATable() {
        double[] y = { 700, 680, 640 };
        StringBuilder content = Ruled(new[] { 72D, 372 }, y);
        Line(content, 172, y[1], 172, y[2]);
        Write(content, 75, 686, "Contact"); Write(content, 75, 666, "Office", "First floor"); Write(content, 175, 666, "Open on", "weekdays");

        Assert.Equal(new[] { new[] { "Contact", "" }, new[] { "Office First floor", "Open on weekdays" } }, DrawnGrid(content));
    }

    [Fact]
    public void HeadingWithoutARuleBelowItEndsWhereItsColumnsBegin() {
        var content = new StringBuilder();
        foreach (double boundary in new[] { 700D, 640, 620, 600 }) Line(content, 72, boundary, 372, boundary);
        foreach (double border in new[] { 72D, 172, 372 }) Line(content, border, 700, border, 600);
        Line(content, 272, 670, 272, 600);
        Write(content, 75, 686, "Item"); Write(content, 175, 686, "Amounts of both years"); Write(content, 175, 656, "First"); Write(content, 275, 656, "Second");
        for (int row = 0; row < 2; row++) { Write(content, 75, 626 - row * 20, "Item " + row); Write(content, 175, 626 - row * 20, "1" + row); Write(content, 275, 626 - row * 20, "2" + row); }

        Assert.Equal(new[] {
            new[] { "Item", "Amounts of both years", "" }, new[] { "", "First", "Second" }, new[] { "Item 0", "10", "20" }, new[] { "Item 1", "11", "21" }
        }, DrawnGrid(content));
    }

    [Fact]
    public void DividersDrawnALittleApartInDifferentRowsAreOneColumn() {
        var content = new StringBuilder();
        foreach (double boundary in GridY) Line(content, GridX[0], boundary, GridX[3], boundary);
        foreach (double border in new[] { GridX[0], GridX[1], GridX[3] }) Line(content, border, GridY[0], border, GridY[3]);
        Line(content, GridX[2], GridY[0], GridX[2], GridY[1]);
        Line(content, GridX[2] + 5, GridY[1], GridX[2] + 5, GridY[3]);
        WriteCells(content, shift: 4);

        Assert.Equal(CellTexts(3), DrawnGrid(content));
    }

    [Fact]
    public void NarrowBlankColumnsBetweenBordersAreDropped() {
        // The wide blank column that stays is covered by ColumnWithoutAnyValueStaysInTheTableWhenItIsAsWideAsTheOthers.
        StringBuilder content = Ruled(new[] { 72D, 172, 192, 272, 372 }, GridY);
        for (int row = 0; row < 3; row++) {
            WriteCell(content, 75, GridY[row] - 14, row, 0); WriteCell(content, 195, GridY[row] - 14, row, 1); WriteCell(content, 275, GridY[row] - 14, row, 2);
        }

        Assert.Equal(CellTexts(3), DrawnGrid(content));
        Assert.DoesNotContain(Assert.Single(Read(content, "Courier").Tables).Cells, static cell => cell.RowSpan > 1 || cell.ColumnSpan > 1);
    }

    [Fact]
    public void LabelTurnedUpItsMergedCellIsReadOnce() {
        double[] x = { 72, 102, 202, 302 };
        var content = new StringBuilder();
        foreach (double border in x) Line(content, border, GridY[0], border, GridY[3]);
        foreach (double boundary in new[] { GridY[0], GridY[3] }) Line(content, x[0], boundary, x[3], boundary);
        foreach (double boundary in new[] { GridY[1], GridY[2] }) Line(content, x[1], boundary, x[3], boundary);
        content.Append("BT /F1 9 Tf 0 1 -1 0 90 635 Tm (Quarter) Tj ET\n");
        for (int row = 0; row < 3; row++) { Write(content, 105, GridY[row] - 14, "Name " + row); Write(content, 205, GridY[row] - 14, "Value " + row); }

        Assert.Equal(new[] { new[] { "Quarter", "Name 0", "Value 0" }, new[] { "", "Name 1", "Value 1" }, new[] { "", "Name 2", "Value 2" } }, DrawnGrid(content));
        PdfLogicalTable table = Assert.Single(Read(content, "Courier").Tables);
        PdfLogicalTableCell label = Assert.Single(table.Cells, static cell => cell.RowSpan > 1 || cell.ColumnSpan > 1);
        Assert.Equal((0, 0, 3, 1), (label.RowIndex, label.ColumnIndex, label.RowSpan, label.ColumnSpan));
        Assert.Equal(2, table.Cells.Count(static cell => cell.IsCoveredBySpan));
    }

    [Fact]
    public void MergedCellsDrawnOnThePageAreMergedInWord() {
        StringBuilder content = MergedGrid("Planned visits");
        Read(content, "Courier", tagged: false, out PdfDocumentReadResult read);

        using OfficeIMO.Word.WordDocument word = read.ConvertToWordWithEvidence().Value;
        using WordprocessingDocument package = WordprocessingDocument.Open(new MemoryStream(word.ToBytes()), false);
        TableCell[][] rows = Assert.Single(package.MainDocumentPart!.Document!.Body!.Elements<Table>()).Elements<TableRow>()
            .Select(static row => row.Elements<TableCell>().ToArray()).ToArray();

        TableCell wide = Assert.Single(rows.SelectMany(static row => row), static cell => cell.TableCellProperties?.GridSpan?.Val?.Value == 2);
        Assert.Equal("Planned visits", wide.InnerText);
        TableCell tall = rows[1][0];
        Assert.Equal(("North", MergedCellValues.Restart), (tall.InnerText, tall.TableCellProperties!.VerticalMerge!.Val!.Value));
        Assert.Equal(new[] { "", "Day 3", "Day 12" }, rows[rows.Length - 1].Select(static cell => cell.InnerText));
        Assert.Equal(MergedCellValues.Continue, rows[rows.Length - 1][0].TableCellProperties!.VerticalMerge!.Val!.Value);
    }

    [Theory]
    [InlineData("Planned visits", false)]
    // Nothing is set in the wide cell, but its borders still close it.
    [InlineData("", false)]
    [InlineData("Planned visits", true)]
    public void DrawnMergedCellsStayWithTheirTextInEitherReadingDirection(string wide, bool rightToLeft) {
        PdfLogicalTable table = Assert.Single(Read(MergedGrid(wide), "Courier", tagged: false, out _,
            direction: rightToLeft ? PdfReadingDirection.RightToLeft : PdfReadingDirection.LeftToRight).Tables);

        Assert.Equal(rightToLeft
            ? new[] { new[] { wide, "", "Site" }, new[] { "Day 9", "Day 1", "North" }, new[] { "Day 12", "Day 3", "" } }
            : new[] { new[] { "Site", wide, "" }, new[] { "North", "Day 1", "Day 9" }, new[] { "", "Day 3", "Day 12" } },
            table.Rows.Select(static row => row.ToArray()));
        Assert.Equal(rightToLeft ? new[] { (0, 0, 1, 2), (1, 2, 2, 1) } : new[] { (0, 1, 1, 2), (1, 0, 2, 1) },
            table.Cells.Where(static cell => cell.RowSpan > 1 || cell.ColumnSpan > 1)
                .Select(static cell => (cell.RowIndex, cell.ColumnIndex, cell.RowSpan, cell.ColumnSpan)));
    }

    // The text alone gives the same rows and columns as the borders.
    [Fact]
    public void MergedCellIsKeptWhereTextAndBordersGiveTheSameTable() {
        double[] y = { 700, 680, 660, 640, 620 };
        var content = new StringBuilder();
        foreach (double border in GridX) Line(content, border, y[0], border, y[4]);
        for (int boundary = 0; boundary < y.Length; boundary++) Line(content, boundary == 2 ? GridX[1] : GridX[0], y[boundary], GridX[3], y[boundary]);
        for (int row = 0; row < 4; row++) for (int column = 0; column < 3; column++) {
            if (row != 2 || column > 0) Write(content, GridX[column] + 3, y[row] - 14, "R" + row + "C" + column);
        }

        PdfLogicalTable table = Assert.Single(Read(content, "Courier").Tables);

        PdfLogicalTableCell tall = Assert.Single(table.Cells, static cell => cell.RowSpan > 1 || cell.ColumnSpan > 1);
        Assert.Equal(("R1C0", 1, 0, 2, 1), (tall.Text, tall.RowIndex, tall.ColumnIndex, tall.RowSpan, tall.ColumnSpan));
    }

    [Fact]
    public void GridsWithTheSameColumnsStayTwoTables() {
        var content = new StringBuilder();
        double[][] grids = { new[] { 700D, 680, 650, 630 }, new[] { 622D, 602, 572, 552 } };
        foreach (double[] y in grids) {
            Append(content, Ruled(GridX, y));
            for (int row = 0; row < 3; row++) for (int column = 0; column < 3; column++) WriteCell(content, GridX[column] + 3, y[row] - 14, row, column);
        }

        PdfLogicalTable[] tables = Read(content, "Courier").Tables.ToArray();

        Assert.Equal(2, tables.Length);
        Assert.All(tables, table => Assert.Equal(CellTexts(3), table.Rows.Select(row => row.ToArray())));
    }

    [Theory]
    [InlineData(2, "ll")]
    // The second letter is the shadow of the first.
    [InlineData(0.5, "l")]
    public void DoubledLetterKeepsBothWhenTheFontStatesTooLargeWidths(double step, string expected) {
        StringBuilder content = Ruled(GridX, GridY);
        for (int column = 1; column < 3; column++) Write(content, GridX[column] + 3, GridY[0] - 14, "R0C" + column);
        for (int row = 1; row < 3; row++) Write(content, GridX[0] + 3, GridY[row] - 14, "R" + row + "C0");
        Write(content, GridX[0] + 3, GridY[0] - 14, "l");
        Write(content, GridX[0] + 3 + step, GridY[0] - 14, "l");

        Assert.Equal(expected, DrawnGrid(content).First()[0]);
    }

    // A heading over two columns and a label beside two rows.
    private static StringBuilder MergedGrid(string wide) {
        double[] y = { 700, 680, 660, 640 };
        var content = new StringBuilder();
        foreach (double boundary in new[] { y[0], y[1], y[3] }) Line(content, GridX[0], boundary, GridX[3], boundary);
        Line(content, GridX[1], y[2], GridX[3], y[2]);
        foreach (double border in new[] { GridX[0], GridX[1], GridX[3] }) Line(content, border, y[0], border, y[3]);
        Line(content, GridX[2], y[1], GridX[2], y[3]);
        Write(content, 75, 686, "Site");
        Write(content, 175, 686, wide);
        Write(content, 75, 666, "North");
        Write(content, 175, 666, "Day 1");
        Write(content, 275, 666, "Day 9");
        Write(content, 175, 646, "Day 3");
        Write(content, 275, 646, "Day 12");
        return content;
    }

    private static void AssertDrawnGrid(StringBuilder content) {
        WriteCells(content);
        Assert.Equal(CellTexts(3), DrawnGrid(content));
    }

    private static void WriteCells(StringBuilder content, int firstRow = 0, double shift = 0D) {
        for (int row = firstRow; row < 3; row++) for (int column = 0; column < 3; column++) WriteCell(content, GridX[column] + 3 + shift, GridY[row] - 14, row, column);
    }

    // Only the borders make a table of a heading row and cells left to fill in below it.
    private static void WriteCell(StringBuilder content, double x, double y, int row, int column) {
        if (row == 0 || column == 0) Write(content, x, y, "R" + row + "C" + column);
    }

    private static string[][] CellTexts(int rows) =>
        Enumerable.Range(0, rows).Select(row => Enumerable.Range(0, 3).Select(column => row == 0 || column == 0 ? "R" + row + "C" + column : string.Empty).ToArray()).ToArray();

    private static bool IsDrawnGrid(PdfLogicalTable table) => table.Evidence.Any(static evidence => evidence.Code is "table-ruling-lattice" or "table-closed-ruling-grid");

    private static IEnumerable<string[]> DrawnGrid(StringBuilder content) {
        PdfLogicalTable table = Assert.Single(Read(content, "Courier").Tables);
        Assert.True(IsDrawnGrid(table));
        return table.Rows.Select(static row => row.ToArray());
    }
}
