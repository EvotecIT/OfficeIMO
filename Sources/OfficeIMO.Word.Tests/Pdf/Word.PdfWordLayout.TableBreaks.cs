using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

// Where a page ends inside a table, Word closes the frame with the table's bottom border and opens it again with its top border.
// The text area runs from 36 to 805.9 points below the page's top.
public sealed partial class WordPdfWordLayoutTests {
    [Theory]
    [InlineData("rows", 6D, 3D)]
    [InlineData("header", 6D, 3D)]
    [InlineData("split", 6D, 3D)]
    // The split row is one merged cell.
    [InlineData("split merged", 6D, 3D)]
    [InlineData("nested", 6D, 3D)]
    // Merged cells, one of which starts in the row that opens the second page.
    [InlineData("merged", 6D, 3D)]
    [InlineData("floating", 6D, 3D)]
    // Exact rows, whose content is taller than they are.
    [InlineData("exact", 6D, 3D)]
    [InlineData("nested exact", 6D, 3D)]
    // A line that the cells set themselves stays.
    [InlineData("cells", 1.5D, 1.5D)]
    public void SaveAsPdf_ClosesAndReopensATableAtThePageBreak(string kind, double closing, double opening) {
        bool exact = kind.EndsWith("exact", StringComparison.Ordinal);
        static string Side(string side, int size) => $"<w:{side} w:val=\"single\" w:sz=\"{size}\" w:space=\"0\" w:color=\"000000\"/>";
        string borders = "<w:tblBorders>" + Side("top", 24) + Side("bottom", 48) + Side("insideH", 4) + "</w:tblBorders>";
        string? own = kind == "cells" ? "<w:tcBorders>" + Side("top", 12) + Side("bottom", 12) + "</w:tcBorders>" : null;
        string rows = kind == "split merged" ? Row(Cell(150D, Exact("FIRST", 20D)) + Cell(150D, Exact("", 20D))) + Row(Cell(300D, Lines("L", 50), "<w:gridSpan w:val=\"2\"/>"))
            : kind == "split" ? Row(Cell(300D, Exact("FIRST", 20D))) + Row(Cell(300D, Lines("L", 50)))
            : string.Concat(Enumerable.Range(1, 50).Select(row => Row(Cell(300D, Exact("R" + row, exact ? 40D : 20D), own), exact ? 24D : 0D)));
        if (kind == "merged") rows = string.Concat(Enumerable.Range(1, 50).Select(row => Row(Cell(200D, Exact("R" + row, 20D)) +
            Cell(100D, Exact("", 20D), row % 2 == 0 ? "<w:vMerge w:val=\"restart\"/>" : row > 1 ? "<w:vMerge/>" : null))));
        if (exact) rows = rows.Replace("/></w:trPr>", " w:hRule=\"exact\"/></w:trPr>");
        if (kind == "header") rows = Row(Cell(300D, Exact("HEAD", 20D))).Replace("<w:tr>", "<w:tr><w:trPr><w:tblHeader/></w:trPr>") + rows;
        string table = Table(300D, rows, (kind == "floating" ? "<w:tblpPr w:vertAnchor=\"text\" w:horzAnchor=\"margin\" w:tblpY=\"1\"/>" : null) + borders);
        if (kind.StartsWith("nested", StringComparison.Ordinal)) table = Table(400D, Row(Cell(400D, table + Exact("END", 20D))));

        // 250 points from the left there are only lines, no text.
        OfficeRasterImage first = DrawPage(table), second = DrawPage(table, page: 2);
        bool Dark(OfficeRasterImage page, int step) => page.GetPixel(250 * 4, step).R < 128;
        Assert.Equal(closing, Strokes(first, across: false, 250D, 600D, 841D).Last(), .26D);
        Assert.Equal(opening, Strokes(second, across: false, 250D, 0D, 300D).First(), .26D);
        // A set row height counts from the line that usually stands above the row, here half a point.
        if (exact) Assert.Equal(23.5D, Strokes(second, across: false, 250D, 0D, 300D)[1], .26D);
        // The text area holds both lines.
        Assert.InRange(Enumerable.Range(0, first.Height).Last(step => Dark(first, step)) / 4D, 770D, 806.1D);
        Assert.InRange(Enumerable.Range(0, second.Height).First(step => Dark(second, step)) / 4D, 35.7D, 37D);
    }
}
