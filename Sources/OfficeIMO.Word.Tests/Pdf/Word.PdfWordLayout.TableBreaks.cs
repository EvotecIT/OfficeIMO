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

    // A dashed line between two rows keeps its three points above the shading of the row below it.
    [Theory]
    [InlineData("body")]
    [InlineData("nested")]
    [InlineData("header")]
    [InlineData("box")]
    public void SaveAsPdf_ShadingLeavesTheDashedLineAboveItWhole(string story) {
        string table = Table(200D, Row(Cell(200D, Exact("", 20D))) + Row(Cell(200D, Exact("", 20D), Shade("FFFF00"))), Borders("tblBorders", "dashed", 24, "insideH"));
        if (story == "nested") table = Table(300D, Row(Cell(300D, table + Exact("", 20D))));
        if (story == "box") table = Paragraph(null, 240, AnchoredShape(7, 0, 100D, "FFFFFF", table + Exact("", 1D), "t"));
        OfficeRasterImage page = DrawPage(story == "header" ? Exact("", 20D) : table, header: story == "header" ? table : null, exact: false);
        double[][] lines = Enumerable.Range(0, 60).Select(step => Strokes(page, across: false, 211D + step / 4D, 0D, 260D)).Where(widths => widths.Length == 5).ToArray();
        Assert.NotEmpty(lines);
        Assert.All(lines, widths => Assert.Equal(3D, widths[2], .26D));
    }

    // The row that opens a page has the table's thin line above it. An empty turned cell that makes the row tall gives up the room of the
    // usual thick line, as a cell with a line of the same height does.
    [Fact]
    public void SaveAsPdf_TurnedCellInARowThatOpensAPageHasNoRoomForTheUsualLine() {
        double After(string? direction) {
            static string Side(string side, int size) => $"<w:{side} w:val=\"single\" w:sz=\"{size}\" w:space=\"0\" w:color=\"000000\"/>";
            string nested = Table(100D, Row(Cell(100D, Exact("IN", 20D)))) + Exact("A", 20D);
            using var pdf = Render(Table(300D, Row(Cell(200D, Exact("FIRST", 752D)) + Cell(100D, Exact("", 20D))) +
                Row(Cell(200D, nested) + Cell(100D, Exact("", 80D), direction)).Replace("<w:tr>", "<w:tr><w:trPr><w:cantSplit/></w:trPr>") +
                Row(Cell(200D, Exact("AFTER", 20D)) + Cell(100D, Exact("", 20D))), "<w:tblBorders>" + Side("top", 4) + Side("bottom", 4) + Side("insideH", 48) + "</w:tblBorders>"));
            return Baseline(pdf.GetPage(2), "AFTER");
        }
        Assert.Equal(After(null), After("<w:textDirection w:val=\"btLr\"/>"), .1D);
    }
}
