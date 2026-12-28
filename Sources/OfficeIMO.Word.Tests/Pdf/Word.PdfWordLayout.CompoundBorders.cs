using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using Xunit;

namespace OfficeIMO.Tests;

// Borders of two or three lines around paragraphs and tables.
public sealed partial class WordPdfWordLayoutTests {
    private static string Borders(string element, string style, int size, params string[] inner) => $"<w:{element}>" + string.Concat(new[] { "top", "left", "bottom", "right" }.Concat(inner)
        .Select(side => $"<w:{side} w:val=\"{style}\" w:sz=\"{size}\" w:space=\"0\" w:color=\"000000\"/>")) + $"</w:{element}>";

    /// <summary>The widths of the lines and gaps met on a straight way over the page, in points, from the first dark pixel to the last.</summary>
    private static double[] Strokes(OfficeRasterImage page, bool across, double at, double from, double to) {
        bool Dark(int step) => (across ? page.GetPixel(step, (int)(at * 4D)) : page.GetPixel((int)(at * 4D), step)).R < 128;
        int first = (int)(from * 4D), last = (int)(to * 4D);
        while (first < last && !Dark(first)) first++;
        while (last > first && !Dark(last)) last--;
        var widths = new List<double>();
        for (int step = first, start = first; step <= last; step++)
            if (step == last || Dark(step) != Dark(step + 1)) {
                widths.Add((step + 1 - start) / 4D);
                start = step + 1;
            }
        return widths.ToArray();
    }

    private static OfficeRasterImage DrawPage(string body, int page = 1, string? header = null, bool? exact = null) {
        using WordDocument document = Load(body, header);
        return OfficeRasterImageDecoder.Decode(PdfPageImageRenderer.RenderPageAsPng(
            document.ToPdf(new() { IncludePageNumbers = false, UseExactPlacement = exact }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }), page, 4D));
    }

    // Word names the lines of a border from the left and from the top on every side. A gap is as wide as the thin line.
    [Theory]
    [InlineData("triple", new[] { 3D, 3D, 3D, 3D, 3D })]
    [InlineData("thinThickMediumGap", new[] { 3D, 1.5D, 1.5D })]
    [InlineData("thickThinMediumGap", new[] { 1.5D, 1.5D, 3D })]
    [InlineData("thickThinSmallGap", new[] { .75D, .75D, 3D })]
    [InlineData("thinThickThinSmallGap", new[] { .75D, .75D, 3D, .75D, .75D })]
    public void SaveAsPdf_DrawsEveryLineOfACompoundBorder(string style, double[] strokes) {
        string text = Exact("TEXT", 60D, "<w:pBdr/>").Replace("<w:pBdr/>", Borders("pBdr", style, 24));
        string table = Table(300D, Row(Cell(300D, Exact("TEXT", 60D))), Borders("tblBorders", style, 24));
        foreach (string body in new[] { Exact("BEFORE", 40D) + text + Exact("AFTER", 40D), Exact("BEFORE", 40D) + table + Exact("AFTER", 40D) }) {
            OfficeRasterImage page = DrawPage(body);
            double right = body.Contains("<w:tbl>", StringComparison.Ordinal) ? 330D : 559D;
            foreach (double[] found in new[] {
                Strokes(page, across: true, 130D, 10D, 52D), Strokes(page, across: true, 130D, right - 20D, right + 25D),
                Strokes(page, across: false, 250D, 60D, 100D), Strokes(page, across: false, 250D, 125D, 175D) }) {
                Assert.Equal(strokes.Length, found.Length);
                for (int index = 0; index < strokes.Length; index++) Assert.InRange(found[index], strokes[index] - .26D, strokes[index] + .26D);
            }
        }
    }

    // The corner of a table belongs to the horizontal line. Where a horizontal line ends at a side that goes on, the side shows,
    // unless the line is as thick and darker. Where two lines cross, the thicker one shows, otherwise the horizontal one.
    [Theory]
    [InlineData("FF0000 48", "0000FF 48", "FF0000 48", "0000FF 48", "FF0000", "FF0000", "FF0000")]
    [InlineData("000000 48", "000000 48", "BFBFBF 48", "000000 48", "000000", "000000", "BFBFBF")]
    [InlineData("BFBFBF 48", "BFBFBF 48", "000000 48", "BFBFBF 48", "BFBFBF", "000000", "000000")]
    [InlineData("BFBFBF 24", "BFBFBF 24", "000000 48", "BFBFBF 24", "BFBFBF", "BFBFBF", "000000")]
    [InlineData("00AA00 24", "00AA00 24", "BFBFBF 16", "000000 48", "00AA00", "00AA00", "000000")]
    public void SaveAsPdf_TableLinesOfDifferentColorsMeetAsInWord(string ends, string sides, string insideRows, string insideColumns, string corner, string side, string crossing) {
        static string Line(string name, string line) => $"<w:{name} w:val=\"single\" w:sz=\"{line.Substring(7)}\" w:space=\"0\" w:color=\"{line.Substring(0, 6)}\"/>";
        string row = Row(Cell(100D, Exact("", 30D)) + Cell(100D, Exact("", 30D)));
        OfficeRasterImage page = DrawPage(Table(200D, row + row, "<w:tblBorders>" + Line("top", ends) + Line("left", sides) + Line("bottom", ends) +
            Line("right", sides) + Line("insideH", insideRows) + Line("insideV", insideColumns) + "</w:tblBorders>"), exact: false);
        // The middles of the lines met on a way across the first row and on one down the first column.
        int[] columns = Middles(page.Width, step => page.GetPixel(step, 55 * 4)), rows = Middles(page.Height, step => page.GetPixel(80 * 4, step));
        Assert.Equal(3, columns.Length);
        Assert.Equal(3, rows.Length);
        Assert.Equal((corner, side, crossing), (Color(0, 0), Color(0, 1), Color(1, 1)));

        string Color(int column, int line) {
            OfficeColor color = page.GetPixel(columns[column], rows[line]);
            return $"{color.R:X2}{color.G:X2}{color.B:X2}";
        }
        static int[] Middles(int length, Func<int, OfficeColor> pixel) {
            int[] painted = Enumerable.Range(0, length).Where(step => pixel(step).G < 200 || pixel(step).R < 200).ToArray();
            int[] starts = painted.Where(step => !painted.Contains(step - 1)).ToArray(), last = painted.Where(step => !painted.Contains(step + 1)).ToArray();
            return starts.Zip(last, (from, to) => (from + to) / 2).ToArray();
        }
    }

    // Cells give the four lines around the middle of the table. Whichever of them are missing, one of the others fills the whole place where they meet.
    [Theory]
    [InlineData("", "000000 48", "FF0000 48", "FF0000 48", "000000")]
    [InlineData("", "BFBFBF 48", "FF0000 48", "FF0000 48", "FF0000")]
    [InlineData("000000 48", "", "0000FF 48", "FF0000 48", "000000")]
    [InlineData("", "0000FF 48", "", "000000 48", "0000FF")]
    [InlineData("0000FF 48", "", "000000 48", "", "0000FF")]
    [InlineData("000000 48", "FF0000 48", "0000FF 48", "", "000000")]
    [InlineData("000000 48", "FF0000 48", "BFBFBF 48", "BFBFBF 48", "FF0000")]
    [InlineData("BFBFBF 48", "000000 16", "0000FF 48", "FF0000 16", "BFBFBF")]
    [InlineData("BFBFBF 48", "000000 16", "BFBFBF 16", "BFBFBF 16", "000000")]
    public void SaveAsPdf_OneLineFillsThePlaceWhereCellBordersMeet(string left, string right, string up, string down, string shown) {
        static string Side(string name, string line) => line.Length == 0 ? "" : $"<w:{name} w:val=\"single\" w:sz=\"{line.Substring(7)}\" w:space=\"0\" w:color=\"{line.Substring(0, 6)}\"/>";
        static string Box(params string[] sides) => Cell(100D, Exact("", 30D), "<w:tcBorders>" + string.Concat(sides) + "</w:tcBorders>");
        OfficeRasterImage page = DrawPage(Table(200D, Row(Box(Side("bottom", left), Side("right", up)) + Box()) + Row(Box(Side("right", down)) + Box(Side("top", right)))), exact: false);
        // Where the lines are, seen halfway along each of them.
        int[] columns = Painted(page.Width, step => page.GetPixel(step, 50 * 4)).Concat(Painted(page.Width, step => page.GetPixel(step, 88 * 4))).ToArray();
        int[] rows = Painted(page.Height, step => page.GetPixel(86 * 4, step)).Concat(Painted(page.Height, step => page.GetPixel(186 * 4, step))).ToArray();
        foreach (int column in new[] { columns.Min() + 1, columns.Max() - 1 })
            foreach (int row in new[] { rows.Min() + 1, rows.Max() - 1 }) {
                OfficeColor color = page.GetPixel(column, row);
                Assert.Equal(shown, $"{color.R:X2}{color.G:X2}{color.B:X2}");
            }

        static IEnumerable<int> Painted(int length, Func<int, OfficeColor> pixel) =>
            Enumerable.Range(0, length).Where(step => pixel(step).G < 200 || pixel(step).R < 200);
    }

    // The lines of a page border meet at its outer corner and none of them reaches past it.
    [Theory]
    [InlineData("single", new[] { 3D })]
    [InlineData("double", new[] { 3D, 3D, 3D })]
    [InlineData("thinThickMediumGap", new[] { 3D, 1.5D, 1.5D })]
    public void SaveAsPdf_PageBorderHasFullCorners(string style, double[] strokes) {
        string border = Borders("pgBorders w:offsetFrom=\"page\"", style, 24).Replace("w:space=\"0\"", "w:space=\"24\"").Replace("</w:pgBorders w:offsetFrom=\"page\">", "</w:pgBorders>");
        OfficeRasterImage page = DrawPage("<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/>" + border + "</w:sectPr></w:pPr></w:p>" + Exact("NEXT", 20D));
        foreach (bool across in new[] { true, false }) {
            double[] found = Strokes(page, across, 300D, 0D, 60D);
            Assert.Equal(strokes.Length, found.Length);
            for (int index = 0; index < strokes.Length; index++) Assert.InRange(found[index], strokes[index] - .26D, strokes[index] + .26D);
            // The outer line of one side starts where the outer line of the other one stands.
            int corner = Enumerable.Range(0, 200).First(step => (across ? page.GetPixel(step, 102) : page.GetPixel(102, step)).R < 128);
            Assert.InRange(corner / 4D, 23.7D, 24.3D);
        }
    }

    // Where a table goes on at the next page, its frame ends like at the end of the table: the outer lines meet there, and so do the inner ones.
    [Fact]
    public void SaveAsPdf_ClosesACompoundFrameAtThePageBreak() {
        string rows = string.Concat(Enumerable.Range(1, 60).Select(row => Row(Cell(300D, Exact("ROW" + row, 20D)))));
        OfficeRasterImage page = DrawPage(Table(300D, rows, Borders("tblBorders", "thinThickMediumGap", 24, "insideH")));
        int left = Enumerable.Range(0, page.Width).First(x => page.GetPixel(x, 400 * 4).R < 128);
        // Between the two lines of the left side, the outer line of the last rule is the last one met, and the outer one of the first rule the first.
        Assert.Equal(1.5D, Strokes(page, across: false, left / 4D + 3.75D, 600D, 841D).Last(), .26D);
        Assert.Equal(3D, Strokes(page, across: false, left / 4D + 3.75D, 0D, 300D).First(), .26D);
    }
}
