using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

// Tables whose rows have no rules of their own, or rules drawn in an unusual way.
public sealed partial class PdfTextTableBoundaryTests {
    [Fact]
    public void FiguresBetweenTheTwoLinesOfTheirLabelAreOneRow() {
        string[][] rows = {
            new[] { "Garden", "2021", "2022", "2023" }, new[] { "Roses", "10.5", "11.2", "12.1" }, new[] { "Herbs and|small trees", "20.4", "21.9", "22.3" }, new[] { "Ferns", "30.1", "31.8", "32.6" }, new[] { "Maples", "40.7", "41.3", "42.9" }
        };
        var content = new StringBuilder();
        double y = 700;
        foreach (string[] row in rows) {
            string[] label = row[0].Split('|');
            for (int line = 0; line < label.Length; line++) Text(content, 76, y - line * 10, label[line]);
            for (int cell = 1; cell < row.Length; cell++) Text(content, 120 + cell * 60, y - (label.Length - 1) * 5, row[cell]);
            y -= label.Length * 10 + 4;
        }
        foreach (double rule in new[] { 712D, 696D, y + 8 }) Line(content, 72, rule, 340, rule);
        foreach (double divider in new[] { 72D, 170, 230, 290, 340 }) Line(content, divider, 712, divider, y + 8);

        Assert.Equal(rows.Select(static row => row.Select(static cell => cell.Replace('|', ' ')).ToArray()), Rows(content));
    }

    [Fact]
    public void FiguresInPartsBesideAWrappedLabelAreOneRow() {
        string[][] rows = {
            new[] { "Item", "Spring", "Summer", "Autumn" }, new[] { "Old|end|of|all|the|big|beds", "13,1|24,3|35,5|46,7|57,9|68,1|79,3|1", "39,3|40,5|51,7|62,9|73,1|84,3|95,5|3", "55,5|66,7|77,9|88,1|99,3|00,5|11,7|5" }, new[] { "New|end|of|all|the|big|beds", "39,3|40,5|51,7|62,9|73,1|84,3|95,5|3", "55,5|66,7|77,9|88,1|99,3|00,5|11,7|5", "71,7|82,9|93,1|04,3|15,5|26,7|37,9|7" }
        };
        double[] x = { 72, 122, 162, 202, 242 };
        var content = new StringBuilder();
        double top = 712;
        Line(content, x[0], top, x[4], top);
        foreach (string[] row in rows) {
            int height = row[0].Split('|').Length;
            for (int cell = 0; cell < 4; cell++) {
                // The cells are centred, so the parts of the figures stand between the lines of the label.
                string[] lines = row[cell].Split('|');
                for (int line = 0; line < lines.Length; line++) Text(content, x[cell] + 3, top - 10 - (height - lines.Length) * 5 - line * 10 - 5, lines[line]);
            }
            top -= height * 10 + 14;
            Line(content, x[0], top, x[4], top);
        }
        foreach (double divider in x) Line(content, divider, 712, divider, top);

        Assert.Equal(3, Rows(content).Length);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RowsOfDotsWithoutAnyLineAcrossThemDrawNoCells(bool whiteLines) {
        string[][] rows = { new[] { "Garden", "2024", "2025" }, new[] { "Roses", "$12 a day", "$14 a day" }, new[] { "Herbs", "On request", "On request" }, new[] { "Trees", "", "" }, new[] { "Ferns", "$6 a day", "$7 a day" }, new[] { "Maples", "On request", "On request" }, new[] { "Lilies", "$3 a day", "$4 a day" } };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) {
            for (int cell = 0; cell < 3; cell++) if (rows[row][cell].Length > 0) Text(content, 76 + cell * 90, 702 - row * 14, rows[row][cell]);
        }
        foreach (double y in new[] { 712D, 698, 684, 670, 642, 628, 614 }) for (double dot = 72; dot < 340; dot += 1.44) Fill(content, dot, y, 0.72, 0.72);
        // White lines on a white page can't be seen.
        if (whiteLines) {
            content.Append("1 1 1 RG\n");
            foreach (double divider in new[] { 72D, 162, 252, 340 }) Line(content, divider, 712, divider, 614);
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void BordersDrawnInSlantedStripsDivideTheRows() {
        string[][] rows = { new[] { "Setting", "Meaning" }, new[] { "WATER", "Opens the tap|for the roses" }, new[] { "LIGHT", "Turns the lamp|on at night" }, new[] { "HEAT", "Warms the house|in winter" } };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) {
            double top = 712 - row * 26;
            Text(content, 76, top - 10, rows[row][0]);
            string[] lines = rows[row][1].Split('|');
            for (int line = 0; line < lines.Length; line++) Text(content, 176, top - 10 - line * 11, lines[line]);
            foreach ((double left, double right) in new[] { (72D, 172D), (172D, 340D) }) {
                Strip(left, top, right, top);
                Strip(left, top - 26, right, top - 26);
                Strip(left, top - 26, left, top);
                Strip(right, top - 26, right, top);
            }
        }

        Assert.Equal(rows.Select(static row => row.Select(static cell => cell.Replace('|', ' ')).ToArray()), Rows(content));

        // The border is cut slanting at both ends, within a strip somewhat wider than itself.
        void Strip(double x1, double y1, double x2, double y2) {
            content.Append("q ").Append(y1 == y2
                ? FormattableString.Invariant($"{x1 - 2} {y1 + 2} m {x2 + 2} {y1 + 2} l {x2 - 2} {y1 - 2} l {x1 + 2} {y1 - 2} l h W n ")
                : FormattableString.Invariant($"{x1 - 2} {y1 - 2} m {x1 - 2} {y2 + 2} l {x1 + 2} {y2 - 2} l {x1 + 2} {y1 + 2} l h W n "));
            Line(content, x1, y1, x2, y2);
            content.Append("Q\n");
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void RulesMadeOfSmallBoxesPartRows(bool backwards) {
        string[][] rows = {
            new[] { "Garden", "Visitors", "Share", "Change" }, new[] { "All gardens|of which:", "1,250", "100.0", "2.5" }, new[] { "Roses", "450", "36.0", "1.0" }, new[] { "Herbs", "300", "24.0", "0.5" }, new[] { "Ferns", "200", "16.0", "0.4" }, new[] { "Maples", "150", "12.0", "0.3" }, new[] { "Lilies", "100", "8.0", "0.2" }, new[] { "Mosses", "50", "4.0", "0.1" }
        };
        double[] x = { 72, 172, 232, 292, 352 };
        var content = new StringBuilder();
        double top = 712;
        for (int row = 0; row < rows.Length; row++) {
            string[] label = rows[row][0].Split('|');
            for (int line = 0; line < label.Length; line++) Text(content, 76, top - 9 - line * 12, label[line]);
            for (int cell = 1; cell < 4; cell++) Text(content, x[cell] + 4, top - 9, rows[row][cell]);
            // Printer drivers paint every border as a box, and a dotted one as a row of them.
            if (row != 2) Fill(content, 72, top, 280, 0.72);
            else for (double dot = 0; dot < 278; dot += 1.44) Fill(content, backwards ? 350.5 - dot : 73 + dot, top, 0.72, 0.72);
            top -= label.Length * 12;
        }
        Fill(content, 72, top, 280, 0.72);
        foreach (double divider in x) Fill(content, divider, top, 0.72, 712 - top);

        Assert.Equal(rows.Select(static row => row.Select(static cell => cell.Replace('|', ' ')).ToArray()), Rows(content));
    }

    [Theory]
    [InlineData("Roses|Herbs|Ferns|Maples", true)]
    // One text that runs on from line to line.
    [InlineData("All gardens of the|town and the small|parks beside them,|summer and winter", false)]
    // The scale of a group whose rows have names of their own.
    [InlineData("Scale|0 none|1 some|2 many", false, "North")]
    public void LabelsWithoutRulesBetweenThemFollowTheRowsBesideThem(string text, bool parted, string name = "") {
        string[] labels = text.Split('|');
        string[][] rows = new[] { new[] { "Garden", "Visitors", "Share" } }.Concat(labels.Select((label, row) => new[] { label, name.Length > 0 ? name + (char)('a' + row) : (750 - row * 90).ToString(System.Globalization.CultureInfo.InvariantCulture), "2" + row + ".5" })).ToArray();

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(Grid(rows, 12, static (column, line) => column > 0 || line is 0 or 1 or 5).ToString())).Tables);

        Assert.Equal(parted ? labels : new[] { string.Join(" ", labels), "", "", "" }, table.Rows.Skip(1).Select(static row => row[0]));
        Assert.Equal(rows.Skip(1).Select(static row => row[1]), table.Rows.Skip(1).Select(static row => row[1]));
    }

    [Fact]
    public void SpacesWrittenBetweenColumnsLeaveThemApart() {
        string[][] rows = { new[] { "None", "10", "No spots at all" }, new[] { "Trace", "21", "One spot, hardly seen" }, new[] { "Mild", "32", "Two spots" }, new[] { "Strong", "43", "Many spots on a leaf" } };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) {
            double y = 700 - row * 14;
            Text(content, 76, y, rows[row][0]);
            Text(content, 180, y, rows[row][1]);
            Text(content, 191.8, y, " ");
            Text(content, 199, y, rows[row][2]);
        }

        Assert.Equal(rows, Rows(content));
    }

    [Fact]
    public void GridOfChartsIsNoTable() {
        var content = new StringBuilder();
        for (int line = 0; line < 4; line++) Line(content, 72, 700 - line * 160, 472, 700 - line * 160);
        for (int line = 0; line < 3; line++) Line(content, 72 + line * 200, 700, 72 + line * 200, 220);
        for (int chart = 0; chart < 6; chart++) {
            // Neighbours have scales of their own.
            double left = 110 + chart % 2 * 200, bottom = 580 - chart / 2 * 160;
            int steps = 4 + chart % 2 * 2;
            for (int line = 0; line <= steps; line++) {
                double y = bottom + line * 96D / steps;
                Line(content, left, y, left + 140, y);
                Text(content, left - 20, y - 3, (line * 10).ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            for (int line = 0; line < 5; line++) Line(content, left + line * 35, bottom, left + line * 35, bottom + 96);
            Text(content, left, bottom - 24, "Harvest of year " + (chart + 1));
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Theory]
    [InlineData("Roses|Herbs|Ferns", "12.50|8.20|6.10", "14.00|9.10|7.30", 4)]
    [InlineData("Roses .........|Herbs .........", "12.50|8.20", "14.00|9.10", 3)]
    // A label in two lines, beside a value with its share or a single value.
    [InlineData("Roses and the|herbs", "12.50|(8.2)", "14.00|(9.1)", 2)]
    [InlineData("Roses|Herbs|Ferns", "12.50", "14.00", 2)]
    [InlineData("Roses and all the|flourishing herbs|grandmother liked", "12.50|(8.2)|[1.2]", "14.00|(9.1)|[1.3]", 2)]
    [InlineData("Roses and all the|flourishing herbs|grandmother liked", "12.50|(8.20)|6.10", "14.00|9.10|(7.30)", 4)]
    [InlineData("Roses|Herbs|Ferns", "red and|white or|yellow", "12.50|8.20|6.10", 2)]
    public void TaggedRowWithAColumnOfValuesInEachCellIsSeveralRows(string labels, string first, string second, int expected) {
        PdfLogicalTable table = ReadTagged(new[] { "Plant", "Spring", "Autumn" }, new[] { labels, first, second });

        Assert.Equal(expected, table.Rows.Count);
        if (expected > 2) Assert.Equal(new[] { labels.Split('|')[1], first.Split('|')[1], second.Split('|')[1] }, table.Rows[2]);
    }

    [Fact]
    public void RowsAfterSeveralSplitTaggedRowsKeepTheirPlaces() {
        PdfLogicalTable table = ReadTagged(new[] { "Plant", "Spring", "Autumn" }, new[] { "Roses|Herbs|Ferns", "12.50|8.20|6.10", "14.00|9.10|7.30" },
            new[] { "Maples|Lilies|Tulips", "4.00|3.70|2.20", "5.60|4.90|2.80" }, new[] { "All plants", "36.70", "43.70" });

        Assert.Equal(new[] { "Plant", "Roses", "Herbs", "Ferns", "Maples", "Lilies", "Tulips", "All plants" }, table.Rows.Select(static row => row[0]));
        Assert.DoesNotContain(table.Cells, static cell => cell.RowSpan > 1 || cell.ColumnSpan > 1 || cell.IsCoveredBySpan);
    }

    private static PdfLogicalTable ReadTagged(params string[][] rows) {
        using var created = PdfDocument.Create(new PdfCreateOptions { CompressContentStreams = false }.EnableTaggedPdfCatalogMarkers());
        created.Canvas(canvas => canvas.Structure(PdfCanvasStructureRole.Table, table => {
            for (int row = 0; row < rows.Length; row++) {
                string[] cells = rows[row];
                double y = 80 + row * 50;
                table.Structure(PdfCanvasStructureRole.TableRow, line => {
                    for (int cell = 0; cell < cells.Length; cell++) {
                        string text = cells[cell].Replace('|', '\n');
                        double x = 40 + cell * 120;
                        line.Structure(PdfCanvasStructureRole.TableCell, place => place.Text(text, OfficeLength.Points(x), OfficeLength.Points(y), OfficeLength.Points(110), OfficeLength.Points(60)));
                    }
                });
            }
        }));

        return Assert.Single(ReadTables(created.ToBytes()));
    }

    [Fact]
    public void LabelsOverTwoColumnsKeepTheirWidthInEveryRow() {
        string[][] rows = { new[] { "Garden", "Visitors", "Share" }, new[] { "Roses", "750", "20.5" }, new[] { "Herbs", "660", "21.5" }, new[] { "Ferns", "570", "22.5" }, new[] { "Maples", "480", "23.5" } };
        double[] x = { 72, 112, 172, 232, 292 };
        var content = new StringBuilder();
        for (int line = 0; line <= rows.Length; line++) Line(content, line is 0 or 1 or 5 ? 72 : 172, 712 - line * 12, 292, 712 - line * 12);
        Line(content, 112, 712, 112, 700);
        foreach (double divider in new[] { 72D, 172, 232, 292 }) Line(content, divider, 712, divider, 652);
        Text(content, 76, 702, "No.");
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++) Text(content, (row == 0 || cell > 0 ? x[cell + 1] : x[0]) + 4, 702 - row * 12, rows[row][cell]);

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] { "Roses", "Herbs", "Ferns", "Maples" }, table.Rows.Skip(1).Select(static row => row[0]));
        Assert.Equal(4, table.Cells.Count(static cell => cell.ColumnIndex == 0 && cell.ColumnSpan == 2 && cell.RowSpan == 1));
    }

    // Three columns with the given height of rows; the function says which pieces of the row rules are drawn.
    private static StringBuilder Grid(string[][] rows, double height, Func<int, int, bool> isRuled) {
        double[] x = { 72, 172, 232, 292 };
        var content = new StringBuilder();
        for (int line = 0; line <= rows.Length; line++)
            for (int column = 0; column < 3; column++) if (isRuled(column, line)) Line(content, x[column], 712 - line * height, x[column + 1], 712 - line * height);
        foreach (double divider in x) Line(content, divider, 712, divider, 712 - rows.Length * height);
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++) Text(content, x[cell] + 4, 702 - row * height, rows[row][cell]);
        return content;
    }

    private static void Line(StringBuilder content, double x1, double y1, double x2, double y2) =>
        content.Append(FormattableString.Invariant($"0.5 w {x1} {y1} m {x2} {y2} l S\n"));
}
