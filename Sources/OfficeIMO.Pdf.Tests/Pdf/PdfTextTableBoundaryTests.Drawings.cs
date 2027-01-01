using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

// Text of formulas, charts and page layout that lines up like cells, and tables that were cut into pieces.
public sealed partial class PdfTextTableBoundaryTests {
    [Fact]
    public void FormulasAreNoTables() {
        var content = new StringBuilder();
        for (int formula = 0; formula < 3; formula++) {
            double y = 700 - formula * 60;
            Sized(content, 100, y, 10, "F =");
            Sized(content, 150, y + 6, 10, "a + 1");
            Sized(content, 150, y - 6, 10, "b");
            Sized(content, 280, y + 6, 10, "c - 2");
            Sized(content, 280, y - 6, 10, "d");
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Theory]
    // The marks below two charts beside each other, and marks whose spaces are missing.
    [InlineData("Rain|Snow;Many|Few;0 20 40 60 80 100|0 20 40 60 80 100")]
    [InlineData("Rain|1.5;Snow|2.5;Wind|3.1;100806040200|3.7")]
    // Lists that go on in the next column.
    [InlineData("1. Open the lid|5. Let it dry;2. Take the filter|6. Put it back;3. Rinse it|7. Close the lid;4. Shake it|8. Switch it on")]
    [InlineData("- Open the lid|- Let it dry;- Take the filter|- Put it back;- Rinse it|- Close the lid;- Shake it|- Switch it on")]
    // People beside each other, each with an address of their own below.
    [InlineData("Robin Sample|Kim Example|Jo Person;Water desk|Forest desk|Air desk;Office two|Office nine|Office one;robin@example.com|kim@example.com|jo@example.com;Harbour road|Station road|Mill road")]
    public void TextPlacedInColumnsIsNoTable(string text) => Assert.Empty(Assert.Single(Read(Cells(text))).Tables);

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AmountsBesideTheirBarsAreNoTable(bool drawn) {
        (string Name, int Value)[] items = { ("Fields", 44), ("Woods", 38), ("Lakes", 30), ("Towns", 22), ("Roads", 14) };
        var content = new StringBuilder();
        for (int item = 0; item < items.Length; item++) {
            double y = 700 - item * 20;
            if (drawn) content.Append(FormattableString.Invariant($"0.2 0.4 0.7 rg 160 {y - 2} {items[item].Value * 4} 10 re f 0 g\n"));
            Text(content, 76, y, items[item].Name);
            Text(content, 345, y, items[item].Value.ToString(System.Globalization.CultureInfo.InvariantCulture));
        }

        Assert.Equal(drawn ? 0 : 1, Assert.Single(Read(content.ToString())).Tables.Count);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void LegendOfAChartIsNoTable(bool keyed) {
        string[] colors = { "0.8 0.1 0.1", "0.1 0.6 0.1", "0.1 0.1 0.8", "0.8 0.6 0.1", "0.5 0.1 0.6", "0.1 0.6 0.6", "0.3 0.3 0.3", "0.9 0.4 0.4", "0.4 0.9 0.4", "0.4 0.4 0.9" };
        string[] names = { "Regional offices", "Schools", "Covered markets", "Libraries", "Hospitals", "Harbours", "Town halls", "Theatres", "Bridges", "Tunnels" };
        var content = new StringBuilder();
        for (int item = 0; item < names.Length; item++) {
            double x = item % 2 == 0 ? 90 : 300, y = 700 - item / 2 * 12;
            if (keyed) content.Append(FormattableString.Invariant($"{colors[item]} rg {x - 10} {y} 6 6 re f 0 g\n"));
            Text(content, x, y, names[item]);
        }

        Assert.Equal(keyed ? 0 : 1, Assert.Single(Read(content.ToString())).Tables.Count);
    }

    [Fact]
    public void ParagraphBesideTheNamesInAFigureIsNoTable() {
        string[] text = {
            "The number of people who moved to the coast", "went up in the first part of the year, as it", "did in the years before, while fewer of them",
            "left the towns further inland. Most of those", "who moved had found work there already, and", "the others said that they were looking for it.", "Prices for homes rose at the same time there."
        };
        string[] names = { "North shore", "South shore", "Islands", "Hills" };
        var content = new StringBuilder();
        for (int line = 0; line < text.Length; line++) Text(content, 60, 700 - line * 12, text[line]);
        for (int line = 0; line < names.Length; line++) Text(content, 340, 688 - line * 12, names[line]);

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void StatementsBesideEachOtherAreTwoTables() {
        var content = new StringBuilder();
        Statement(content, 40, 295);
        Statement(content, 310, 565, total: "Sum");

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(2, tables.Count);
        Assert.All(tables, static table => Assert.Equal(7, table.Rows.Count));
        Assert.All(tables, static table => Assert.Equal(new[] { "Goods", "(740)", "(698)" }, table.Rows[2]));
    }

    [Fact]
    public void GridLinesOfAChartAreNoTable() {
        var content = new StringBuilder();
        for (int line = 0; line < 4; line++) {
            Fill(content, 100, 700 - line * 30, 400, 0.5);
            Text(content, 104, 703 - line * 30, ((3 - line) * 20).ToString(System.Globalization.CultureInfo.InvariantCulture));
        }
        foreach (double x in new[] { 100D, 500D }) Fill(content, x, 610, 0.5, 90);
        Text(content, 200, 655, "Rain");
        Text(content, 330, 682, "Snow");
        Text(content, 420, 628, "Wind");

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void GroupHeadingKeepsATableInOnePiece() {
        var content = new StringBuilder();
        string[][] rows = {
            new[] { "Harbours", "0.7", "4.8" }, new[] { "Railways", "0.4", "2.2" }, new[] { "Rest of them", "0.3", "2.6" }, new[] { "Other regions" },
            new[] { "Buildings", "1.0", "5.7" }, new[] { "Machines", "0.8", "5.6" }, new[] { "All together", "3.2", "20.9" }
        };
        double y = 700;
        foreach (string[] row in rows) {
            if (row.Length == 1) y -= 12;
            for (int cell = 0; cell < row.Length; cell++) Text(content, cell == 0 ? 76 : 200 + cell * 100, y, row[cell]);
            y -= 12;
        }

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(rows.Select(static row => row[0]), table.Rows.Select(static row => row[0]));
    }

    private static string Cells(string text) {
        var content = new StringBuilder();
        string[] rows = text.Split(';');
        for (int row = 0; row < rows.Length; row++) {
            string[] cells = rows[row].Split('|');
            for (int cell = 0; cell < cells.Length; cell++) Text(content, 76 + cell * (cells.Length > 2 ? 162 : 254), 700 - row * 12, cells[cell]);
        }
        return content.ToString();
    }

    // The names of the columns stand above the first rule, and rules set off the sums.
    private static StringBuilder Statement(StringBuilder content, double left, double right, string total = "Result") {
        string[][] rows = {
            new[] { "Amounts", "2022", "2021" }, new[] { "Sales", "1,250", "1,125" }, new[] { "Goods", "(740)", "(698)" }, new[] { "Margin", "510", "427" },
            new[] { "Wages", "(210)", "(202)" }, new[] { "Rent", "(90)", "(85)" }, new[] { total, "210", "140" }
        };
        for (int row = 0; row < rows.Length; row++) {
            double y = 700 - row * 14;
            Text(content, left + 2, y, rows[row][0]);
            for (int cell = 1; cell < 3; cell++) Text(content, right - (2 - cell) * 60 - rows[row][cell].Length * 5.4, y, rows[row][cell]);
            if (row is 0 or 2 or 3 or 5 or 6) Fill(content, left, y - 5, right - left, 0.5);
        }
        return content;
    }

    private static void Sized(StringBuilder content, double x, double y, double size, string text) =>
        content.Append(FormattableString.Invariant($"BT /F1 {size} Tf 1 0 0 1 {x} {y} Tm (")).Append(text).Append(") Tj ET\n");
}
