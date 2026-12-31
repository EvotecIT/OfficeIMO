using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

// Tables whose columns are only gaps in the text, between a few rules or none, and texts beside each other that are no table.
public sealed partial class PdfTextTableBoundaryTests {
    private static readonly double[] Columns = { 76, 220, 400 };

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void HeaderLineAndOuterRulesHoldATableWithWrappedRows(bool boxed) {
        var content = new StringBuilder();
        // The rules of the page's header and footer.
        foreach (double y in new[] { 760D, 40D }) Fill(content, 60, y, 492, 0.5);
        foreach (double y in new[] { 700D, 680D, 590D }) Fill(content, 72, y, 468, 0.5);
        if (boxed) foreach (double x in new[] { 72D, 540D }) Fill(content, x, 590, 0.5, 110);
        Row(content, 686, "Finding", "What to do first", "Later");
        Row(content, 666, "Loose cover", "Close the cover and check that", "None");
        Row(content, 654, "", "the seal lies flat all around", "");
        Row(content, 636, "Low pressure", "Fill the tank to the mark", "Check again");
        Row(content, 618, "Noise", "Stop the pump at once and call", "Replace");
        Row(content, 606, "", "the person who looks after it", "");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] {
            new[] { "Finding", "What to do first", "Later" },
            new[] { "Loose cover", "Close the cover and check that the seal lies flat all around", "None" },
            new[] { "Low pressure", "Fill the tank to the mark", "Check again" },
            new[] { "Noise", "Stop the pump at once and call the person who looks after it", "Replace" }
        }, table.Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void ListWithWrappedMeaningsIsOneTable() {
        (string Name, string[] Lines)[] entries = {
            ("AB", new[] { "First meaning" }), ("CDE", new[] { "Second meaning" }), ("FG", new[] { "Third meaning" }), ("HI", new[] { "Fourth meaning" }),
            ("JKL", new[] { "A longer meaning that needs all of the room", "it has and then goes on below" }),
            ("MN", new[] { "Sixth meaning" }), ("OP", new[] { "Seventh meaning" }), ("QRS", new[] { "Eighth meaning" }), ("TU", new[] { "Ninth meaning" })
        };
        var content = new StringBuilder();
        double y = 700;
        foreach ((string name, string[] lines) in entries) {
            Text(content, 76, y, name);
            foreach (string line in lines) { Text(content, 160, y, line); y -= 11.5; }
            y -= 4.5;
        }

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(entries.Select(static entry => new[] { entry.Name, string.Join(" ", entry.Lines) }), table.Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void ColumnLimitsLieInTheGaps() {
        string[][] rows = {
            new[] { "Model", "Kind", "Size" }, new[] { "Small one", "Reader", "300" }, new[] { "The middle one of them", "Writer and reader", "580" },
            new[] { "Large", "Reader", "1200" }, new[] { "Largest", "Writer", "3700" }
        };
        double[] starts = { 76, 214, 330 };
        var content = new StringBuilder();
        for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 3; cell++) Text(content, starts[cell], 700 - row * 13, rows[row][cell]);

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.InRange(table.Columns[0].To, 194.5, 213.5);
        Assert.InRange(table.Columns[1].From, 194.5, 214.5);
        Assert.InRange(table.Columns[1].To, 305.5, 329.5);
        Assert.InRange(table.Columns[2].From, 305.5, 330.5);
    }

    [Fact]
    public void TextPanelsBesideEachOtherAreNoTable() {
        string[] left = { "The first group plans the", "work of the year and says", "who takes part in it", "and what it may cost", "before anything begins" };
        string[] right = { "The second group looks at", "what was done and writes", "down what should change", "so that the next plan", "starts from what it found" };
        var content = new StringBuilder();
        for (int line = 0; line < left.Length; line++) {
            Text(content, 76, 700 - line * 12, left[line]);
            Text(content, 330, 700 - line * 12, right[line]);
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void AddressesBesideEachOtherAreNoTable() {
        string[] left = { "Institute of Water Studies", "North Harbour Building", "12 Example Street", "Sampletown 10001", "Phone: 555-010-0100" };
        string[] right = { "Department of River Works", "Second Floor, Room 14", "480 Sample Avenue", "Exampleville 20002", "Phone: 555-010-0199" };
        var content = new StringBuilder();
        for (int line = 0; line < left.Length; line++) {
            Text(content, 76, 700 - line * 12, left[line]);
            Text(content, 330, 700 - line * 12, right[line]);
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void TwoPairsOfTextAreATableOnlyBelowABoldHeader() {
        Assert.Empty(Assert.Single(Read(Pairs("/F1").ToString())).Tables);
        Assert.Single(Assert.Single(Read(Pairs("/F2").ToString())).Tables);

        static StringBuilder Pairs(string font) {
            var content = new StringBuilder();
            string[][] rows = { new[] { "Step", "Who does it" }, new[] { "Start", "The office in town" }, new[] { "Finish", "The people on site" } };
            for (int row = 0; row < rows.Length; row++) for (int cell = 0; cell < 2; cell++) Text(content, 76 + cell * 130, 700 - row * 12, rows[row][cell], row == 0 ? font : "/F1");
            return content;
        }
    }

    [Fact]
    public void ScalesOnBothSidesOfAChartAreNoTableWithItsLegend() {
        var content = new StringBuilder();
        for (int step = 0; step <= 8; step++) {
            Text(content, 76, 700 - step * 20, (160 - step * 20).ToString(System.Globalization.CultureInfo.InvariantCulture));
            Text(content, 400, 700 - step * 20, (8 - step).ToString(System.Globalization.CultureInfo.InvariantCulture) + ".0");
        }
        Text(content, 100, 670, "People");
        Text(content, 330, 650, "Change");

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    private static void Row(StringBuilder content, double y, params string[] cells) {
        for (int cell = 0; cell < cells.Length; cell++) if (cells[cell].Length > 0) Text(content, Columns[cell], y, cells[cell]);
    }

    // Word processors draw a rule as a thin filled rectangle.
    private static void Fill(StringBuilder content, double x, double y, double width, double height) =>
        content.Append(FormattableString.Invariant($"{x} {y} {width} {height} re f\n"));
}
