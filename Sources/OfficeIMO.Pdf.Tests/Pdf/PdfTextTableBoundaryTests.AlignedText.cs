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

    [Theory]
    [InlineData("Report", 20, 710)]
    [InlineData("Amounts in euros", 9, 698)]
    public void TextAboveTheNamesLeavesThemInATableRuledOnlyBelowItsRows(string text, int size, int y) {
        var content = new StringBuilder(FormattableString.Invariant($"BT /F1 {size} Tf 72 {y} Td ({text}) Tj ET\n"));
        foreach (double rule in new[] { 680D, 656D, 632D }) Fill(content, 72, rule, 468, 0.5);
        Row(content, 686, "Item", "Count", "Amount");
        Row(content, 662, "Licences", "2", "900.00");
        Row(content, 638, "Support", "1", "350.00");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] {
            new[] { "Item", "Count", "Amount" },
            new[] { "Licences", "2", "900.00" },
            new[] { "Support", "1", "350.00" }
        }, table.Rows);
    }

    [Fact]
    public void RulesBelowTheRowsLeaveTheNamesAndTheFirstRowInTheTable() {
        var content = new StringBuilder();
        foreach (double y in new[] { 656D, 632D, 608D }) Fill(content, 72, y, 468, 0.5);
        Row(content, 686, "Milestone", "Planned", "Status");
        Row(content, 662, "Design agreed", "4 September", "Done");
        Row(content, 638, "First trial", "2 October", "Done");
        Row(content, 614, "Open to all", "2 November", "On track");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] {
            new[] { "Milestone", "Planned", "Status" },
            new[] { "Design agreed", "4 September", "Done" },
            new[] { "First trial", "2 October", "Done" },
            new[] { "Open to all", "2 November", "On track" }
        }, table.Rows);
    }

    [Fact]
    public void FirstRowAboveTheRulesKeepsAllParagraphsOfItsCells() {
        var content = new StringBuilder();
        var expected = new List<string[]>();
        for (int row = 0; row < 3; row++) {
            double y = 700 - row * 80;
            Row(content, y, "Year " + row, "Analyst", "");
            Row(content, y - 16, "", "Harbour Works", "");
            Row(content, y - 32, "", "Mapped the orders of twelve", "");
            Row(content, y - 44, "", "clients and their deliveries", "");
            Fill(content, 72, y - 54, 468, 0.5);
            expected.Add(new[] { "Year " + row, "Analyst Harbour Works Mapped the orders of twelve clients and their deliveries" });
        }

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(expected, table.Rows);
    }

    [Fact]
    public void FiguresAboveARuledHeaderStayOutsideTheTable() {
        var content = new StringBuilder();
        foreach (double y in new[] { 680D, 660D, 600D }) Fill(content, 72, y, 468, 0.5);
        Row(content, 690, "38.00", "37.00", "1.00");
        Row(content, 666, "Date", "Task", "Hours");
        Row(content, 644, "12 October", "Answer questions", "6.50");
        Row(content, 628, "13 October", "Review the wording", "7.00");
        Row(content, 612, "14 October", "Phone requests", "7.50");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] { "Date", "Task", "Hours" }, table.Rows[0]);
        Assert.Equal(4, table.Rows.Count);
    }

    [Fact]
    public void ShortTablesWithTheSameNamesBetweenTheSameRulesAreAllRead() {
        var content = new StringBuilder();
        for (int part = 0; part < 3; part++) {
            double top = 700 - part * 120;
            foreach (double y in new[] { top, top - 20, top - 72 }) Fill(content, 72, y, 468, 0.5);
            Text(content, 72, top + 20, new[] { "Arrival", "Training", "Review" }[part]);
            Row(content, top - 14, "Task", "Owner", "Status");
            Row(content, top - 34, "Workspace tour", "Facilities", "Ready");
            Row(content, top - 52, "Review questions and", "Manager", "Planned");
            Row(content, top - 64, "blockers", "", "");
        }

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(3, tables.Count);
        Assert.All(tables, static table => Assert.Equal(new[] {
            new[] { "Task", "Owner", "Status" },
            new[] { "Workspace tour", "Facilities", "Ready" },
            new[] { "Review questions and blockers", "Manager", "Planned" }
        }, table.Rows));
    }

    [Theory]
    [InlineData("72 700 m 540 700 l S 72 680 m 540 680 l S 72 600 m 540 600 l S\n")]
    [InlineData("72 600 468 100 re S 72 680 m 540 680 l S\n")]
    // The outline alone, as one shape or as four lines.
    [InlineData("72 600 468 100 re S\n")]
    [InlineData("72 600 m 540 600 l S 540 600 m 540 700 l S 540 700 m 72 700 l S 72 700 m 72 600 l S\n")]
    public void FewLinesAreEnoughForATableOnAPageThatDrawsNothingElse(string lines) {
        var content = new StringBuilder(lines);
        Row(content, 686, "Finding", "What to do first", "Later");
        Row(content, 666, "Loose cover", "Close the cover and check that", "None");
        Row(content, 654, "", "the seal lies flat all around", "");
        Row(content, 636, "Noise", "Stop the pump at once and call", "Replace");
        Row(content, 624, "", "the person who looks after it", "");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(new[] {
            new[] { "Finding", "What to do first", "Later" },
            new[] { "Loose cover", "Close the cover and check that the seal lies flat all around", "None" },
            new[] { "Noise", "Stop the pump at once and call the person who looks after it", "Replace" }
        }, table.Rows.Select(static row => row.ToArray()));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ContentsBetweenTheLinesOfThePageAreNoTable(bool dotted) {
        var content = new StringBuilder("72 740 m 540 740 l S\n72 60 m 540 60 l S\n");
        string[] names = { "Purpose", "Parts", "Pump", "Tank", "Use", "First start", "Every day", "Care" };
        string[] numbers = { "1", "2", "2.1", "2.2", "3", "3.1", "3.2", "4" };
        for (int entry = 0; entry < names.Length; entry++) {
            string page = (entry + 3).ToString(System.Globalization.CultureInfo.InvariantCulture);
            if (dotted) Row(content, 700 - entry * 14, numbers[entry], names[entry].PadRight(40, '.') + page);
            else Row(content, 700 - entry * 14, numbers[entry] + " " + names[entry], "", page);
        }

        Assert.DoesNotContain(Assert.Single(Read(content.ToString())).Tables, static table => table.DetectionKind == "ruling-lattice");
    }

    [Fact]
    public void TitleOverAListBetweenTwoLinesIsNoRow() {
        var content = new StringBuilder("72 740 m 540 740 l S\n72 560 m 540 560 l S\n");
        Text(content, 270, 720, "SHORT FORMS");
        string[][] rows = { new[] { "kW", "Power of the pump" }, new[] { "bar", "Pressure in the tank" }, new[] { "rpm", "Turns of the shaft" }, new[] { "dB", "Noise beside the pump" }, new[] { "mm", "Width of the pipe" } };
        for (int row = 0; row < rows.Length; row++) Row(content, 690 - row * 16, rows[row]);

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(rows, table.Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void ListWithWrappedMeaningsIsOneTable() {
        (string Name, string[] Lines)[] entries = {
            ("AB", new[] { "First meaning" }), ("CDE", new[] { "A longer meaning that needs all of the room", "it has and then goes on below", "until the text comes to its end" }), ("FG", new[] { "Third meaning" }), ("HI", new[] { "Fourth meaning" }),
            ("JKL", new[] { "Another one that is too long for the line it", "starts on and wraps to the next" }),
            ("MN", new[] { "Sixth meaning" }), ("OP", new[] { "Seventh meaning" }), ("QRS", new[] { "Eighth meaning" }), ("TU", new[] { "Ninth meaning" })
        };
        var content = new StringBuilder();
        double y = 700;
        foreach ((string name, string[] lines) in entries) {
            Text(content, 76, y, name);
            foreach (string line in lines) { Text(content, 140, y, line); y -= 11.5; }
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
    public void WrappedNamesAboveRowsOfFiguresAreOneHeader() {
        var content = new StringBuilder();
        foreach (double y in new[] { 760D, 40D }) Fill(content, 60, y, 492, 0.5);
        foreach (double y in new[] { 700D, 570D }) Fill(content, 72, y, 468, 0.5);
        Row(content, 686, "Usual rate", "Rate with the new", "Power");
        Row(content, 673, "of events", "way of working", "");
        for (int row = 0; row < 5; row++) Row(content, 654 - row * 19, (24 + row * 6) + "%", (16 + row * 4) + "%", (78 + row * 3) + "%");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(6, table.Rows.Count);
        Assert.Equal(new[] { "Usual rate of events", "Rate with the new way of working", "Power" }, table.Rows[0]);
    }

    [Fact]
    public void TextPanelsBesideEachOtherAreNoTable() {
        string[] left = { "First group", "plans the work", "of the year and", "says who takes", "part in it and", "what it costs" };
        string[] right = { "Second group", "looks at what", "was done and", "writes down what", "should change in", "the next plan" };
        var content = new StringBuilder();
        for (int line = 0; line < left.Length; line++) {
            Text(content, 76, 700 - line * 12, left[line]);
            Text(content, 190, 700 - line * 12, right[line]);
        }

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Fact]
    public void NestedHeadingsAreNoTable() {
        var content = new StringBuilder();
        Text(content, 76, 700, "9");
        Text(content, 130, 700, "Watching the water");
        Text(content, 76, 675, "9.1");
        Text(content, 130, 675, "High levels");
        Text(content, 76, 650, "9.1.1");
        Text(content, 130, 650, "What counts as high");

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
        Text(content, 100, 700, "People");
        Text(content, 100, 680, "Change");

        Assert.Empty(Assert.Single(Read(content.ToString())).Tables);
    }

    [Theory]
    // The third font shows its hyphens as minus signs.
    [InlineData("/F1")]
    [InlineData("/F3")]
    public void ASignForNoValueKeepsItsColumn(string font) {
        var content = new StringBuilder();
        foreach (double y in new[] { 700D, 680D, 606D }) Fill(content, 72, y, 260, 0.5);
        string none = font == "/F3" ? "\u2212" : "-";
        var rows = new[] { new[] { "Cost", "Old", "New" }, new[] { "Rent", none, "100" }, new[] { "Power", none, "250" }, new[] { "Water", none, "310" }, new[] { "Phone", none, "90" } };
        for (int row = 0; row < rows.Length; row++) {
            Text(content, 76, 686 - row * 18, rows[row][0]);
            Text(content, 220, 686 - row * 18, row == 0 ? rows[row][1] : "-", row == 0 ? "/F1" : font);
            Text(content, 250, 686 - row * 18, rows[row][2]);
        }

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void FiguresBelowATextInTheirColumnAreRowsOfTheirOwn() {
        var content = new StringBuilder();
        foreach (double y in new[] { 700D, 680D, 600D }) Fill(content, 72, y, 468, 0.5);
        Row(content, 686, "Name", "Count", "Remark");
        Row(content, 666, "Alpha", "N/A", "First");
        Row(content, 658.5, "", "100", "");
        Row(content, 651, "", "200", "");
        Row(content, 630, "Beta", "300", "Second");
        Row(content, 610, "Gamma", "400", "Third");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.DoesNotContain(table.Rows, static row => row[1].Contains("100", StringComparison.Ordinal) && row[1].Contains("200", StringComparison.Ordinal));
        Assert.Contains(table.Rows, static row => row[1] == "200");
    }

    private static void Row(StringBuilder content, double y, params string[] cells) {
        for (int cell = 0; cell < cells.Length; cell++) if (cells[cell].Length > 0) Text(content, Columns[cell], y, cells[cell]);
    }

    // Word processors draw a rule as a thin filled rectangle.
    private static void Fill(StringBuilder content, double x, double y, double width, double height) =>
        content.Append(FormattableString.Invariant($"{x} {y} {width} {height} re f\n"));
}
