using System.Globalization;
using System.Text;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Pdf.Tests;

// What lies over, beside and below a table, and values that only look like the marks of a chart.
public sealed partial class PdfTextTableBoundaryTests {
    [Theory]
    [InlineData("160 600 190 120 re f")]
    // Two boxes that hide the bars together.
    [InlineData("150 600 60 120 re f 210 600 140 120 re f")]
    public void BarsHiddenBelowWhitePaintLeaveATable(string cover) {
        (string Name, int Value)[] items = { ("Fields", 44), ("Woods", 38), ("Lakes", 30), ("Towns", 22), ("Roads", 14) };
        var content = new StringBuilder("0.2 0.4 0.7 rg\n");
        for (int item = 0; item < items.Length; item++) Fill(content, 160, 698 - item * 20, items[item].Value * 4, 10);
        content.Append("1 1 1 rg ").Append(cover).Append(" 0 g\n");
        for (int item = 0; item < items.Length; item++) {
            Text(content, 76, 700 - item * 20, items[item].Name);
            Text(content, 345, 700 - item * 20, items[item].Value.ToString(CultureInfo.InvariantCulture));
        }

        Assert.Equal(5, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Count);
    }

    [Theory]
    [InlineData("1002003004005", 1)]
    [InlineData("1002003004007", 1)]
    [InlineData("100200300400500", 0)]
    public void LongNumberIsAnAxisOnlyWhenAllItsMarksAreWhole(string number, int tables) =>
        Assert.Equal(tables, Assert.Single(Read(Cells("Pump|" + number + ";Tank|7740215583106;Valve|5518840273391;Pipe|9036617245528"))).Tables.Count);

    [Theory]
    [InlineData(450)]
    // The longest line of the list ends further to the right.
    [InlineData(340)]
    public void TextBesideTheRowsAddedToAListStaysOutside(double beside) {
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
        Text(content, beside, 700, "Kept apart");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(entries.Select(static entry => new[] { entry.Name, string.Join(" ", entry.Lines) }), table.Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void LabelledRowsBelowTheLastRuleStayInTheTable() {
        var content = new StringBuilder();
        foreach (double y in new[] { 712D, 694D, 640D }) Fill(content, 72, y, 468, 0.5);
        string[][] rows = {
            new[] { "Amounts", "North", "South" }, new[] { "Sales", "1,250", "1,125" }, new[] { "Goods", "740", "698" }, new[] { "Wages", "210", "202" },
            new[] { "Rent", "90", "85" }, new[] { "Result", "210", "140" }
        };
        for (int row = 0; row < rows.Length; row++) Row(content, 700 - row * 16, rows[row]);

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void RowsOfTheNextTableStayOutOfTheOneAbove() {
        var content = new StringBuilder();
        foreach (double y in new[] { 724D, 704D, 642D, 626D, 606D, 590D, 574D }) Fill(content, 72, y, 468, 0.5);
        string[][] upper = { new[] { "Amounts", "North", "South" }, new[] { "Sales", "1,250", "1,125" }, new[] { "Goods", "740", "698" }, new[] { "Result", "210", "140" } };
        string[][] lower = { new[] { "Rent", "90", "85" }, new[] { "Wages", "110", "102" }, new[] { "Travel", "30", "28" } };
        double[] upperLines = { 712, 696, 680, 648 }, lowerLines = { 616, 600, 584 };
        for (int row = 0; row < upper.Length; row++) Row(content, upperLines[row], upper[row]);
        for (int row = 0; row < lower.Length; row++) Row(content, lowerLines[row], lower[row]);

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(new[] { upper, lower }, tables.Select(static table => table.Rows.Select(static row => row.ToArray()).ToArray()));
    }

    [Fact]
    public void WrappedLabelsBelowTheLastRuleStayInTheirRowAndNotesOutside() {
        var content = new StringBuilder();
        foreach (double y in new[] { 712D, 694D, 654D, 614D }) Fill(content, 72, y, 468, 0.5);
        Row(content, 700, "", "North", "South");
        string[] labels = { "supply", "goods", "labour" };
        for (int row = 0; row < 3; row++) {
            Row(content, 680 - row * 40, "Growth of the", "1." + row, "2." + row);
            Text(content, Columns[0], 668 - row * 40, labels[row]);
        }
        Text(content, Columns[0], 572, "Source: own count");

        Assert.Equal(new[] { new[] { "", "North", "South" }, new[] { "Growth of the supply", "1.0", "2.0" }, new[] { "Growth of the goods", "1.1", "2.1" }, new[] { "Growth of the labour", "1.2", "2.2" } },
            Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(static row => row.ToArray()));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ShortTablesWithTheSameNamesAreAllReadWithoutARuleBelowTheNames(bool headed) {
        var content = new StringBuilder();
        for (int part = 0; part < 3; part++) {
            double top = 700 - part * 120;
            foreach (double y in new[] { top, top - 72 }) Fill(content, 72, y, 468, 0.5);
            if (headed) Text(content, 72, top + 20, new[] { "Arrival", "Training", "Review" }[part]);
            Row(content, top - 14, "Task", "Owner", "Status");
            Row(content, top - 30, "Workspace tour", "Facilities", "Ready");
            Row(content, top - 46, "Review questions and", "Manager", "Planned");
            Row(content, top - 58, "blockers", "", "");
        }

        IReadOnlyList<PdfLogicalTable> tables = Assert.Single(Read(content.ToString())).Tables;

        Assert.Equal(3, tables.Count);
        Assert.All(tables, static table => Assert.Equal(new[] { "Task", "Workspace tour", "Review questions and blockers" }, table.Rows.Select(static row => row[0])));
    }

    [Theory]
    // The work left for the text cannot hold the rules, which have a budget of their own.
    [InlineData(200_000, true)]
    // No budget holds them.
    [InlineData(4_000, false)]
    public void RulesBetweenTheRowsOfATextAreReadOnTheirOwnBudget(int budget, bool kept) {
        string[] left = { "First group", "plans the work", "of the year and", "says who takes", "part in it and", "what it costs" };
        string[] right = { "Second group", "looks at what", "was done and", "writes down what", "should change in", "the next plan" };
        var content = new StringBuilder();
        for (int line = 0; line < left.Length; line++) {
            Text(content, 76, 700 - line * 12, left[line]);
            Text(content, 190, 700 - line * 12, right[line]);
        }
        PdfReadPage page = PdfReadDocument.Open(Build(content.ToString())).Pages[0];
        IReadOnlyList<PdfTextSpan> runs = page.GetTextSpans();
        List<TextLayoutEngine.TextLine> lines = TextLayoutEngine.BuildLines(runs);
        List<PdfStructuredTable> tables = TableDetector.DetectTablesFromBands(TextLayoutEngine.BandLines(lines), 792D);
        Assert.Single(tables);
        var context = new PdfUnderstandingPageContext(page, 1, new PdfTextLayoutOptions(), 100_000, 10_000, budget) { DecodedRuns = runs };
        PdfTableRuling[] rules = Enumerable.Range(0, 5).Select(static row => new PdfTableRuling(72, 697 - row * 12, 300, 697 - row * 12))
            .Concat(Enumerable.Range(0, 5_000).Select(static index => new PdfTableRuling(400 + index % 20 * 8, 600 - index / 20 * 2, 404 + index % 20 * 8, 600 - index / 20 * 2))).ToArray();
        if (kept) context.ConsumeWork(budget - 3_000);

        TableDetector.VerifyTextTables(tables, new PdfPageTableCandidates(context, lines, Array.Empty<PdfTableRuling>(), rules, canRefineExistingGeometry: false));

        Assert.Equal(kept ? 1 : 0, tables.Count);
        Assert.Equal(!kept, context.SkippedTableBorders);
    }

    [Fact]
    public void FirstRowAboveTheRulesKeepsItsLabelWhenItsLastLinesFillTwoColumns() {
        var content = new StringBuilder();
        var expected = new List<string[]>();
        for (int row = 0; row < 3; row++) {
            double y = 700 - row * 80;
            Row(content, y, "Year " + row, "Analyst", "Berlin");
            Row(content, y - 16, "", "Harbour Works", "Full time");
            Row(content, y - 32, "", "Mapped the orders of twelve", "Remote on");
            Row(content, y - 44, "", "clients and their deliveries", "two days");
            Fill(content, 72, y - 54, 468, 0.5);
            expected.Add(new[] { "Year " + row, "Analyst Harbour Works Mapped the orders of twelve clients and their deliveries", "Berlin Full time Remote on two days" });
        }

        Assert.Equal(expected, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(static row => row.ToArray()));
    }

    [Theory]
    [InlineData("Milestone", "Planned", "Status", "Design agreed", "4 September", "Done")]
    [InlineData("Item", "Count", "Amount", "Licences", "2", "900.00")]
    public void NamesCloseAboveTheFirstRowAreARowOfTheirOwn(params string[] cells) {
        var content = new StringBuilder();
        foreach (double y in new[] { 668D, 656D, 644D }) Fill(content, 72, y, 468, 0.5);
        string[][] rows = { cells.Take(3).ToArray(), cells.Skip(3).ToArray(), new[] { "First trial", "12", "35.00" }, new[] { "Open to all", "14", "40.00" } };
        for (int row = 0; row < rows.Length; row++) Row(content, 686 - row * 12, rows[row]);

        Assert.Equal(rows, Assert.Single(Assert.Single(Read(content.ToString())).Tables).Rows.Select(static row => row.ToArray()));
    }

    [Fact]
    public void WrappedNamesCloseAboveTheFirstRowStayOneRow() {
        var content = new StringBuilder();
        foreach (double y in new[] { 656D, 632D, 608D }) Fill(content, 72, y, 468, 0.5);
        Row(content, 698, "Milestone", "Day that was", "Status");
        Row(content, 686, "", "planned first", "");
        Row(content, 662, "Design agreed", "4 September", "Done");
        Row(content, 638, "First trial", "2 October", "Done");
        Row(content, 614, "Open to all", "2 November", "On track");

        PdfLogicalTable table = Assert.Single(Assert.Single(Read(content.ToString())).Tables);

        Assert.Equal(4, table.Rows.Count);
        Assert.Equal(new[] { "Milestone", "Day that was planned first", "Status" }, table.Rows[0]);
    }
}
