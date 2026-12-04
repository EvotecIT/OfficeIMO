using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class ReportCrossTabTests {
    [Fact]
    public void CrossTabContinuesInBothDirectionsAndKeepsOneEditableTable() {
        var result = Run(CreateReport(), ReportOutputs.Pdf | ReportOutputs.FlowHtml);

        Assert.Collection(result.Pages,
            page => AssertPage(page, 25, ["A", "B", "2", "7.50", "0.00", "9", "0.00", "7.50"], "1.1/2", firstTile: true),
            page => AssertPage(page, 25, ["C", "Total", "2", "0.00", "7.50", "9", "0.00", "7.50"], "1.2/2", firstTile: false),
            page => AssertPage(page, 15, ["A", "B", "20", "0.00", "1.25", "Total", "7.50", "8.75"], "2.1/2", firstTile: true),
            page => AssertPage(page, 15, ["C", "Total", "20", "2.75", "4.00", "Total", "2.75", "19.00"], "2.2/2", firstTile: false));

        var flow = Assert.Single(result.FlowSections);
        var logicalRows = flow.Body.Select(band => Assert.IsType<ReportFlowTableRow>(band.FlowRow)).ToArray();
        Assert.Equal(5, logicalRows.Length);
        Assert.All(logicalRows, row => Assert.Equal(5, row.Cells.Count));
        Assert.Equal(new object?[] { null, "A", "B", "C", "Total" }, ScalarValues(logicalRows[0]));
        Assert.Equal(new object?[] { 2, 7.50m, 0m, 0m, 7.50m }, ScalarValues(logicalRows[1]));
        Assert.Equal(new object?[] { "Total", 7.50m, 8.75m, 2.75m, 19m }, ScalarValues(logicalRows[4]));

        var flowOnly = Assert.Single(Run(CreateReport(), ReportOutputs.FlowHtml).FlowSections);
        Assert.Equal(logicalRows.SelectMany(ScalarValues), flowOnly.Body.SelectMany(band => ScalarValues(band.FlowRow!)));
    }

    [Fact]
    public void CrossTabDoesNotSpendWidthOnUnrepeatedLabels() {
        var result = Run(CreateReport(repeatRows: false), ReportOutputs.Pdf);
        var continuation = result.Pages[1].Items.OfType<PlacedReportText>().Where(item => item.Appearance.Frame).ToArray();

        Assert.Equal(new[] { "C", "Total", "0.00", "7.50", "0.00", "7.50" }, continuation.Select(item => item.Value));
        Assert.Equal(6, continuation[0].Rectangle.Left);
    }

    [Fact]
    public void CrossTabCountsEveryPhysicalPageAgainstTheRunLimit() {
        var failure = Assert.Throws<ReportException>(() => Run(CreateReport(), ReportOutputs.Pdf, maxPages: 3));
        Assert.Equal("REPORT_PAGE_LIMIT", failure.Code);
    }

    [Fact]
    public void AFullCrossTabRunStopsBeforeMeasuringTheNextSection() {
        var source = CreateReport();
        var tooLate = Text(new ReportRectangle(0, 0, 80, 10),
            _ => throw new InvalidOperationException("The next section must not be measured."), repeat: false);
        var following = new ReportSection(92, 90, 6, 5, 6, 5, 0, [], new ReportPageBands([tooLate], [], []));
        var definition = new ReportDefinition(source.Profile, source.Datasets, [source.Sections[0], following], source.DefaultCulture);

        var failure = Assert.Throws<ReportException>(() => Run(definition, ReportOutputs.Pdf, maxPages: 4));
        Assert.Equal("REPORT_PAGE_LIMIT", failure.Code);
    }

    private static void AssertPage(ReportPage page, double gridTop, string[] texts, string footer, bool firstTile) {
        var items = page.Items.OfType<PlacedReportText>().ToArray();
        var grid = items.Where(item => item.Appearance.Frame).ToArray();
        Assert.Equal(texts, grid.Select(item => item.Value));
        Assert.Equal(gridTop, grid[0].Rectangle.Top);
        Assert.Equal(26, grid[0].Rectangle.Left);
        Assert.Contains(items, item => item.Value == "Always");
        Assert.Contains(items, item => item.Value == "Header " + footer);
        Assert.Equal(firstTile, items.Any(item => item.Value == "Primary"));
        Assert.Contains(items, item => item.Value == footer);
    }

    private static IEnumerable<object?> ScalarValues(ReportFlowTableRow row) =>
        row.Cells.Select(cell => Assert.IsType<PlacedReportText>(Assert.Single(Assert.Single(cell).Items)).ScalarValue);

    private static ReportDefinition CreateReport(bool repeatRows = true) {
        var appearance = new ReportTextAppearance(false, 0, null, true, false);
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, appearance);
        var value = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, appearance, "0.00");
        var layout = new ReportCrossTabLayout(20, 28, 10, 16, label, label, value, "Total", repeatRows);
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 10, 80, 26), "Sales",
            new ReportCrossTab("Records", "Region", "Product", "Amount", Floating: false), layout);
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), [
            Text(new ReportRectangle(0, 0, 24, 10), _ => "Primary", repeat: false),
            Text(new ReportRectangle(24, 0, 24, 10), _ => "Always", repeat: true),
            Text(new ReportRectangle(48, 0, 32, 10), scope => "Header " + PageLabel(scope), repeat: true, page: true)
        ]);
        var footer = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), [
            Text(new ReportRectangle(0, 0, 80, 10), PageLabel, repeat: true, page: true)
        ]);
        var section = new ReportSection(92, 90, 6, 5, 6, 5, 36, [matrix],
            new ReportPageBands([header], [header], [footer], RequiresPageScope: true, FooterRequiresPageCount: true,
                FirstPageHeaderRequiresPageCount: true, HeaderRequiresPageCount: true));
        var fields = new Dictionary<string, string>(StringComparer.Ordinal) {
            ["Region"] = "Region", ["Product"] = "Product", ["Amount"] = "Amount", ["Include"] = "Include"
        };
        var execution = new ReportRecordExecution((row, _, _) => row["Include"] is true, null, []);
        var dataset = new ReportDataset("Records", fields, Execution: execution);
        return new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [dataset], [section], CultureInfo.InvariantCulture);
    }

    private static string PageLabel(ReportScope scope) => FormattableString.Invariant(
        $"{scope.PageNumber}.{scope.HorizontalPageNumber}/{scope.PageCount ?? throw new InvalidOperationException("The final page count must be known.")}");

    private static ReportTextItem Text(ReportRectangle rectangle, Func<ReportScope, object?> evaluate, bool repeat, bool page = false) =>
        new(rectangle, [new TestExpression(evaluate, page)], 7) { RepeatOnHorizontalPages = repeat };

    private sealed class TestExpression(Func<ReportScope, object?> evaluate, bool page) : ReportExpression("test") {
        internal override bool DependsOnPage => page;
        internal override object? Evaluate(ReportScope scope, CancellationToken cancellationToken) => evaluate(scope);
    }

    private static ReportResult Run(ReportDefinition definition, ReportOutputs outputs, int maxPages = 20) {
        using var rows = new DataTable("Records");
        rows.Columns.Add("Region", typeof(int));
        rows.Columns.Add("Product", typeof(string));
        rows.Columns.Add("Amount", typeof(decimal));
        rows.Columns.Add("Include", typeof(bool));
        rows.Rows.Add(20, "C", 2.75m, true);
        rows.Rows.Add(2, "A", 5.25m, true);
        rows.Rows.Add(9, "B", 7.50m, true);
        rows.Rows.Add(2, "A", 2.25m, true);
        rows.Rows.Add(9, "B", DBNull.Value, true);
        rows.Rows.Add(20, "B", 1.25m, true);
        rows.Rows.Add(9, "A", 99m, false);
        var options = new ReportRunOptions { MaxPages = maxPages };
        options.Data.Add("Records", rows);
        return definition.Compile(outputs).Prepare(options).Run();
    }
}
