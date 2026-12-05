using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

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
    public void CrossTabReservesSpaceForTheFullPrintDateOnPrimaryTiles() {
        const string date = "2026-08-13";
        var dateText = new ReportTextItem(new ReportRectangle(0, 0, 49.7, 11.05),
            [new TestExpression(_ => date, page: false)], 10);
        var source = CreateReport(followingPageHeader: new ReportCrossTabPageHeader([dateText], 3));
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), []);
        var footerBand = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 10), [
            Text(new ReportRectangle(0, 0, 80, 10), _ => "Footer", repeat: true)
        ]);
        var bands = new ReportPageBands([header], [header], [footerBand]);
        var definition = new ReportDefinition(source.Profile, source.Datasets,
            [source.Sections[0] with { PageBands = bands, UseStandardFontMetrics = true }], source.DefaultCulture);

        var result = Run(definition, ReportOutputs.Pdf | ReportOutputs.FlowHtml);

        Assert.Equal(6, result.PageCount);
        for (int tile = 0; tile < result.PageCount; tile += 2) {
            var texts = result.Pages[tile].Items.OfType<PlacedReportText>().ToArray();
            var printedDate = Assert.Single(texts, text => text.Value == date);
            var footer = Assert.Single(texts, text => text.Value == "Footer");
            double gridBottom = texts.Where(text => text.Appearance.Frame).Max(text => Bottom(text));
            Assert.Equal(gridBottom + 3, printedDate.Rectangle.Top, 6);
            Assert.True(Bottom(printedDate) < footer.Rectangle.Top);
            Assert.DoesNotContain(result.Pages[tile + 1].Items.OfType<PlacedReportText>(), text => text.Value == date);
        }

        var logical = Assert.Single(result.FlowSections).Body;
        Assert.NotNull(logical[logical.Count - 2].FlowRow);
        Assert.Equal(date, Assert.IsType<PlacedReportText>(Assert.Single(logical[logical.Count - 1].Items)).Value);
        Assert.Single(logical.SelectMany(band => band.Items).OfType<PlacedReportText>(), text => text.Value == date);

        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        using var document = PdfDocument.Load(output.ToArray());
        Assert.Equal(3, document.ExtractText().Split([date], StringSplitOptions.None).Length - 1);

        static double Bottom(PlacedReportText text) => text.Rectangle.Top + text.Rectangle.Height;
    }

    [Fact]
    public void CompanionChartUsesTheSelectedMatrixAndRequiresExplicitPresentationConsent() {
        var source = CreateReport();
        var section = Assert.Single(source.Sections);
        var matrix = Assert.IsType<ReportCrossTabItem>(Assert.Single(section.Items));
        var chart = new ReportCrossTabChartItem(new ReportRectangle(0, 1, 80, 30), matrix.Definition,
            "Sales", "Product", "Amount", "Arial");
        var positionedMatrix = new ReportCrossTabItem(matrix.Rectangle with { Top = 32 },
            "Sales", matrix.Definition, matrix.Layout);
        var definition = new ReportDefinition(source.Profile, source.Datasets,
            [section with { Items = [chart, positionedMatrix], BodyHeight = 58 }], source.DefaultCulture);
        const ReportOutputs outputs = ReportOutputs.Pdf | ReportOutputs.FlowHtml;

        var failure = Assert.Throws<ReportException>(() => definition.Compile(outputs));
        Assert.Equal("REPORT_CHART_PRESENTATION_APPROXIMATION", failure.Code);
        Assert.Empty(definition.Compile(ReportOutputs.TabularXlsx).Diagnostics);
        var plan = definition.Compile(outputs, OfficeConversionLossPolicy.Allow);
        Assert.Equal(OfficeConversionLossKind.Approximation, Assert.Single(plan.Diagnostics).LossKind);

        using var rows = CreateRows();
        var options = new ReportRunOptions();
        options.Data.Add("Records", rows);
        var prepared = plan.Prepare(options);
        var result = prepared.Run();
        Assert.Equal(failure.Code, Assert.Single(result.Diagnostics).Code);
        var image = Assert.Single(result.Pages.SelectMany(page => page.Items).OfType<PlacedReportImage>());
        Assert.Equal(new ReportRectangle(6, 16, 80, 30), image.Rectangle);
        Assert.Contains(image, result.Pages[0].Items);
        var flow = Assert.Single(result.FlowSections);
        var flowImage = Assert.Single(flow.Body.SelectMany(band => band.Items).OfType<PlacedReportImage>());
        Assert.Same(image.Bytes, flowImage.Bytes);
        var matrixHeader = flow.Body.Select(band => band.FlowRow).First(row => row is not null);
        Assert.Equal(new object?[] { null, "A", "B", "C", "Total" }, ScalarValues(matrixHeader!));

        rows.Rows[6]["Amount"] = 10_000m;
        var rejectedChanged = plan.Prepare(options).Run();
        Assert.Equal(image.Bytes, ChartImage(rejectedChanged));
        rows.Rows[0]["Amount"] = 50m;
        Assert.False(image.Bytes.SequenceEqual(ChartImage(plan.Prepare(options).Run())));
        Assert.Equal(image.Bytes, ChartImage(prepared.Run()));

        static byte[] ChartImage(ReportResult run) =>
            Assert.Single(run.Pages.SelectMany(page => page.Items).OfType<PlacedReportImage>()).Bytes;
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

    private static ReportDefinition CreateReport(bool repeatRows = true, ReportCrossTabPageHeader? followingPageHeader = null) {
        var appearance = new ReportTextAppearance(false, 0, null, true, false);
        var label = new ReportCrossTabCellStyle(7, ReportTextAlignment.Left, false, appearance);
        var value = new ReportCrossTabCellStyle(7, ReportTextAlignment.Right, false, appearance, "0.00");
        var layout = new ReportCrossTabLayout(20, 28, 10, 16, label, label, value, "Total", repeatRows);
        var matrix = new ReportCrossTabItem(new ReportRectangle(0, 10, 80, 26), "Sales",
            new ReportCrossTab("Records", "Region", "Product", "Amount", Floating: false), layout, followingPageHeader);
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
        using var rows = CreateRows();
        var options = new ReportRunOptions { MaxPages = maxPages };
        options.Data.Add("Records", rows);
        return definition.Compile(outputs).Prepare(options).Run();
    }

    private static DataTable CreateRows() {
        var rows = new DataTable("Records");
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
        return rows;
    }
}
