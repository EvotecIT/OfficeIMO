using System.Data;
using System.Globalization;
using OfficeIMO.Reporting.Html;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Rdl;

namespace OfficeIMO.Reporting.Tests;

public sealed class PageVerticalLineTests {
    [Fact]
    public void VerticalLineEndsInTheLastDetailOnEachPage() {
        var result = Run(CreateReport(), 5, ReportOutputs.Pdf);

        Assert.Collection(result.Pages,
            page => AssertRule(page, new ReportRectangle(12, 13, 0, 42)),
            page => AssertRule(page, new ReportRectangle(12, 8, 0, 42)),
            page => AssertRule(page, new ReportRectangle(12, 8, 0, 22)));
    }

    [Theory]
    [InlineData(true, 20)]
    [InlineData(false, 68)]
    public void VerticalLineEndsBeforeTheFirstFooterWhenTheReportHasNoDetails(bool reportFooter, double bottom) {
        var result = Run(CreateReport(reportFooter), 0, ReportOutputs.Pdf);

        AssertRule(Assert.Single(result.Pages), new ReportRectangle(12, 13, 0, bottom - 13));
    }

    [Fact]
    public void FooterOnlyPageDoesNotReuseADetailAnchorFromThePreviousPage() {
        var result = Run(CreateReport(), 4, ReportOutputs.Pdf);

        Assert.Collection(result.Pages,
            page => AssertRule(page, new ReportRectangle(12, 13, 0, 42)),
            page => AssertRule(page, new ReportRectangle(12, 8, 0, 42)),
            page => AssertRule(page, new ReportRectangle(12, 8, 0, 7)));
    }

    [Fact]
    public void VerticalLineStrokeCannotPaintOutsideThePhysicalPage() {
        var error = Assert.Throws<ReportException>(() => Run(CreateReport(left: 0, thickness: 12), 1, ReportOutputs.Pdf));

        Assert.Equal("REPORT_DRAWING_BOUNDS", error.Code);
        Assert.Contains("horizontal page bounds", error.Message);
    }

    [Fact]
    public void PagesWithoutOneOfTheRuleAnchorsStillRender() {
        // Without a detail or footer to end it, the header-only page omits the rule and keeps its header.
        var headerOnly = Assert.Single(Run(CreateReport(reportFooter: false, pageFooter: false), 0, ReportOutputs.Pdf).Pages);
        Assert.Empty(headerOnly.Items.OfType<PlacedReportRule>());

        // A rule that starts in the first-page report header starts at the body top on later pages.
        var result = Run(CreateReport(reportHeaderStart: true), 5, ReportOutputs.Pdf);
        Assert.Collection(result.Pages,
            page => AssertRule(page, new ReportRectangle(12, 8, 0, 47)),
            page => AssertRule(page, new ReportRectangle(12, 15, 0, 35)),
            page => AssertRule(page, new ReportRectangle(12, 15, 0, 15)));
    }

    [Fact]
    public void ConversionReportsTheLossOfAnAnchoredVerticalLine() {
        var definition = CreateReport();
        using var html = new MemoryStream();
        var result = Run(definition, 1, ReportOutputs.FlowHtml).SaveAsFlowHtml(html);
        Assert.Contains(result.Diagnostics, finding => finding.Code == "REPORT_FLOW_DECORATION"
            && finding.LossKind == OfficeConversionLossKind.Omission);

        byte[] previous = [1, 2, 3];
        using var rdl = new MemoryStream(previous.ToArray());
        var failure = Assert.Throws<OfficeConversionException>(() => RdlReport.Save(definition, rdl, OfficeConversionLossPolicy.Allow));
        Assert.Contains(failure.Report.Diagnostics, finding => finding.Code == "RDL_EXPORT_CRYSTAL_LAYOUT");
        Assert.Equal(previous, rdl.ToArray());
    }

    private static ReportDefinition CreateReport(bool reportFooter = true, double left = 7, double thickness = 1,
        bool pageFooter = true, bool reportHeaderStart = false) {
        var pageHeader = Band(0, 10, 1);
        var bands = new ReportPageBands([Band(0, 5, reportHeaderStart ? 4 : null), pageHeader], [pageHeader],
            pageFooter ? [Band(0, 7)] : []);
        var body = new List<ReportItem> { Band(0, 20, 2, "Records") };
        if (reportFooter) body.Add(Band(20, 14, 3));
        var section = new ReportSection(80, 80, 5, 5, 5, 5, reportFooter ? 34 : 20, body, bands) {
            PageVerticalLines = [new ReportPageVerticalLine(reportHeaderStart ? 4 : 1, 2, 3, left, 3, 15, thickness)]
        };
        var dataset = new ReportDataset("Records", new Dictionary<string, string>(StringComparer.Ordinal) { ["Value"] = "Value" });
        return new ReportDefinition(ReportDefinition.CrystalPositionedProfile, [dataset], [section], CultureInfo.InvariantCulture);
    }

    private static ReportResult Run(ReportDefinition definition, int count, ReportOutputs output) {
        using var rows = new DataTable("Records");
        rows.Columns.Add("Value", typeof(int));
        for (int i = 0; i < count; i++) rows.Rows.Add(i);
        var options = new ReportRunOptions();
        options.SetData("Records", rows);
        return definition.Compile(output).Prepare(options).Run();
    }

    private static ReportPositionedBandItem Band(double top, double height, int? anchor = null, string? dataset = null) =>
        new(new ReportRectangle(0, top, 70, height), [], detailDataset: dataset, anchorId: anchor);

    private static void AssertRule(ReportPage page, ReportRectangle rectangle) {
        var line = Assert.Single(page.Items.OfType<PlacedReportRule>());
        Assert.Equal(rectangle, line.Rectangle);
        Assert.Equal(1, line.Thickness);
    }
}
