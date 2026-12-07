using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Reporting.Model;
using OfficeIMO.Reporting.Pdf;
using PdfDocument = OfficeIMO.Pdf.PdfDocument;

namespace OfficeIMO.Reporting.Tests;

public sealed class PageTotalTests {
    [Fact]
    public void FixedFootersUseTheFinalCountAcrossSections() {
        var firstSection = CreateSection("First section", "Continued first section");
        var secondSection = CreateSection("Second section");
        var report = new ReportDefinition("FixedFooter", Array.Empty<ReportDataset>(),
            new[] { firstSection, secondSection }, CultureInfo.InvariantCulture);

        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();
        using var output = new MemoryStream();
        result.SaveAsPdf(output);
        output.Position = 0;
        using var document = PdfDocument.Load(output);

        Assert.Equal(3, result.PageCount);
        Assert.Equal("First section Page 1 of 3 Continued first section Page 2 of 3 Second section Page 3 of 3",
            Regex.Replace(document.ExtractText(), @"\s+", " ").Trim());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void DeferredHeadersKeepPlacementDrawOrderAndFlowAcrossSections(bool paintBackground) {
        var title = CreateBand(new Literal("First section"), 14, 0);
        var header = CreateBand(new PageTotal(), 12, 0, anchor: 1, backgroundRgb: paintBackground ? 0xabcdef : null);
        var bands = new ReportPageBands([title, header], [header], [CreateBand(new Literal("Footer"), 12, 0)],
            FirstPageHeaderRequiresPageCount: true, HeaderRequiresPageCount: true);
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 60,
            [CreateBand(new Literal("Row A"), 30, 0, anchor: 2), CreateBand(new Literal("Row B"), 30, 30, anchor: 2)], bands) {
            PageVerticalLines = [new ReportPageVerticalLine(1, 2, 3, 10, 3, 16, 1)],
            RightMarginOverlap = paintBackground ? .4 : 0
        };
        var report = new ReportDefinition("FixedHeader", Array.Empty<ReportDataset>(),
            [section, CreateSection("Last section")], CultureInfo.InvariantCulture);
        var result = report.Compile(ReportOutputs.Pdf | ReportOutputs.FlowHtml).Prepare(new ReportRunOptions()).Run();
        Assert.Equal(3, result.PageCount);
        if (paintBackground) {
            Assert.Equal(new ReportRectangle(5, 19, 190, 12), Assert.IsType<PlacedReportFilledBox>(result.Pages[0].Items[0]).Rectangle);
            Assert.Equal(new ReportRectangle(5, 5, 190, 12), Assert.IsType<PlacedReportFilledBox>(result.Pages[1].Items[0]).Rectangle);
        }
        int ruleIndex = paintBackground ? 1 : 0;
        Assert.Equal(new ReportRectangle(15, 22, 0, 25), Assert.IsType<PlacedReportRule>(result.Pages[0].Items[ruleIndex]).Rectangle);
        Assert.Equal(new ReportRectangle(15, 8, 0, 25), Assert.IsType<PlacedReportRule>(result.Pages[1].Items[ruleIndex]).Rectangle);
        Assert.Equal(new[] { "First section", "Page 1 of 3", "Row A", "Footer" },
            result.Pages[0].Items.OfType<PlacedReportText>().Select(item => item.Value));
        Assert.Equal(new[] { "Page 2 of 3", "Row B", "Footer" },
            result.Pages[1].Items.OfType<PlacedReportText>().Select(item => item.Value));
        Assert.Equal("Page 3 of 3", result.Pages[2].Items.OfType<PlacedReportText>().Last().Value);

        var flow = report.Compile(ReportOutputs.FlowHtml).Prepare(new ReportRunOptions()).Run();
        Assert.Empty(flow.Pages);
        Assert.Equal(new[] { "First section" }, ReadingHeader(flow));
        Assert.Equal(new[] { "First section" }, ReadingHeader(result));
    }

    [Fact]
    public void ABreakAfterADeferredUnderlaidHeaderStartsANewPage() {
        // The underlay is reserved with zero height and no items, so the page looks blank until the header is painted.
        var underlay = new ReportPositionedBandItem(new ReportRectangle(0, 0, 160, 14),
            [new ReportTextItem(new ReportRectangle(0, 0, 160, 12), [new Literal("Report header")], 10)]) { UnderlaysFollowing = true };
        var reportFooter = new ReportPositionedBandItem(new ReportRectangle(0, 0, 160, 14),
            [new ReportTextItem(new ReportRectangle(0, 0, 160, 12), [new Literal("Report footer")], 10)]) {
            PageBreakBefore = ReportPageBreak.BeforeBand
        };
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 14, [reportFooter],
            new ReportPageBands([underlay], [], [], FirstPageHeaderRequiresPageCount: true));
        var report = new ReportDefinition("UnderlaidHeader", Array.Empty<ReportDataset>(), [section], CultureInfo.InvariantCulture);

        var result = report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();

        Assert.Collection(result.Pages,
            page => Assert.Equal("Report header", Assert.Single(page.Items.OfType<PlacedReportText>()).Value),
            page => Assert.Equal("Report footer", Assert.Single(page.Items.OfType<PlacedReportText>()).Value));
    }

    [Fact]
    public void AHeaderThatUsesTheFinalCountMustHaveFixedHeight() {
        var header = new ReportPositionedBandItem(new ReportRectangle(0, 0, 80, 14),
            [new ReportTextItem(new ReportRectangle(0, 0, 80, 12), [new PageTotal()], 10)], suppressIfBlank: true);
        var section = new ReportSection(200, 80, 5, 5, 5, 5, 0, [],
            new ReportPageBands([header], [], [], FirstPageHeaderRequiresPageCount: true));
        var report = new ReportDefinition("VariableHeader", Array.Empty<ReportDataset>(), [section], CultureInfo.InvariantCulture);
        var failure = Assert.Throws<ReportException>(() => report.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run());

        Assert.Equal("REPORT_PAGE_TOTAL_LAYOUT", failure.Code);
        Assert.Equal("Header", failure.Location);
    }

    private static IEnumerable<string> ReadingHeader(ReportResult result) => result.FlowSections[0].Header.Items
        .OfType<PlacedReportText>().Where(item => item.IsFlowVisible).Select(item => item.ReadingValue);

    private static ReportSection CreateSection(params string[] labels) {
        var bands = labels.Select((label, index) => CreateBand(new Literal(label), 48, index * 48d)).ToArray();
        var footer = CreateBand(new PageTotal(), 16, 0);
        var pagination = new ReportPageBands(Array.Empty<ReportItem>(), Array.Empty<ReportItem>(), new[] { footer },
            FooterRequiresPageCount: true);
        return new ReportSection(200, 80, 5, 5, 5, 5, 48 * labels.Length, bands, pagination);
    }

    private static ReportPositionedBandItem CreateBand(ReportExpression expression, double height, double top, int? anchor = null,
        int? backgroundRgb = null) {
        var text = new ReportTextItem(new ReportRectangle(0, 0, 160, 12), new[] { expression }, 10);
        return new ReportPositionedBandItem(new ReportRectangle(0, top, 160, height), new[] { text }, anchorId: anchor) {
            BackgroundRgb = backgroundRgb
        };
    }

    private sealed class Literal(string value) : ReportExpression(value) {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => Source;
    }

    private sealed class PageTotal() : ReportExpression("Page N of M") {
        internal override bool DependsOnPage => true;
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) =>
            $"Page {scope.PageNumber} of {scope.PageCount ?? throw new InvalidOperationException("The final page count must be known.")}";
    }
}
