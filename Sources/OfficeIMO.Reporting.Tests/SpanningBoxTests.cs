using System.Globalization;
using OfficeIMO.Reporting.Model;

namespace OfficeIMO.Reporting.Tests;

public sealed class SpanningBoxTests {
    [Fact]
    public void OpenSpanningBoxTracksPlacedHeaderAndFooterAcrossThreePages() {
        var result = CreateReport(includeEnd: true).Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();

        Assert.Collection(result.Pages,
            page => AssertEdges(page, [new(11, 10, 0, 59), new(65, 10, 0, 59), new(11, 10, 54, 0)]),
            page => AssertEdges(page, [new(11, 11, 0, 58), new(65, 11, 0, 58)]),
            page => AssertEdges(page, [new(11, 11, 0, 48), new(65, 11, 0, 48), new(11, 59, 54, 0)]));
    }

    [Fact]
    public void BoxEndingAtTheTopOfAFooterMovedToTheNextPageDrawsOnlyItsBottomRule() {
        var result = CreateReport(includeEnd: true, endHeight: 14, endOffset: 0).Compile(ReportOutputs.Pdf)
            .Prepare(new ReportRunOptions()).Run();

        Assert.Collection(result.Pages,
            page => AssertEdges(page, [new(11, 10, 0, 59), new(65, 10, 0, 59), new(11, 10, 54, 0)]),
            page => AssertEdges(page, [new(11, 11, 0, 58), new(65, 11, 0, 58)]),
            page => AssertEdges(page, [new(11, 11, 0, 58), new(65, 11, 0, 58)]),
            page => AssertEdges(page, [new(11, 11, 54, 0)]));
    }

    [Fact]
    public void BoxWithoutItsAnchoredFooterFailsBeforeExport() {
        var prepared = CreateReport(includeEnd: false).Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions());

        var error = Assert.Throws<ReportException>(() => prepared.Run());

        Assert.Equal("REPORT_DRAWING_BOUNDS", error.Code);
        Assert.Contains("anchor", error.Message);
    }

    [Fact]
    public void HeaderBoxBottomTracksTheMeasuredHeightOfTheMiddleBand() {
        var shortResult = Render("Short line");
        var longResult = Render("This wider sentence needs several lines in the middle report header.");
        var shortBox = Assert.IsType<PlacedReportFilledBox>(Assert.Single(shortResult.Pages).Items[0]);
        var longBox = Assert.IsType<PlacedReportFilledBox>(Assert.Single(longResult.Pages).Items[0]);
        Assert.Equal(10, shortBox.Rectangle.Top);
        Assert.Equal(shortBox.Rectangle.Top, longBox.Rectangle.Top);
        Assert.Equal(29, shortBox.Rectangle.Height);
        var longText = Assert.Single(longResult.Pages[0].Items.OfType<PlacedReportText>());
        Assert.True(longText.Rectangle.Height > 12);
        Assert.Equal(shortBox.Rectangle.Height + longText.Rectangle.Height - 12, longBox.Rectangle.Height, 6);

        static ReportResult Render(string caption) {
            var growth = new ReportTextItem(new ReportRectangle(4, 0, 60, 12), [new Caption(caption)], 10) { Grows = true };
            var middle = new ReportPositionedBandItem(new ReportRectangle(0, 0, 70, 12), [growth]);
            var bands = new ReportPageBands([Band(0, 20, 1), middle, Band(0, 10, 2)], [], []);
            var section = new ReportSection(80, 200, 5, 5, 5, 5, 4, [Band(0, 4)], bands,
                SpanningBoxes: [new ReportHeaderSpanningBox(1, 2, 0, 70, 5, 2, 1, 0xeeeeee, 0x5a79a5)]);
            var definition = new ReportDefinition("Growing header", [], [section], CultureInfo.InvariantCulture);
            return definition.Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions()).Run();
        }
    }

    private sealed class Caption(string text) : ReportExpression(text) {
        internal override object Evaluate(ReportScope scope, CancellationToken cancellationToken) => Source;
    }

    [Theory]
    [InlineData(22, "vertical")]
    [InlineData(24, "horizontal")]
    public void BoxStrokeCannotPaintOutsideThePhysicalPage(double thickness, string dimension) {
        var prepared = CreateReport(includeEnd: true, thickness).Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions());

        var error = Assert.Throws<ReportException>(() => prepared.Run());

        Assert.Equal("REPORT_DRAWING_BOUNDS", error.Code);
        Assert.Contains(dimension, error.Message);
    }

    private static ReportDefinition CreateReport(bool includeEnd, double thickness = 0.75, double endHeight = 8,
        double endOffset = 3) {
        var bands = new ReportPageBands([Band(0, 8, 1), Band(0, 6)], [Band(0, 6)], [Band(0, 6)]);
        var body = new List<ReportItem> { Band(0, 45), Band(45, 45), Band(90, 45) };
        if (includeEnd) body.Add(Band(135, endHeight, 2));
        var section = new ReportSection(80, 80, 5, 5, 5, 5, includeEnd ? 135 + endHeight : 135, body, bands,
            SpanningBoxes: [new ReportSpanningBox(1, 2, 6, 60, 5, endOffset, thickness)]);
        return new ReportDefinition("Anchored drawings", [], [section], CultureInfo.InvariantCulture);
    }

    private static ReportPositionedBandItem Band(double top, double height, int? anchor = null) =>
        new(new ReportRectangle(0, top, 70, height), [], anchorId: anchor);

    private static void AssertEdges(ReportPage page, ReportRectangle[] expected) {
        var strokes = page.Items.OfType<PlacedReportRule>().ToArray();
        Assert.Equal(expected, strokes.Select(stroke => stroke.Rectangle));
        Assert.All(strokes, stroke => Assert.Equal(0.75, stroke.Thickness));
    }
}
