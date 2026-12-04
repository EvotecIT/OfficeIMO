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
    public void BoxWithoutItsAnchoredFooterFailsBeforeExport() {
        var prepared = CreateReport(includeEnd: false).Compile(ReportOutputs.Pdf).Prepare(new ReportRunOptions());

        var error = Assert.Throws<ReportException>(() => prepared.Run());

        Assert.Equal("REPORT_DRAWING_BOUNDS", error.Code);
        Assert.Contains("anchor", error.Message);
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

    private static ReportDefinition CreateReport(bool includeEnd, double thickness = 0.75) {
        var bands = new ReportPageBands([Band(0, 8, 1), Band(0, 6)], [Band(0, 6)], [Band(0, 6)]);
        var body = new List<ReportItem> { Band(0, 45), Band(45, 45), Band(90, 45) };
        if (includeEnd) body.Add(Band(135, 8, 2));
        var section = new ReportSection(80, 80, 5, 5, 5, 5, includeEnd ? 143 : 135, body, bands,
            SpanningBoxes: [new ReportSpanningBox(1, 2, 6, 60, 5, 3, thickness)]);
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
