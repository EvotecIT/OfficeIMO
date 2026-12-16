using DocumentFormat.OpenXml.Packaging;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartSeriesPlotOrderTests {
    // Excel and other producers number c:idx independently of plot order; a series index means the plotted position.
    [Fact]
    public void SeriesIndexSelectsThePlottedSeriesWhenNativeIndexesDisagree() {
        using var stream = new MemoryStream();
        using (ExcelDocument document = ExcelDocument.Create(stream)) {
            document.AddSheet("Data").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] { new OfficeSeries("First", new[] { 1d, 2d }), new OfficeSeries("Second", new[] { 3d, 4d }) }));
            document.Save();
        }

        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, true)) {
            C.BarChartSeries[] series = SingleChart(package).Descendants<C.BarChartSeries>().ToArray();
            series[0].Index!.Val = 5U;
            series[0].Order!.Val = 0U;
            series[1].Index!.Val = 0U;
            series[1].Order!.Val = 1U;
        }

        using (ExcelDocument document = ExcelDocument.Load(stream)) {
            document["Data"].Charts.Single().SetSeriesFillColor(0, OfficeColor.Parse("C00000"));
            document.Save();
        }

        using (SpreadsheetDocument package = SpreadsheetDocument.Open(stream, false)) {
            C.BarChartSeries[] series = SingleChart(package).Descendants<C.BarChartSeries>().ToArray();
            Assert.Equal("C00000", series[0].ChartShapeProperties?.GetFirstChild<A.SolidFill>()?.RgbColorModelHex?.Val?.Value);
            Assert.Null(series[1].ChartShapeProperties?.GetFirstChild<A.SolidFill>());
        }
    }

    private static C.ChartSpace SingleChart(SpreadsheetDocument package) =>
        package.WorkbookPart!.WorksheetParts.SelectMany(part => part.DrawingsPart?.ChartParts ?? Enumerable.Empty<ChartPart>())
            .Single().ChartSpace!;
}
