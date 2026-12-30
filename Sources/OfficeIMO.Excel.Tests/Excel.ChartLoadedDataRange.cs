using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class ExcelChartLoadedDataRangeTests {
    [Fact]
    public void LoadedChartReportsItsSavedDataRangeBeforeDataIsRead() {
        using var bytes = new MemoryStream();
        string expected;
        using (var book = ExcelDocument.Create()) {
            var chart = book.AddSheet("Report").AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "Q1", "Q2" },
                new[] { new OfficeSeries("Revenue", new[] { 12D, 18D }) }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
            expected = chart.DataRange!.DataRangeA1;
            book.Save(bytes);
        }

        bytes.Position = 0;
        using var loaded = ExcelDocument.Load(bytes);
        ExcelChart reloaded = Assert.Single(loaded.GetSheet("Report").Charts);
        Assert.Equal(expected, reloaded.DataRange?.DataRangeA1);
    }

    [Fact]
    public void ReopenedScatterChartWithItsOwnXValuesFindsAndFreesItsData() {
        OfficeChartData data = new(new[] { "A", "B" }, new[] {
            new OfficeSeries("One", new[] { 12D, 18D }) { XValues = new[] { 0.5D, 2.5D } },
            new OfficeSeries("Two", new[] { 7D, 9D }) { XValues = new[] { 1.5D, 3.5D } }
        });
        using ExcelDocument created = ExcelDocument.Create();
        string expected = created.AddSheet("Report").AddChart(OfficeChartType.Scatter, data, new ExcelChartOptions { Row = 1, Column = 1 }).DataRange!.DataRangeA1;

        using ExcelDocument loaded = ExcelDocument.Load(new MemoryStream(created.ToBytes()));
        ExcelSheet sheet = loaded.GetSheet("Report");
        ExcelChart chart = Assert.Single(sheet.Charts);
        Assert.Equal(expected, chart.DataRange?.DataRangeA1);
        Assert.Equal(expected, chart.GetSourceDataRange(10, 1000)?.DataRangeA1);
        // The X values stand in the chart, so its cells alone don't describe it.
        Assert.False(chart.HasCanonicalWorksheetReferences());

        chart.Remove();
        Assert.Equal(expected, sheet.AddChart(OfficeChartType.Scatter, data, new ExcelChartOptions { Row = 1, Column = 1 }).DataRange?.DataRangeA1);
    }
}
