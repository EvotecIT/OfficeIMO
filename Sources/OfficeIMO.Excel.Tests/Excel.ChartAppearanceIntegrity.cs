using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartAppearanceIntegrityTests {
    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void SharedAppearance_ExcelHidesAllRadialLegendEntries(OfficeChartType kind) {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(kind, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Status", new[] { 1d, 2d, 3d }) { ShowMarkers = true, ShowInLegend = false }
        }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        var part = document.SdkSnapshot().WorkbookPart!.WorksheetParts.Single(p => p.DrawingsPart != null).DrawingsPart!.ChartParts.Single();
        Assert.Equal(new uint[] { 0, 1, 2 }, part.ChartSpace.Descendants<C.LegendEntry>().Select(e => e.Index!.Val!.Value));
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void SharedAppearance_ExcelClampsAuthoredMarkerSizeAndPreflightsNativeBounds() {
        using ExcelDocument document = ExcelDocument.Create();
        var chart = document.AddSheet("Results").AddChart(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) {
            ShowMarkers = true,
            MarkerSize = global::OfficeIMO.OfficeLength.Points(1)
        } }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        var part = document.SdkSnapshot().WorkbookPart!.WorksheetParts.Single(p => p.DrawingsPart != null).DrawingsPart!.ChartParts.Single();
        Assert.Equal((byte)2, part.ChartSpace.Descendants<C.Size>().Single().Val!.Value);
        string before = part.ChartSpace.OuterXml;
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetSeriesLineColor(0, OfficeColor.Parse("FF0000"), OfficeLength.Points(2000)));
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetSeriesMarker(0, OfficeChartMarkerShape.Circle, size: OfficeLength.Points(1)));
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetSeriesMarker(0, OfficeChartMarkerShape.Circle, lineWidth: OfficeLength.Points(2000)));
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetDataPointStyle(0, 0, new OfficeChartPointStyle(outlineColor: OfficeColor.Parse("FF0000"), outlineWidth: OfficeLength.Points(2000))));
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.ValueAxisGridlines(showMajor: false, showMinor: true, lineWidth: OfficeLength.Points(2000)));
        Assert.Throws<ArgumentOutOfRangeException>(() => chart.SetSeriesTrendline(0, new OfficeChartTrendline(OfficeChartTrendlineType.Linear, width: OfficeLength.Points(2000))));
        Assert.Equal(before, ChartXml(document));
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void PointLabel_KeepsTheLookOfTheSeriesLabels() {
        using ExcelDocument document = ExcelDocument.Create();
        ExcelChart chart = document.AddSheet("Results").AddChart(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Status", new[] { 1d, 2d }) }), new ExcelChartOptions { Row = 1, Column = 1 });
        chart.SetSeriesDataLabels(0, new OfficeChartDataLabelTemplate { ShowValue = true, FillColor = OfficeColor.Parse("FFF2CC"), Italic = true, NumberFormat = "0.0" });
        chart.SetSeriesDataLabels(0, 1, new OfficeChartDataLabelTemplate { Bold = true });

        using var snapshot = SdkPackageSnapshot.Open(document);
        C.DataLabel label = snapshot.WorkbookPart.WorksheetParts.Single(p => p.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace.Descendants<C.DataLabel>().Single();
        Assert.Contains("FFF2CC", label.GetFirstChild<C.ChartShapeProperties>()!.OuterXml);
        Assert.Equal("0.0", label.GetFirstChild<C.NumberingFormat>()!.FormatCode!.Value);
        var font = label.Descendants<DocumentFormat.OpenXml.Drawing.DefaultRunProperties>().Single();
        Assert.True(font.Bold!.Value && font.Italic!.Value);
        Assert.Empty(document.ValidateDocument());
    }

    [Fact]
    public void ContourChart_LeavesTheValueAxisWithoutLabels() {
        using ExcelDocument document = ExcelDocument.Create();
        document.AddSheet("Results").AddChart(OfficeChartType.SurfaceContour, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Low", new[] { 1d, 2d }), new OfficeSeries("High", new[] { 3d, 4d }) }), new ExcelChartOptions { Row = 1, Column = 1 });
        Assert.Matches("<c:valAx>.*<c:tickLblPos val=\"none\" ?/>.*</c:valAx>", ChartXml(document));
    }

    private static string ChartXml(ExcelDocument document) {
        using var snapshot = SdkPackageSnapshot.Open(document);
        return snapshot.WorkbookPart.WorksheetParts.Single(p => p.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace.OuterXml;
    }
}
