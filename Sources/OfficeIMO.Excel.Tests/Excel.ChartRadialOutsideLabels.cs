using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

public sealed class ExcelChartRadialOutsideLabelsTests {
    [Fact]
    public void DifferingSeriesLabelContentsRejectOneSharedDoughnutLayout() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Inner", new[] { 3d, 4d }),
                new OfficeSeries("Outer", new[] { 4d, 3d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var document = LoadWithEditedChart(created, space => {
            C.PieChartSeries[] series = space.Descendants<C.DoughnutChart>().Single().Elements<C.PieChartSeries>().ToArray();
            series[0].AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            series[1].AddChild(new C.DataLabels(new C.ShowCategoryName { Val = true }), true);
        });
        ExcelChart chart = document["Results"].Charts.Single();

        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void OuterRingOnlyLabelsKeepTheirSeriesSelectionAndLeaders() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Inner", new[] { 3d, 2d }),
                new OfficeSeries("Outer", new[] { 4d, 1d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var document = LoadWithEditedChart(created, space =>
            space.Descendants<C.DoughnutChart>().Single().Elements<C.PieChartSeries>().Last().AddChild(new C.DataLabels(
                new C.DataLabelPosition { Val = C.DataLabelPositionValues.OutsideEnd },
                new C.ShowCategoryName { Val = true },
                new C.ShowLeaderLines { Val = true }), true));
        ExcelChart chart = document["Results"].Charts.Single();

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(new[] { 1 }, snapshot.Layout!.DataLabelSeriesIndexes);
        Assert.True(snapshot.Layout.ShowDataLabelLeaderLines);
        Assert.NotEmpty(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);
    }

    [Theory]
    [InlineData(false)] // Hiding the values keeps the percentages of the chart.
    [InlineData(true)]
    public void RingsTakeEachLabelSettingTheyDoNotStoreFromTheChart(bool deleted) {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Inner", new[] { 3d, 2d }),
                new OfficeSeries("Outer", new[] { 4d, 1d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var document = LoadWithEditedChart(created, space => {
            C.DoughnutChart chart = space.Descendants<C.DoughnutChart>().Single();
            chart.RemoveAllChildren<C.DataLabels>();
            chart.AddChild(new C.DataLabels(new C.ShowPercent { Val = true }), true);
            chart.Elements<C.PieChartSeries>().First().AddChild(deleted
                ? new C.DataLabels(new C.Delete { Val = true })
                : new C.DataLabels(new C.ShowValue { Val = false }), true);
        });

        Assert.True(document["Results"].Charts.Single().TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.True(snapshot.Layout!.ShowDataLabelPercentages);
        Assert.Equal(deleted ? new[] { 1 } : null, snapshot.Layout.DataLabelSeriesIndexes);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void NativeOutsideLabelsRetainLeaderLineSettingInImageSnapshot(bool showLeaderLines) {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B", "C" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d, 5d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var document = LoadWithEditedChart(created, space => {
            var labels = new C.DataLabels();
            labels.AddChild(new C.DataLabelPosition { Val = C.DataLabelPositionValues.OutsideEnd }, true);
            labels.AddChild(new C.ShowCategoryName { Val = true }, true);
            labels.AddChild(new C.ShowLeaderLines { Val = showLeaderLines }, true);
            space.Descendants<C.DoughnutChart>().Single().AddChild(labels, true);
        });
        ExcelChart chart = document["Results"].Charts.Single();

        Assert.True(chart.TryGetSnapshot(out ExcelChartInfo snapshot));
        Assert.Equal(OfficeChartDataLabelPosition.OutsideEnd, snapshot.Layout!.DataLabelPosition);
        Assert.Equal(showLeaderLines, snapshot.Layout.ShowDataLabelLeaderLines);
        Assert.NotEmpty(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png }).Bytes);
    }

    [Fact]
    public void EmptyLeaderLinesContainerDoesNotReportMissingRenderedLines() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Status", new[] { 3d, 4d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        static C.DataLabels AddLeaderLabels(C.ChartSpace space) {
            C.DataLabels labels = space.Descendants<C.PieChart>().Single().GetFirstChild<C.DataLabels>()!;
            labels.AddChild(new C.DataLabelPosition { Val = C.DataLabelPositionValues.OutsideEnd }, true);
            labels.AddChild(new C.ShowCategoryName { Val = true }, true);
            labels.AddChild(new C.ShowLeaderLines { Val = true }, true);
            labels.AddChild(new C.LeaderLines(), true);
            return labels;
        }

        using (var document = LoadWithEditedChart(created, space => AddLeaderLabels(space))) {
            var result = document["Results"].Charts.Single().ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });
            Assert.NotEmpty(result.Bytes);
            Assert.DoesNotContain(result.Diagnostics, item =>
                item.Code == ExcelImageExportDiagnosticCodes.ChartDataLabelLeaderLinesUnsupported);
        }

        using (var document = LoadWithEditedChart(created, space =>
            AddLeaderLabels(space).GetFirstChild<C.ShowLeaderLines>()!.Val = null)) {
            ExcelChart chart = document["Results"].Charts.Single();
            Assert.True(chart.TryGetSnapshot(out ExcelChartInfo inheritedSnapshot));
            Assert.True(inheritedSnapshot.Layout!.ShowDataLabelLeaderLines);
            var result = chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });
            Assert.DoesNotContain(result.Diagnostics, item =>
                item.Code == ExcelImageExportDiagnosticCodes.ChartDataLabelLeaderLinesUnsupported);
        }

        using (var document = LoadWithEditedChart(created, space => {
            C.DataLabels labels = AddLeaderLabels(space);
            labels.GetFirstChild<C.ShowLeaderLines>()!.Val = null;
            labels.GetFirstChild<C.LeaderLines>()!.AddChild(new C.ChartShapeProperties(new A.Outline()), true);
        })) {
            var result = document["Results"].Charts.Single().ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Png });
            Assert.Contains(result.Diagnostics, item =>
                item.Code == ExcelImageExportDiagnosticCodes.ChartDataLabelLeaderLinesUnsupported);
        }
    }

    [Fact]
    public void ConflictingSeriesLeaderLineSettingsRejectImageSnapshot() {
        using var created = ExcelDocument.Create();
        created.AddSheet("Results").AddChart(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Inner", new[] { 3d, 4d }),
                new OfficeSeries("Outer", new[] { 4d, 3d })
            }), new OfficeIMO.Excel.ExcelChartOptions { Row = 1, Column = 1 });
        using var document = LoadWithEditedChart(created, space => {
            C.PieChartSeries[] series = space.Descendants<C.DoughnutChart>().Single().Elements<C.PieChartSeries>().ToArray();
            for (int index = 0; index < series.Length; index++) {
                var labels = new C.DataLabels();
                labels.AddChild(new C.ShowCategoryName { Val = true }, true);
                labels.AddChild(new C.ShowLeaderLines { Val = index == 0 }, true);
                series[index].AddChild(labels, true);
            }
        });
        ExcelChart chart = document["Results"].Charts.Single();
        Assert.False(chart.TryGetSnapshot(out _));
    }

    private static ExcelDocument LoadWithEditedChart(ExcelDocument created, Action<C.ChartSpace> edit) =>
        SdkPackageSnapshot.EditAndLoad(created, package => edit(package.WorkbookPart!.WorksheetParts
            .Single(part => part.DrawingsPart != null).DrawingsPart!.ChartParts.Single().ChartSpace!));
}
