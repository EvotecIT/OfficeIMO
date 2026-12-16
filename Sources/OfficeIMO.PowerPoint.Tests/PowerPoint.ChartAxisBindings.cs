using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using DocumentFormat.OpenXml.Packaging;

namespace OfficeIMO.Tests;

public sealed class PowerPointChartAxisBindingsTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    [InlineData(true, true)]
    public void CategoryGroups_FollowLayerReferencesWhenPrimaryAxisMovesOrXmlOrderChanges(bool top, bool reverseAxes) {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Columns", new[] { 1d, 2d }) {
                ShowMarkers = false,
                ChartType = OfficeChartType.ColumnClustered
            },
            new OfficeSeries("Line", new[] { 3d, 4d }) {
                ShowMarkers = false,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } });
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            C.ValueAxis[] values = plot.Elements<C.ValueAxis>().ToArray();
            Assert.Equal(2, values.Length);
            values[0].AxisPosition!.Val = top ? C.AxisPositionValues.Top : C.AxisPositionValues.Right;
            values[0].Scaling!.AddChild(new C.MaxAxisValue { Val = 100 }, true);
            values[1].AxisPosition!.Val = C.AxisPositionValues.Right;
            values[1].Scaling!.AddChild(new C.MaxAxisValue { Val = 200 }, true);
            if (reverseAxes) {
                values[1].Remove(); plot.InsertBefore(values[1], values[0]);
                C.CategoryAxis[] categories = plot.Elements<C.CategoryAxis>().ToArray();
                categories[1].Remove(); plot.InsertBefore(categories[1], categories[0]);
            }
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(OfficeChartAxisGroup.Primary, snapshot.Data.Series[0].AxisGroup);
        Assert.Equal(OfficeChartAxisGroup.Secondary, snapshot.Data.Series[1].AxisGroup);
        chart.UpdateData(snapshot.Data);
        var plot = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        uint primaryId = plot.GetFirstChild<C.BarChart>()!.Elements<C.AxisId>().Last().Val!.Value;
        uint secondaryId = plot.GetFirstChild<C.LineChart>()!.Elements<C.AxisId>().Last().Val!.Value;
        Assert.Equal(100d, plot.Elements<C.ValueAxis>().Single(axis => axis.AxisId!.Val!.Value == primaryId)
            .Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val!.Value);
        Assert.Equal(200d, plot.Elements<C.ValueAxis>().Single(axis => axis.AxisId!.Val!.Value == secondaryId)
            .Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val!.Value);
        Assert.Empty(document.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MixedSnapshot_RepositionedSoleValueAxisRemainsPrimaryAndCanUpdate(bool top) {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Columns", new[] { 1d, 2d }) { ShowMarkers = true, ChartType = OfficeChartType.ColumnClustered },
            new OfficeSeries("Line", new[] { 3d, 4d }) { ShowMarkers = true, ChartType = OfficeChartType.Line } });
        var chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            plot.GetFirstChild<C.ValueAxis>()!.AxisPosition!.Val = top ? C.AxisPositionValues.Top : C.AxisPositionValues.Right;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.All(snapshot.Data.Series, series => Assert.Equal(OfficeChartAxisGroup.Primary, series.AxisGroup));
        chart.UpdateData(snapshot.Data);
        Assert.Empty(document.ValidateWithSchema());
    }

    [Fact]
    public void CategoryUpdate_ReversedReferencesPreserveAxisScaleAndPosition() {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) });
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var layer = plot.GetFirstChild<C.LineChart>()!;
            var ids = layer.Elements<C.AxisId>().ToArray();
            uint first = ids[0].Val!.Value; ids[0].Val = ids[1].Val; ids[1].Val = first;
            plot.GetFirstChild<C.ValueAxis>()!.Scaling!.AddChild(new C.MaxAxisValue { Val = 123 }, true);
            plot.GetFirstChild<C.ValueAxis>()!.AxisPosition!.Val = C.AxisPositionValues.Right;
        });
        Assert.Empty(document.ValidateWithSchema());
        chart.UpdateData(data);
        var value = PowerPointPackageFixture.ReadChartSpace(chart).Descendants<C.ValueAxis>().Single();
        Assert.Equal(123d, value.Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val!.Value);
        Assert.Equal(C.AxisPositionValues.Right, value.AxisPosition!.Val!.Value);
        Assert.Empty(document.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ScatterUpdates_RejectConflictingLayerAxesBeforeNativeOrWorkbookMutation(bool shared) {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } }, new OfficeSeries("Second", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } } });
        var chart = document.AddSlide().AddChart(OfficeChartType.Scatter, data);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var first = plot.GetFirstChild<C.ScatterChart>()!;
            var second = (C.ScatterChart)first.CloneNode(true);
            first.Elements<C.ScatterChartSeries>().Last().Remove(); second.Elements<C.ScatterChartSeries>().First().Remove();
            var horizontal = (C.ValueAxis)plot.Elements<C.ValueAxis>().First().CloneNode(true);
            var vertical = (C.ValueAxis)plot.Elements<C.ValueAxis>().Last().CloneNode(true);
            horizontal.AxisId!.Val = 400001; horizontal.CrossingAxis!.Val = 400002;
            vertical.AxisId!.Val = 400002; vertical.CrossingAxis!.Val = 400001;
            second.Elements<C.AxisId>().First().Val = 400001; second.Elements<C.AxisId>().Last().Val = 400002;
            plot.InsertAfter(second, first); plot.Append(horizontal, vertical);
        });
        Assert.Empty(document.ValidateWithSchema());
        string before = PowerPointPackageFixture.ReadChartSpace(chart).OuterXml;
        byte[] Workbook() {
            using var package = PowerPointPackageFixture.Open(document);
            var part = package.PresentationPart!.SlideParts.Single().ChartParts.Single();
            using var input = part.GetPartsOfType<EmbeddedPackagePart>().Single().GetStream();
            using var output = new MemoryStream();
            input.CopyTo(output);
            return output.ToArray();
        }
        byte[] workbookBefore = Workbook();
        Assert.Throws<NotSupportedException>(() => {
            if (shared) chart.UpdateData(data);
            else chart.UpdateData(new PowerPointScatterChartData(data.Series.Select(series => new PowerPointScatterChartSeries(series.Name, series.XValues!, series.Values))));
        });
        Assert.Equal(before, PowerPointPackageFixture.ReadChartSpace(chart).OuterXml);
        Assert.Equal(workbookBefore, Workbook());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ScatterUpdates_ReserveASeriesForEachRemainingLayer(bool shared) {
        using var document = PowerPointDocument.Create();
        var original = new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("First", new[] { 1d, 2d }) { XValues = new[] { 1d, 2d } },
            new OfficeSeries("Second", new[] { 3d, 4d }) { XValues = new[] { 1d, 2d } },
            new OfficeSeries("Third", new[] { 5d, 6d }) { XValues = new[] { 1d, 2d } } });
        var chart = document.AddSlide().AddChart(OfficeChartType.Scatter, original);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            C.ScatterChart first = plot.GetFirstChild<C.ScatterChart>()!;
            C.ScatterChart second = (C.ScatterChart)first.CloneNode(true);
            foreach (C.ScatterChartSeries series in second.Elements<C.ScatterChartSeries>().Take(2).ToArray()) series.Remove();
            first.Elements<C.ScatterChartSeries>().Last().Remove();
            plot.InsertAfter(second, first);
        });
        var replacement = new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("Updated first", new[] { 7d, 8d }) { XValues = new[] { 1d, 2d } },
            new OfficeSeries("Updated second", new[] { 9d, 10d }) { XValues = new[] { 1d, 2d } } });
        if (shared) chart.UpdateData(replacement);
        else chart.UpdateData(new PowerPointScatterChartData(replacement.Series.Select(series =>
            new PowerPointScatterChartSeries(series.Name, series.XValues!, series.Values))));

        var plot = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        C.ScatterChart[] layers = plot.Elements<C.ScatterChart>().ToArray();
        Assert.Equal(2, layers.Length);
        Assert.All(layers, layer => Assert.Single(layer.Elements<C.ScatterChartSeries>()));
        Assert.Empty(document.ValidateWithSchema());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void CategoryUpdate_PreservesLayerFormattingWithRepositionedPrimaryAxis(bool top) {
        using var document = PowerPointDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) });
        var chart = document.AddSlide().AddChart(OfficeChartType.Line, data);
        var position = top ? C.AxisPositionValues.Top : C.AxisPositionValues.Right;
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            plot.GetFirstChild<C.LineChart>()!.AddChild(new C.DataLabels(new C.ShowValue { Val = true }), true);
            plot.GetFirstChild<C.ValueAxis>()!.AxisPosition!.Val = position;
        });
        chart.UpdateData(data);
        var plot = PowerPointPackageFixture.ReadChartSpace(chart).GetFirstChild<C.Chart>()!.PlotArea!;
        Assert.True(plot.GetFirstChild<C.LineChart>()!.GetFirstChild<C.DataLabels>()?.GetFirstChild<C.ShowValue>()?.Val?.Value);
        Assert.Equal(position, plot.GetFirstChild<C.ValueAxis>()!.AxisPosition!.Val!.Value);
        Assert.Empty(document.ValidateWithSchema());
    }
}
