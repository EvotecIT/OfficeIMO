using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartProjectionReviewClosureTests {
    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void Snapshot_RejectsUnsupportedSeriesAndPointColourTransforms(bool bubble, bool point) {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            bubble ? OfficeSeries.CreateBubble("Values", new[] { 1D, 2D }, new[] { 3D, 4D }, new[] { 5D, 6D }) :
                new OfficeSeries("Values", new[] { 3D, 4D })
        });
        var chart = document.AddChart(bubble ? OfficeChartType.Bubble : OfficeChartType.ColumnClustered,data);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<OpenXmlCompositeElement>()
                .First(item => item.LocalName == "ser");
            var color = new A.RgbColorModelHex { Val = "123456" };
            color.Append(new A.Gamma());
            var shape = new C.ChartShapeProperties(new A.SolidFill(color));
            if (point) series.AddChild(new C.DataPoint(new C.Index { Val = 0U }, shape), true);
            else {
                series.GetFirstChild<C.ChartShapeProperties>()?.Remove();
                series.AddChild(shape, true);
            }
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void Snapshot_RejectsNondefaultScatterAxisSides(bool xAxis) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Scatter,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Values", new[] { 3D, 4D }) { XValues = new[] { 1D, 2D } }
            }));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, space => {
            var axes = space.Descendants<C.ValueAxis>().ToArray();
            axes[xAxis ? 0 : 1].AxisPosition!.Val = xAxis ? C.AxisPositionValues.Top : C.AxisPositionValues.Right;
        });
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Fact]
    public void Snapshot_PreservesIndependentSecondaryTickSettings() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.ColumnClustered,            new OfficeChartData(new[] { "A", "B" }, new[] {
                new OfficeSeries("Primary", new[] { 3D, 4D }),
                new OfficeSeries("Secondary", new[] { 5D, 6D }) {
                    ShowMarkers = true,
                    ChartType = OfficeChartType.Line,
                    AxisGroup = OfficeChartAxisGroup.Secondary
                }
            }));
        static C.ValueAxis Secondary(C.ChartSpace space) => space.Descendants<C.ValueAxis>()
            .Single(axis => axis.AxisPosition!.Val!.Value == C.AxisPositionValues.Right);
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, space =>
            Secondary(space).GetFirstChild<C.MajorTickMark>()!.Val = C.TickMarkValues.Inside);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot majorSnapshot));
        Assert.Equal(OfficeChartAxisTickMark.Inside, majorSnapshot.Layout.SecondaryValueAxis!.MajorTickMark);
        WordChartXml.Edit(document, chart, space => {
            var secondary = Secondary(space);
            secondary.GetFirstChild<C.MajorTickMark>()!.Val = C.TickMarkValues.Outside;
            secondary.GetFirstChild<C.MinorTickMark>()!.Val = C.TickMarkValues.Inside;
        });
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot minorSnapshot));
        Assert.Equal(OfficeChartAxisTickMark.Outside, minorSnapshot.Layout.SecondaryValueAxis!.MajorTickMark);
        Assert.Equal(OfficeChartAxisTickMark.Inside, minorSnapshot.Layout.SecondaryValueAxis.MinorTickMark);
    }

    [Fact]
    public void Snapshot_RejectsOverlaidAxisTitle() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3D, 4D }) }));
        chart.CategoryAxisTitle("Categories");
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, space =>
            space.Descendants<C.CategoryAxis>().Single().GetFirstChild<C.Title>()!
                .AddChild(new C.Overlay { Val = true }, true));
        Assert.False(chart.TryGetOfficeSnapshot(out _));
    }

    [Theory]
    [InlineData("chart")]
    [InlineData("plot")]
    [InlineData("axis")]
    [InlineData("grid")]
    public void Snapshot_DrawsSurfaceOutlinesWithLineJoins(string surface) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 3D, 4D }) }));
        Assert.True(chart.TryGetOfficeSnapshot(out _));
        WordChartXml.Edit(document, chart, native => {
            OpenXmlCompositeElement owner = surface switch {
                "chart" => native,
                "plot" => native.GetFirstChild<C.Chart>()!.PlotArea!,
                "axis" => native.Descendants<C.ValueAxis>().Single(),
                _ => native.Descendants<C.ValueAxis>().Single().GetFirstChild<C.MajorGridlines>()!
            };
            var outline = new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "123456" }), new A.Round());
            if (surface is "chart" or "plot") owner.AddChild(new C.ShapeProperties(outline), true);
            else owner.AddChild(new C.ChartShapeProperties(outline), true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out _));
    }
}
