using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;
using OfficeIMO.TestSupport.OpenXml;

namespace OfficeIMO.Tests;

public sealed class WordChartSeriesAppearanceReadbackTests {
    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Radar)]
    [InlineData(OfficeChartType.Scatter)]
    public void Snapshot_RejectsPictureMarkersInsteadOfDrawingCircles(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(kind,new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null
            } }));
        WordChartXml.Edit(document, chart, space => {
            var marker = space.Descendants<C.Marker>().Single();
            marker.Symbol!.Val = C.MarkerStyleValues.Picture;
        });
        Assert.False(chart.TryGetSnapshot(out _));
    }

    [Fact]
    public void Snapshot_UsesThePointOverrideBoundForStaleAndDuplicateRecords() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Pie,new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 1d }) }));
        WordChartXml.Edit(document, chart, space => {
            var series = space.Descendants<C.PieChartSeries>().Single();
            for (int index = 0; index < 10001; index++) series.InsertBefore(new C.DataPoint(new C.Index { Val = 99 }), series.GetFirstChild<C.Values>());
            series.InsertBefore(new C.DataPoint(new C.Index { Val = 0 }, new C.ChartShapeProperties(new A.SolidFill(new A.RgbColorModelHex { Val = "FF0000" }))), series.GetFirstChild<C.Values>());
        });
        Assert.Equal(10002, WordChartXml.Read(chart).Descendants<C.PieChartSeries>().Single().Elements<C.DataPoint>().Count());
        Assert.True(chart.TryGetSnapshot(out var snapshot));
        Assert.Equal(OfficeColor.Parse("#FF0000"), snapshot.Data.Series.Single().ToOfficeSeries().PointColors!.Single());
    }

    [Theory]
    [InlineData(0, false)]
    [InlineData(1, true)]
    [InlineData(2, false)]
    public void Snapshot_InheritsRadarMarkerVisibilityFromItsNativeStyle(int style, bool visible) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Radar,new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) }));
        WordChartXml.Edit(document, chart, space => {
            var layer = space.Descendants<C.RadarChart>().Single();
            layer.RadarStyle!.Val = style == 0 ? C.RadarStyleValues.Standard : style == 1 ? C.RadarStyleValues.Marker : C.RadarStyleValues.Filled;
            layer.Elements<C.RadarChartSeries>().Single().GetFirstChild<C.Marker>()!.Remove();
        });
        Assert.True(chart.TryGetSnapshot(out var snapshot));
        Assert.Equal(visible, snapshot.Data.Series.Single().ToOfficeSeries().ShowMarkers);
    }
    [Theory]
    [InlineData(OfficeChartType.Line, 0)]
    [InlineData(OfficeChartType.Line, 1)]
    [InlineData(OfficeChartType.Line, 2)]
    [InlineData(OfficeChartType.Radar, 0)]
    [InlineData(OfficeChartType.Radar, 1)]
    [InlineData(OfficeChartType.Radar, 2)]
    [InlineData(OfficeChartType.Scatter, 0)]
    [InlineData(OfficeChartType.Scatter, 1)]
    [InlineData(OfficeChartType.Scatter, 2)]
    [InlineData(OfficeChartType.Scatter, 3)]
    public void Snapshot_SeparatesMarkerFillFromInheritedLineColour(OfficeChartType kind, int appearance) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(kind,new OfficeChartData(new[] { "1", "2" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 2d }) {
                XValues = kind == OfficeChartType.Scatter ? new[] { 1d, 2d } : null,
                Color = OfficeColor.Parse("#224466"),
                ShowMarkers = true,
                ConnectLine = appearance != 2
            } }));
        WordChartXml.Edit(document, chart, space => {
            var native = space.Descendants<C.Marker>().Single();
            var properties = native.Parent!.GetFirstChild<C.ChartShapeProperties>()!;
            if (appearance != 3) properties.GetFirstChild<A.Outline>()!.GetFirstChild<A.SolidFill>()?.Remove();
            native.ChartShapeProperties!.GetFirstChild<A.SolidFill>()!.RgbColorModelHex!.Val = "00FF00";
            if (appearance == 1) native.Symbol!.Val = C.MarkerStyleValues.None;
            if (appearance == 3) ((C.ScatterChart)native.Parent!.Parent!).ScatterStyle!.Val = C.ScatterStyleValues.Marker;
        });
        Assert.True(chart.TryGetSnapshot(out var snapshot));
        var series = snapshot.Data.Series.Single().ToOfficeSeries();
        Assert.Equal(appearance != 1, series.ShowMarkers);
        if (appearance >= 2) Assert.Equal(OfficeColor.Parse("#00FF00"), series.Color);
        else if (appearance == 0) Assert.All(series.PointColors!, color => Assert.Equal(OfficeColor.Parse("#00FF00"), color));
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(false, true)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public void Snapshot_QualifiesEffectiveGroupSmoothingWithSeriesOverride(bool overrideWithStraightLine, bool explicitGroupValue) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Line", new[] { 1d, 2d }) }));
        WordChartXml.Edit(document, chart, space => {
            var layer = space.Descendants<C.LineChart>().Single();
            layer.AddChild(explicitGroupValue ? new C.Smooth { Val = true } : new C.Smooth(), true);
            var series = layer.Elements<C.LineChartSeries>().Single();
            series.GetFirstChild<C.Smooth>()?.Remove();
            if (overrideWithStraightLine) series.AddChild(new C.Smooth { Val = false }, true);
        });
        Assert.True(chart.TryGetOfficeSnapshot(out var snapshot));
        Assert.Equal(!overrideWithStraightLine, snapshot.Data.Series.Single().LineDetails?.Smooth == true);
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_InheritsNativeGroupMarkerAndConnectionVisibility(bool scatter) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(scatter ? OfficeChartType.Scatter : OfficeChartType.Line,            new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) { XValues = scatter ? new[] { 1d, 2d } : null } }));
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            if (scatter) {
                var layer = plot.GetFirstChild<C.ScatterChart>()!;
                layer.ScatterStyle!.Val = C.ScatterStyleValues.Marker;
                layer.Elements<C.ScatterChartSeries>().Single().GetFirstChild<C.Marker>()?.Remove();
            } else {
                var layer = plot.GetFirstChild<C.LineChart>()!;
                layer.AddChild(new C.ShowMarker { Val = false }, true);
                layer.Elements<C.LineChartSeries>().Single().GetFirstChild<C.Marker>()?.Remove();
            }
        });
        using var bytes = new MemoryStream(); document.Save(bytes); bytes.Position = 0;
        using var reopened = WordDocument.Load(bytes);
        Assert.True(reopened.Charts.Single().TryGetSnapshot(out var snapshot));
        var series = snapshot.Data.Series.Single().ToOfficeSeries();
        // Office draws automatic markers on a line series without its own c:marker, whatever the group flag says.
        Assert.True(series.ShowMarkers);
        Assert.Equal(!scatter, series.ConnectLine);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void Snapshot_RejectsUnqualifiedAppearanceAndAllowsAnExplicitStyleReplacement() {
        using var document = WordDocument.Create();
        var data = new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) {
            Color = OfficeColor.Parse("#224466"),
            ShowMarkers = true,
            MarkerSize = global::OfficeIMO.OfficeLength.Points(9),
            StrokeWidth = global::OfficeIMO.OfficeLength.Points(2)
        } });
        var chart = document.AddChart(OfficeChartType.Line,data);
        WordChartXml.Edit(document, chart, space => {
            var native = space.Descendants<C.LineChartSeries>().Single();
            var markerProperties = native.GetFirstChild<C.Marker>()!.ChartShapeProperties!;
            markerProperties.RemoveAllChildren<A.SolidFill>();
            markerProperties.InsertAt(new A.GradientFill(new A.GradientStopList(
                new A.GradientStop(new A.RgbColorModelHex { Val = "112233" }) { Position = 0 },
                new A.GradientStop(new A.RgbColorModelHex { Val = "445566" }) { Position = 100000 }),
                new A.LinearGradientFill { Angle = 0, Scaled = false }), 0);
        });
        Assert.False(chart.TryGetSnapshot(out _));
        chart.UpdateData(data);
        Assert.True(chart.TryGetSnapshot(out _));
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void Snapshot_RejectsAggregateSparseCacheBudgetBeforeProjection(bool scatter) {
        using var document = WordDocument.Create();
        var chart = document.AddChart(scatter ? OfficeChartType.Scatter : OfficeChartType.Line,            new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("Values", new[] { 1d, 2d }) { XValues = scatter ? new[] { 1d, 2d } : null } }));
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var layer = (DocumentFormat.OpenXml.OpenXmlCompositeElement)plot.ChildElements.First(element => element.LocalName.EndsWith("Chart"));
            var original = (DocumentFormat.OpenXml.OpenXmlCompositeElement)layer.ChildElements.First(element => element.LocalName == "ser");
            foreach (var count in original.Descendants<C.PointCount>()) count.Val = 10000;
            for (uint index = 1; index < 10; index++) {
                var copy = (DocumentFormat.OpenXml.OpenXmlCompositeElement)original.CloneNode(true);
                copy.GetFirstChild<C.Index>()!.Val = index; copy.GetFirstChild<C.Order>()!.Val = index;
                layer.InsertAfter(copy, original);
            }
        });
        Assert.True(chart.TryGetSnapshot(out var atLimit));
        Assert.Equal(10, atLimit.Data.Series.Count);
        WordChartXml.Edit(document, chart, space => {
            var plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            var layer = (DocumentFormat.OpenXml.OpenXmlCompositeElement)plot.ChildElements.First(element => element.LocalName.EndsWith("Chart"));
            var original = (DocumentFormat.OpenXml.OpenXmlCompositeElement)layer.ChildElements.First(element => element.LocalName == "ser");
            var excess = (DocumentFormat.OpenXml.OpenXmlCompositeElement)original.CloneNode(true);
            excess.GetFirstChild<C.Index>()!.Val = 10; excess.GetFirstChild<C.Order>()!.Val = 10;
            layer.InsertAfter(excess, original);
        });
        Assert.False(chart.TryGetSnapshot(out _));
        Assert.Empty(document.ValidateDocument());
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Scatter)]
    public void Snapshot_RetainsNativeLineAndMarkerAppearanceAcrossSaveReopen(OfficeChartType kind) {
        using var document = WordDocument.Create();
        var expected = new OfficeSeries("Styled", new[] { 1d, 2d }) {
            XValues = new[] { 1d, 2d },
            Color = OfficeColor.Parse("#224466"),
            ShowMarkers = true,
            ConnectLine = false,
            MarkerSize = global::OfficeIMO.OfficeLength.Points(9),
            MarkerShape = OfficeChartMarkerShape.Diamond,
            MarkerOutlineColor = OfficeColor.Parse("#FF0000"),
            MarkerOutlineWidth = global::OfficeIMO.OfficeLength.Points(2),
            StrokeWidth = global::OfficeIMO.OfficeLength.Points(3),
            StrokeDashStyle = OfficeStrokeDashStyle.Dash
        };
        var chart = document.AddChart(kind,new OfficeChartData(new[] { "1", "2" }, new[] { expected }));
        using var bytes = new MemoryStream(); document.Save(bytes); bytes.Position = 0;
        using var reopened = WordDocument.Load(bytes);
        Assert.True(reopened.Charts.Single().TryGetSnapshot(out var snapshot));
        var series = snapshot.Data.Series.Single().ToOfficeSeries();
        Assert.False(series.ConnectLine);
        Assert.Equal(9, series.MarkerSize?.ToPoints());
        Assert.Equal(OfficeChartMarkerShape.Diamond, series.MarkerShape);
        Assert.Equal(expected.MarkerOutlineColor, series.MarkerOutlineColor);
        Assert.Equal(2d, series.MarkerOutlineWidth?.ToPoints());
        Assert.Equal(3d, series.StrokeWidth?.ToPoints());
        Assert.Equal(OfficeStrokeDashStyle.Dash, series.StrokeDashStyle);
        Assert.Equal(expected.Color, series.Color);
        Assert.Empty(reopened.ValidateDocument());
    }

    [Fact]
    public void Snapshot_RejectsAnUnqualifiedNativeDashInsteadOfFlatteningItsAppearance() {
        using var document = WordDocument.Create();
        var chart = document.AddChart(OfficeChartType.Line,new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Status", new[] { 1d, 2d }) {
                ShowMarkers = true,
                StrokeWidth = global::OfficeIMO.OfficeLength.Points(2)
            } }));
        WordChartXml.Edit(document, chart, space => space.Descendants<C.LineChartSeries>().Single().ChartShapeProperties!
            .GetFirstChild<A.Outline>()!.AddChild(new A.PresetDash { Val = A.PresetLineDashValues.LargeDash }, true));
        Assert.False(chart.TryGetSnapshot(out _));
        Assert.Empty(document.ValidateDocument());
    }
}
