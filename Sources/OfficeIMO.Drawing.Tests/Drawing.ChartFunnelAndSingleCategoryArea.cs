using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartFunnelAndSingleCategoryAreaTests {
    private const double Width = 320;
    private const double Height = 240;

    [Fact]
    public void FunnelDrawsOneCenteredStagePerValueWithAreaProportionalWidths() {
        OfficeDrawing drawing = Render(OfficeChartType.Funnel, new[] { "Leads", "Qualified", "Won" },
            new OfficeSeries("Pipeline", new[] { 100d, 50d, 25d }));

        var stages = Stages(drawing);
        Assert.Equal(3, stages.Length);
        double center = Mid(stages[0]).X;
        for (int i = 0; i < stages.Length; i++) {
            Assert.Equal(center, Mid(stages[i]).X, 6);
            foreach (OfficePoint point in stages[i]) {
                Assert.InRange(point.X, 0, Width);
                Assert.InRange(point.Y, 0, Height);
            }
            if (i > 0) Assert.True(stages[i].Min(point => point.Y) >= stages[i - 1].Max(point => point.Y));
        }
        Assert.Equal(.5, MidWidth(stages[1]) / MidWidth(stages[0]), 6);
        Assert.Equal(.25, MidWidth(stages[2]) / MidWidth(stages[0]), 6);
    }

    [Fact]
    public void FunnelLeavesAZeroStageEmptyAndDrawsEverySeries() {
        var categories = new[] { "Leads", "Qualified", "Won" };
        OfficeDrawing drawing = Render(OfficeChartType.Funnel, categories, new OfficeSeries("Pipeline", new[] { 100d, 0d, 25d }));

        Assert.Equal(2, Stages(drawing).Length);
        // Several series are bars over each other, each as wide as its own largest value.
        OfficeChartPointPlacement[] bars = Place(OfficeChartType.Funnel, categories, new OfficeSeries("A", new[] { 1d, 2d, 4d }), new OfficeSeries("B", new[] { 40d, 20d, 10d }));
        Assert.Equal(6, bars.Length);
        OfficeChartPointPlacement Bar(string name, string stage) => bars.Single(bar => bar.Series == name && bar.Category == stage);
        Assert.Equal(Bar("A", "Won").Width, Bar("B", "Leads").Width, 6);
        Assert.Equal(Bar("A", "Leads").Y, Bar("B", "Leads").Y, 6);
        Assert.True(Bar("A", "Leads").Y < Bar("A", "Won").Y);
    }

    [Theory]
    [InlineData(OfficeChartType.Treemap)]
    [InlineData(OfficeChartType.Sunburst)]
    public void NestedNamesTakeTheColourOfTheirSeries(OfficeChartType kind) {
        OfficeColor red = OfficeColor.Parse("#C00000");
        OfficeDrawing drawing = Render(kind, new[] { "North", "South" }, new OfficeSeries("Sales", new[] { 2d, 1d }) { Color = red });

        Assert.True(drawing.Shapes.Count(shape => shape.Shape.FillColor == red) >= 2);
        Assert.DoesNotContain(drawing.Shapes, shape => shape.Shape.FillColor == OfficeChartDrawingRenderer.GetSeriesColor(1));
    }

    [Theory]
    [InlineData(false, false)] // on a white label box
    [InlineData(true, false)] // on a tile without a fill
    [InlineData(true, true)] // on a chart without a background
    public void NestedNamesStayReadableOnWhatLiesBelowThem(bool noFill, bool transparent) {
        var series = new OfficeSeries("Sales", new[] { 2d, 1d }) {
            Color = OfficeColor.Parse("#1F3864"), SeriesStyle = noFill ? new OfficeChartPointStyle(noFill: true) : null
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Treemap,
            new OfficeChartData(new[] { "North", "South" }, new[] { series })) {
            Style = new OfficeChartStyle { DataLabelFillColor = noFill ? null : OfficeColor.White, BackgroundColor = transparent ? OfficeColor.Transparent : OfficeColor.White },
            Layout = new OfficeChartLayout { ShowDataLabels = true, ShowDataLabelCategoryNames = true, ShowLegend = false }
        }, null, null);

        OfficeDrawingText label = drawing.Elements.OfType<OfficeDrawingText>().First(text => text.Text.Contains("North"));
        Assert.True(label.Color!.Value.R < 128, $"The label is drawn in {label.Color} on white.");
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void SingleCategoryAreaDrawsOnlyItsExplicitMarker(bool showMarkers) {
        var series = new OfficeSeries("Total", new[] { 5d }) {
            ShowMarkers = showMarkers,
            MarkerShape = OfficeChartMarkerShape.Circle
        };
        OfficeDrawing drawing = Render(OfficeChartType.Area, new[] { "Only" }, new OfficeChartLayout() { ShowLegend = false, ShowMarkers = true }, series);

        OfficeColor seriesColor = OfficeChartDrawingRenderer.GetSeriesColor(0);
        Assert.DoesNotContain(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Polygon && shape.Shape.FillColor == seriesColor);
        Assert.Equal(showMarkers ? 1 : 0, drawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse));
    }

    // The bins of the PowerPoint export in Documents/Charts/Office2016.
    [Theory]
    [InlineData(new[] { -9.5D, -4.25D, -1D, 0D, 0.5D, 2D, 2.75D, 3D, 7.125D, 12D }, "[-9.5, 0]", "(0, 9.5]", "(9.5, 19]")]
    [InlineData(new[] { 5D, 5D, 5D }, "[5, 10]")]
    public void HistogramCountsTheValuesOfAutomaticBins(double[] values, params string[] bins) {
        OfficeDrawing drawing = Render(OfficeChartType.Histogram, values.Select(_ => string.Empty).ToArray(), new OfficeSeries("Marks", values));

        Assert.Equal(bins, AllTexts(drawing).Where(text => text.EndsWith("]", StringComparison.Ordinal)));
    }

    [Theory]
    [InlineData(1E9D, 1E9D + 4.6D, 2.3D, false, 2)] // the largest value lies on the edge of the second bin
    [InlineData(1E9D, 1E9D + 4.6D, 2.3D, true, 2)]
    [InlineData(0D, 0.3D, 0.1D, false, 3)]
    [InlineData(1E10D, 1E10D + 1D, 1E-300D, false, 2000)] // drawn with wider bins
    [InlineData(-1E308D, 1E308D, 1D, false, 2000)]
    public void HistogramKeepsValuesOnTheEdgesOfItsBins(double low, double high, double width, bool leftClosed, int bins) {
        var calculation = new OfficeChartCalculation(OfficeChartType.Histogram) { Binning = new OfficeChartBinning(Width: width, LeftClosed: leftClosed) };
        var columns = new List<OfficeChartPointPlacement>();
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Histogram, new OfficeChartData(new[] { "", "" }, new[] { new OfficeSeries("Marks", new[] { low, high }) })) {
            Width = OfficeLength.Points(8000D), Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, BarGapWidthPercent = 0, PlotDetails = new OfficeChartPlotDetails { Calculation = calculation } }
        }, null, null, columns.Add);

        OfficeChartPointPlacement[] filled = columns.Where(column => column.Height > 2D).ToArray();
        Assert.Equal(2, filled.Length);
        Assert.Equal(bins, (int)Math.Round((filled[1].X + filled[1].Width - filled[0].X) / filled[0].Width));
    }

    [Theory]
    [InlineData(null, 1D)] // columns touch
    [InlineData(100, 2D)]
    public void HistogramTakesTheGapOfItsLayout(int? gap, double pitch) {
        var layout = gap is int percent ? new OfficeChartLayout { ShowLegend = false, BarGapWidthPercent = percent } : new OfficeChartLayout { ShowLegend = false };
        var stored = new OfficeChartSnapshot(OfficeChartType.Histogram, new OfficeChartData(Enumerable.Repeat("", 8).ToArray(), new[] { new OfficeSeries("Marks", new[] { 1D, 1D, 1D, 1D, 9D, 9D, 9D, 9D }) }));
        foreach (bool replaced in new[] { false, true }) {
            var columns = new List<OfficeChartPointPlacement>();
            OfficeChartSnapshot snapshot = stored with { Layout = replaced ? new OfficeChartLayout { BarGapWidthPercent = 0, PlotDetails = new OfficeChartPlotDetails { Calculation = new OfficeChartCalculation(OfficeChartType.Histogram) { Binning = new OfficeChartBinning() } } } : layout };
            OfficeChartDrawingRenderer.Render(snapshot, replaced ? new OfficeChartRenderOptions { Layout = layout } : null, null, columns.Add);

            Assert.Equal(pitch, (columns[1].X - columns[0].X) / columns[0].Width, 6);
        }
    }

    [Theory]
    [InlineData(OfficeChartType.Histogram)]
    [InlineData(OfficeChartType.Pareto)]
    [InlineData(OfficeChartType.Treemap)]
    [InlineData(OfficeChartType.Sunburst)]
    public void EverySeriesIsDrawn(OfficeChartType kind) {
        OfficeColor red = OfficeColor.Parse("#C00000");
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("One", new[] { 1D, 2D }), new OfficeSeries("Two", new[] { 100D, 200D }) { Color = red } })) {
            Layout = new OfficeChartLayout { ShowLegend = false }
        }, null, diagnostics);

        Assert.Empty(diagnostics);
        Assert.Contains(drawing.Shapes, shape => shape.Shape.FillColor == red);
    }

    [Fact]
    public void BoxesOnTickMarksStandOnTheirNames() {
        var boxes = new List<OfficeChartPointPlacement>();
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BoxWhisker, new OfficeChartData(new[] { "A", "A", "A", "B", "B", "B" }, new[] { new OfficeSeries("Marks", new[] { 1D, 2D, 3D, 4D, 5D, 6D }) })) {
            Width = OfficeLength.Points(400D), Height = OfficeLength.Points(300D), Layout = new OfficeChartLayout { ShowLegend = false, CategoryPointsOnTickMarks = true }
        }, null, null, boxes.Add);

        Assert.Equal(2, boxes.Count);
        Assert.InRange(boxes[1].X + boxes[1].Width / 2D, 200D, 400D); // at the right end of the plot
    }

    [Theory]
    [InlineData(null, 1D, false, "[1, 1]", "> 1")]
    [InlineData(3D, null, true, "< 3", "[3, 5.4]")]
    [InlineData(null, 1D, true, "[1, 1)", "\u2265 1")] // empty, but shown
    public void HistogramCountsValuesOnALimitWithoutRoomBesideIt(double? underflow, double? overflow, bool leftClosed, params string[] bins) {
        var calculation = new OfficeChartCalculation(OfficeChartType.Histogram) { Binning = new OfficeChartBinning(Underflow: underflow, Overflow: overflow, LeftClosed: leftClosed) };
        OfficeDrawing drawing = Render(OfficeChartType.Histogram, new[] { "", "", "" }, new OfficeChartLayout { ShowLegend = false, PlotDetails = new OfficeChartPlotDetails { Calculation = calculation } },
            new OfficeSeries("Marks", new[] { 1D, 2D, 3D }));

        Assert.Equal(bins, AllTexts(drawing).Where(text => text.IndexOfAny(new[] { '[', '<', '>', '\u2265' }) >= 0));
    }

    [Theory]
    [InlineData(true, true)]
    [InlineData(false, false)] // without its mean the box has no room above it
    public void AxisOfABoxHoldsItsMean(bool meanMarker, bool expected) {
        var calculation = new OfficeChartCalculation(OfficeChartType.BoxWhisker) { Boxes = new[] { new OfficeChartBoxSettings(MeanMarker: meanMarker, Outliers: false) } };
        OfficeDrawing drawing = Render(OfficeChartType.BoxWhisker, Enumerable.Repeat("A", 7).ToArray(), new OfficeChartLayout { ShowLegend = false, PlotDetails = new OfficeChartPlotDetails { Calculation = calculation } },
            new OfficeSeries("Marks", new[] { 0D, 0D, 0D, 0D, 0D, 0D, 1000D }));

        Assert.Equal(expected, AllTexts(drawing).Any(text => double.TryParse(text, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out double value) && value >= 142D));
    }

    // The median lies beyond the end of the axis and the lower numbers do not.
    [Fact]
    public void LabelsOfABoxAreLeftOutOneByOneBeyondTheAxis() {
        OfficeDrawing drawing = Render(OfficeChartType.BoxWhisker, Enumerable.Repeat("A", 5).ToArray(), new OfficeChartLayout {
            ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true, ShowValueAxisLabels = false, VerticalAxisMaximum = 15D, ShowDataLabelsOverMaximum = false
        }, new OfficeSeries("Marks", new[] { 0D, 10D, 20D, 30D, 40D }));

        Assert.Equal(new[] { "0", "5" }, AllTexts(drawing).Where(text => double.TryParse(text, out _)));
    }

    // The label settings of a file count every number of a box, those of a caller count the boxes.
    [Theory]
    [InlineData(false, false, "2")]
    [InlineData(true, false, "1")]
    [InlineData(true, true, "2")]
    public void SelectedLabelsOfBoxesCountTheBoxesUnlessTheyComeFromAFile(bool stored, bool replaced, string expected) {
        var calculation = new OfficeChartCalculation(OfficeChartType.BoxWhisker) { Boxes = new[] { new OfficeChartBoxSettings() } };
        var layout = new OfficeChartLayout {
            ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true, ShowValueAxisLabels = false,
            DataLabelPointIndexes = new Dictionary<int, IReadOnlyCollection<int>> { [0] = new[] { 1 } }
        };
        var snapshot = new OfficeChartSnapshot(OfficeChartType.BoxWhisker, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Marks", new[] { 1D, 2D }) })) {
            Layout = stored ? layout with { PlotDetails = new OfficeChartPlotDetails { Calculation = calculation } } : layout
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { Layout = replaced ? layout : null });

        Assert.Equal(expected, AllTexts(drawing).Where(text => double.TryParse(text, out _)).Distinct().Single());
    }

    private static IEnumerable<string> AllTexts(OfficeDrawing drawing) =>
        drawing.Elements.SelectMany(element => element is OfficeDrawingText text ? new[] { text.Text } : element is OfficeDrawingGroup group ? AllTexts(group.Drawing) : Array.Empty<string>());

    private static OfficeChartPointPlacement[] Place(OfficeChartType kind, string[] categories, params OfficeSeries[] series) {
        var places = new List<OfficeChartPointPlacement>();
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(categories, series)), null, null, places.Add);
        return places.ToArray();
    }

    private static OfficeDrawing Render(OfficeChartType kind, string[] categories, params OfficeSeries[] series) =>
        Render(kind, categories, new OfficeChartLayout() { ShowLegend = false }, series);

    private static OfficeDrawing Render(OfficeChartType kind, string[] categories, OfficeChartLayout layout, params OfficeSeries[] series) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(categories, series)) {
            Width = global::OfficeIMO.OfficeLength.Points(Width),
            Height = global::OfficeIMO.OfficeLength.Points(Height),
            Layout = layout
        }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });

    private static OfficePoint[][] Stages(OfficeDrawing drawing) => drawing.Shapes
        .Where(shape => shape.Shape.Kind == OfficeShapeKind.Polygon && shape.Shape.Points.Count == 4)
        .Select(shape => shape.Shape.Points.Select(point => new OfficePoint(shape.X + point.X, shape.Y + point.Y)).ToArray())
        .ToArray();

    private static OfficePoint Mid(OfficePoint[] stage) =>
        new((stage.Min(point => point.X) + stage.Max(point => point.X)) / 2, (stage.Min(point => point.Y) + stage.Max(point => point.Y)) / 2);

    // Equal-height trapezoids: the mean of the top and bottom edges is the stage's midpoint width.
    private static double MidWidth(OfficePoint[] stage) {
        var top = stage.OrderBy(point => point.Y).Take(2).ToArray();
        var bottom = stage.OrderByDescending(point => point.Y).Take(2).ToArray();
        return (Math.Abs(top[0].X - top[1].X) + Math.Abs(bottom[0].X - bottom[1].X)) / 2;
    }
}
