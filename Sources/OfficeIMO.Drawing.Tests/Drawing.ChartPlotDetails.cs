using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Plot details that Office stores beside the series: curves, drop lines, up/down bars, series lines, second plots and axis steps.</summary>
public sealed class DrawingChartPlotDetailsTests {
    private static readonly OfficeColor Up = OfficeColor.FromRgb(1, 2, 3), Down = OfficeColor.FromRgb(4, 5, 6), LineColor = OfficeColor.FromRgb(7, 8, 9);

    private static OfficeDrawing Render(OfficeChartType kind, OfficeChartPlotDetails? details, params OfficeSeries[] series) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind,
            new OfficeChartData(Enumerable.Range(1, series[0].Values.Count).Select(i => "C" + i).ToArray(), series)) {
            Name = "Details",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, PlotDetails = details }
        });

    private static List<OfficeDrawingShape> Shapes(OfficeDrawing drawing) => drawing.Shapes.ToList();

    [Fact]
    public void SmoothedLinePassesThroughItsPointsAndBreaksAtGaps() {
        double[] values = { 2D, 9D, 3D, double.NaN, 1D, 6D };
        OfficeSeries straight = new("S", values) { SeriesStyle = new OfficeChartPointStyle(outlineColor: LineColor) };
        OfficeSeries smooth = straight.WithLineDetails(new OfficeSeriesLineDetails(Smooth: true, UnfilledMarkers: false, HideMarkerOutlines: false));

        List<OfficeDrawingShape> segments = Shapes(Render(OfficeChartType.Line, null, straight)).Where(shape => shape.Shape.StrokeColor == LineColor).ToList();
        List<OfficeDrawingShape> curves = Shapes(Render(OfficeChartType.Line, null, smooth)).Where(shape => shape.Shape.StrokeColor == LineColor).ToList();

        Assert.Equal(3, segments.Count);
        Assert.Equal(2, curves.Count);
        // The first curve spans the first two straight segments and reaches their highest point.
        Assert.Equal(segments[0].X, curves[0].X, 6);
        Assert.Equal(segments[1].X + segments[1].Shape.Width, curves[0].X + curves[0].Shape.Width, 6);
        Assert.Equal(segments[0].Y, curves[0].Y, 1);
    }

    // Halfway between the first two points of chart 3 (values 2, 7, 3) PowerPoint's curve is at 5.0625.
    [Fact]
    public void SmoothedLineFollowsTheCurveOfTheOfficeExport() {
        OfficeSeries series = new OfficeSeries("S", new[] { 2D, 7D, 3D }) { SeriesStyle = new OfficeChartPointStyle(outlineColor: LineColor) };
        OfficeDrawingShape straight = Shapes(Render(OfficeChartType.Line, null, series)).First(shape => shape.Shape.StrokeColor == LineColor);
        OfficeDrawingShape curve = Shapes(Render(OfficeChartType.Line, null,
            series.WithLineDetails(new OfficeSeriesLineDetails(Smooth: true, UnfilledMarkers: false, HideMarkerOutlines: false)))).Single(shape => shape.Shape.StrokeColor == LineColor);

        double middle = straight.X + straight.Shape.Width / 2D;
        double y = curve.Y + curve.Shape.PathCommands.Select(command => command.Point).Concat(curve.Shape.Points)
            .OrderBy(point => Math.Abs(curve.X + point.X - middle)).First().Y;
        double value = 2D + 5D * (straight.Y + straight.Shape.Height - y) / straight.Shape.Height;
        Assert.Equal(5.0625D, value, 3);
    }

    // PowerPoint's chart 7: the second pie is 0.75 as large, one radius away, and turned to the end of the combined slice.
    [Fact]
    public void SecondPieHasTheSizeAndDistanceOfTheOfficeExport() {
        var second = new OfficeChartSecondPlot(Bars: false, OfficeChartSecondPlotSplit.Automatic, 0D, Array.Empty<int>(), 100, 75, ShowConnectors: false, Connector: null);
        OfficeColor[] colors = Enumerable.Range(1, 7).Select(index => OfficeColor.FromRgb((byte)index, 0, 0)).ToArray();
        OfficeDrawing drawing = Render(OfficeChartType.Pie, new OfficeChartPlotDetails { SecondPlot = second },
            new OfficeSeries("S", new[] { 40D, 25D, 15D, 8D, 6D, 4D, 2D }) { PointColors = colors.Select(color => (OfficeColor?)color).ToArray() });

        (double Left, double Right) Bounds(params int[] slices) {
            var shapes = Shapes(drawing).Where(shape => slices.Any(slice => shape.Shape.FillColor == colors[slice])).ToList();
            return (shapes.Min(shape => shape.X), shapes.Max(shape => shape.X + shape.Shape.Width));
        }
        double mainLeft = Bounds(0, 1).Left;
        (double left, double right) = Bounds(4, 5, 6);
        // From the left of the first pie: two radii, a gap of one, and a diameter of one and a half.
        Assert.Equal(3D / 4.5D, (left - mainLeft) / (right - mainLeft), 2);
    }

    [Fact]
    public void ZeroLabelsOfABarOfPieStandBesideTheBar() {
        var second = new OfficeChartSecondPlot(Bars: true, OfficeChartSecondPlotSplit.Position, 2D, Array.Empty<int>(), 100, 75, ShowConnectors: false, Connector: null);
        OfficeColor bar = OfficeColor.FromRgb(1, 1, 1);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie,
            new OfficeChartData(new[] { "None", "Large", "Small", "Empty" }, new[] { new OfficeSeries("S", new[] { 0D, 10D, 5D, 0D }) { PointColors = new OfficeColor?[] { null, null, bar, null } } })) {
            Name = "Zeros",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, ShowDataLabels = true, ShowDataLabelCategoryNames = true, PlotDetails = new OfficeChartPlotDetails { SecondPlot = second } }
        });

        List<OfficeDrawingElement> elements = drawing.Elements.ToList();
        OfficeDrawingShape shape = drawing.Shapes.Single(item => item.Shape.FillColor == bar);
        OfficeDrawingText beside = elements.OfType<OfficeDrawingText>().Single(text => text.Text == "Empty");
        Assert.InRange(beside.X + beside.Width / 2D, shape.X + shape.Shape.Width, drawing.Width);
        Assert.All(new[] { "None", "Empty" }, name =>
            Assert.True(elements.FindIndex(item => item is OfficeDrawingText text && text.Text == name) > elements.IndexOf(shape)));
    }

    [Fact]
    public void LabelsOfASecondPlotKeepTheValueFormatBesideAPercentage() {
        var second = new OfficeChartSecondPlot(Bars: true, OfficeChartSecondPlotSplit.Position, 1D, Array.Empty<int>(), 100, 75, ShowConnectors: false, Connector: null);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie,
            new OfficeChartData(new[] { "Large", "Small" }, new[] { new OfficeSeries("S", new[] { 10D, 5D }) })) {
            Name = "Formats",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true, ShowDataLabelPercentages = true,
                DataLabelNumberFormat = "0.00", PlotDetails = new OfficeChartPlotDetails { SecondPlot = second } }
        });

        string text = string.Join("|", drawing.Elements.OfType<OfficeDrawingText>().Select(item => item.Text));
        Assert.Contains("10.00", text, StringComparison.Ordinal);
        Assert.Contains("5.00", text, StringComparison.Ordinal);
    }

    [Fact]
    public void UpAndDownBarsSpanTheFirstAndLastSeries() {
        var details = new OfficeChartPlotDetails {
            UpDownBars = new OfficeChartUpDownBars(100, new OfficeChartPointStyle(Up), new OfficeChartPointStyle(Down))
        };
        OfficeDrawing drawing = Render(OfficeChartType.Line, details,
            new OfficeSeries("Open", new[] { 10D, 30D }), new OfficeSeries("High", new[] { 35D, 35D }), new OfficeSeries("Close", new[] { 20D, 25D }));

        OfficeDrawingShape up = Shapes(drawing).Single(shape => shape.Shape.FillColor == Up);
        OfficeDrawingShape down = Shapes(drawing).Single(shape => shape.Shape.FillColor == Down);
        Assert.Equal(2D, up.Shape.Height / down.Shape.Height, 3);
        // The bars start where the later value ends: 30 lies above 20.
        Assert.True(down.Y < up.Y);
        // A 100% gap leaves half of each category to its bar.
        Assert.Equal(down.X - up.X, up.Shape.Width * 2D, 3);
    }

    [Fact]
    public void UpAndDownBarsSpanTheSeriesOfTheirOwnGroup() {
        var bars = new OfficeChartPlotDetails { UpDownBars = new OfficeChartUpDownBars(100, new OfficeChartPointStyle(Up), new OfficeChartPointStyle(Down)) };
        var details = new OfficeChartPlotDetails { LineGroups = new Dictionary<int, OfficeChartPlotDetails> { [0] = new(), [1] = bars } };
        OfficeDrawing drawing = Render(OfficeChartType.Line, details,
            InGroup(0, new OfficeSeries("Limit", new[] { 100D, 100D })), InGroup(1, new OfficeSeries("Open", new[] { 10D, 30D })), InGroup(1, new OfficeSeries("Close", new[] { 20D, 25D })));

        // The limit above them would turn both into tall down bars.
        OfficeDrawingShape up = Shapes(drawing).Single(shape => shape.Shape.FillColor == Up);
        OfficeDrawingShape down = Shapes(drawing).Single(shape => shape.Shape.FillColor == Down);
        Assert.Equal(2D, up.Shape.Height / down.Shape.Height, 3);

        static OfficeSeries InGroup(int group, OfficeSeries series) =>
            series.WithLineDetails(new OfficeSeriesLineDetails(false, false, false) { LineGroup = group });
    }

    [Fact]
    public void UpAndDownBarsNeedAValueInTheLastSeries() {
        var details = new OfficeChartPlotDetails {
            UpDownBars = new OfficeChartUpDownBars(100, new OfficeChartPointStyle(Up), new OfficeChartPointStyle(Down))
        };
        OfficeDrawing drawing = Render(OfficeChartType.Line, details,
            new OfficeSeries("Open", new[] { 10D, 30D }), new OfficeSeries("High", new[] { 35D, 35D }), new OfficeSeries("Close", new[] { 20D, double.NaN }));

        Assert.Single(Shapes(drawing), shape => shape.Shape.FillColor == Up || shape.Shape.FillColor == Down);
    }

    [Fact]
    public void UpAndDownBarsBeyondTheAxisLimitsAreNotDrawn() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line,
            new OfficeChartData(new[] { "C1", "C2" }, new[] { new OfficeSeries("Open", new[] { 10D, 1D }), new OfficeSeries("Close", new[] { 20D, 4D }) })) {
            Name = "Limits",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout {
                VerticalAxisMinimum = 0D, VerticalAxisMaximum = 5D,
                PlotDetails = new OfficeChartPlotDetails { UpDownBars = new OfficeChartUpDownBars(100, new OfficeChartPointStyle(Up), new OfficeChartPointStyle(Down)) }
            }
        });

        // A plot with stored limits is a clipped group.
        Assert.Single(drawing.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => Shapes(group.Drawing)), shape => shape.Shape.FillColor == Up);
    }

    // The directions PowerPoint draws on the first column of its gradient export, 455995 wide and 655908 high.
    [Theory]
    [InlineData(45D, false, 45D, 786242D)]
    [InlineData(45D, true, 34.8D, 748823D)]
    [InlineData(30D, false, 30D, 722866D)]
    [InlineData(30D, true, 21.9D, 667513D)]
    [InlineData(120D, false, 120D, 796037D)]
    [InlineData(120D, true, 129.7D, 795928D)]
    public void GradientsHaveTheDirectionAndLengthOfTheOfficeExport(double angle, bool scaled, double expectedAngle, double expectedLength) {
        const double width = 455995D, height = 655908D;
        var stops = new[] { new OfficeGradientStop(0D, Up), new OfficeGradientStop(1D, Down) };
        OfficeLinearGradient gradient = OfficeChartPointStyle.CreateGradient(stops, angle, null, null, null, null, scaled).GetFillGradient(width, height)!;

        // Equal colours lie on lines of equal x * dx + y * dy in unit coordinates, so the direction across them on the page is (dx / width, dy / height).
        double dx = gradient.EndX - gradient.StartX, dy = gradient.EndY - gradient.StartY;
        double pageX = dx / width, pageY = dy / height;
        Assert.Equal(expectedAngle, Math.Atan2(pageY, pageX) * 180D / Math.PI, 1);
        Assert.InRange((dx * dx + dy * dy) / Math.Sqrt(pageX * pageX + pageY * pageY), expectedLength * 0.999D, expectedLength * 1.001D);
    }

    [Fact]
    public void RisingValuesKeepTheUpBarOnAReversedAxis() {
        var details = new OfficeChartPlotDetails {
            UpDownBars = new OfficeChartUpDownBars(100, new OfficeChartPointStyle(Up), new OfficeChartPointStyle(Down))
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line,
            new OfficeChartData(new[] { "C1" }, new[] { new OfficeSeries("Open", new[] { 10D }), new OfficeSeries("Close", new[] { 20D }) })) {
            Name = "Reversed",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ReverseVerticalValueAxis = true, PlotDetails = details }
        });

        Assert.Single(Shapes(drawing), shape => shape.Shape.FillColor == Up);
    }

    [Fact]
    public void PercentSplitOfVeryLargeValuesMovesTheSmallSlice() {
        var plot = new OfficeChartSecondPlot(false, OfficeChartSecondPlotSplit.Percent, 10D, Array.Empty<int>(), 100, 75, true, null);

        Assert.Equal(new[] { 2 }, plot.SelectPoints(new[] { 1E308D, 1E308D, 1E306D }));
    }

    [Fact]
    public void DropLinesFollowTheSeriesOfTheirOwnAxes() {
        var details = new OfficeChartPlotDetails {
            Secondary = new OfficeChartPlotDetails { LineDropLines = new OfficeChartPointStyle(outlineColor: LineColor) }
        };
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, details, new OfficeSeries("Columns", new[] { 10D, 30D }),
            new OfficeSeries("Line", new[] { 1D, 3D }) { ChartType = OfficeChartType.Line, AxisGroup = OfficeChartAxisGroup.Secondary });

        Assert.Equal(2, Shapes(drawing).Count(shape => shape.Shape.StrokeColor == LineColor));
    }

    [Fact]
    public void SeriesLinesJoinTheEndsOfStackedColumns() {
        var details = new OfficeChartPlotDetails { SeriesLines = new OfficeChartPointStyle(outlineColor: LineColor) };
        OfficeDrawing drawing = Render(OfficeChartType.ColumnStacked, details,
            new OfficeSeries("A", new[] { 2D, 6D, 4D }) { SeriesStyle = new OfficeChartPointStyle(Up, showOutline: false) },
            new OfficeSeries("B", new[] { 5D, 1D, 2D }) { SeriesStyle = new OfficeChartPointStyle(Down, showOutline: false) });

        List<OfficeDrawingShape> lines = Shapes(drawing).Where(shape => shape.Shape.StrokeColor == LineColor).ToList();
        List<OfficeDrawingShape> top = Shapes(drawing).Where(shape => shape.Shape.FillColor == Down).OrderBy(shape => shape.X).ToList();
        Assert.Equal(4, lines.Count);
        // One line runs from the top right corner of the first stack to the top left corner of the second.
        Assert.Contains(lines, line => Math.Abs(line.X - top[0].X - top[0].Shape.Width) < 0.01D &&
            Math.Abs(line.X + line.Shape.Width - top[1].X) < 0.01D && Math.Abs(line.Y - Math.Min(top[0].Y, top[1].Y)) < 0.01D);
    }

    [Fact]
    public void SeriesLinesOfReversedBarsStartAtTheirStack() {
        var details = new OfficeChartPlotDetails { OfficeAxisSteps = true, SeriesLines = new OfficeChartPointStyle(outlineColor: LineColor) };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarStacked,
            new OfficeChartData(new[] { "C1", "C2" }, new[] {
                new OfficeSeries("Stack", new[] { 2D, 6D }) { SeriesStyle = new OfficeChartPointStyle(Up, showOutline: false) },
                new OfficeSeries("Beside", new[] { 5D, 1D }) { ChartType = OfficeChartType.BarClustered, SeriesStyle = new OfficeChartPointStyle(Down, showOutline: false) }
            })) {
            Name = "Reversed",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, PlotDetails = details, ReverseCategoryAxis = true }
        });

        OfficeDrawingShape line = Assert.Single(Shapes(drawing), shape => shape.Shape.StrokeColor == LineColor);
        List<OfficeDrawingShape> stack = Shapes(drawing).Where(shape => shape.Shape.FillColor == Up).OrderBy(shape => shape.Y).ToList();
        Assert.Equal(stack[0].Y + stack[0].Shape.Height, line.Y, 2);
        Assert.Equal(stack[1].Y, line.Y + line.Shape.Height, 2);
    }

    [Fact]
    public void ManyMajorStepsGetFewerAutomaticMinorGridlines() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "C1" }, new[] { new OfficeSeries("S", new[] { 12D }) })) {
            Name = "Steps",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Style = new OfficeChartStyle { ShowValueMinorGridlines = true, ValueMinorGridlineColor = LineColor },
            Layout = new OfficeChartLayout {
                ShowLegend = false, VerticalAxisMinimum = 0D, VerticalAxisMaximum = 30D, VerticalAxisMajorUnit = 1D,
                PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true }
            }
        });

        Assert.Equal(30, Shapes(drawing).Count(shape => shape.Shape.StrokeColor == LineColor));
    }

    [Theory]
    [InlineData(300)]
    [InlineData(1000)]
    public void BubblesOnVeryWideLogarithmicAxesAreDrawn(int power) {
        double[] values = { 1D, Math.Pow(2D, power) };
        OfficeDrawing drawing = RenderBubbles(OfficeSeries.CreateBubble("S", values, values, new[] { 1D, 1D }),
            new OfficeChartLayout { ShowLegend = false, HorizontalAxisLogBase = 2D, VerticalAxisLogBase = 2D });

        Assert.Equal(2, drawing.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => group.Drawing.Shapes).Count(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse));
        Assert.All(drawing.Elements.OfType<OfficeDrawingText>(), text => Assert.Matches("^[0-9.E+]+$", text.Text));
    }

    [Fact]
    public void ASingleBubbleKeepsTheStoredMajorUnit() {
        OfficeDrawing drawing = RenderBubbles(OfficeSeries.CreateBubble("S", new[] { 7D }, new[] { 70D }, new[] { 1D }),
            new OfficeChartLayout { ShowLegend = false, HorizontalAxisMajorUnit = 3D });

        string[] labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        foreach (string label in new[] { "0", "3", "6", "9" }) Assert.Contains(label, labels);
        Assert.DoesNotContain("8", labels);
    }

    private static OfficeDrawing RenderBubbles(OfficeSeries series, OfficeChartLayout layout) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Bubble, new OfficeChartData(series.XValues!.Select(value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)), new[] { series })) {
            Name = "Bubbles",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = layout with { PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true } }
        });

    [Fact]
    public void OversizedAxisTitleKeepsThePlotAndReportsTheShortening() {
        var diagnostics = new List<OfficeDiagnostic>();
        string title = new string('a', 255) + "📊" + new string('b', 17000);
        var series = new OfficeSeries("Sales", new[] { 12D }) { SeriesStyle = new OfficeChartPointStyle(Up, showOutline: false) };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "North" }, new[] { series })) {
            Name = "Sales",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, CategoryAxisTitle = title }
        }, null, diagnostics);

        Assert.Contains(Shapes(drawing), shape => shape.Shape.FillColor == Up && shape.Shape.Height > 0D);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Warning);
        foreach (var text in drawing.Elements.OfType<OfficeDrawingText>())
            System.Xml.XmlConvert.VerifyXmlChars(text.Text);
    }

    [Fact]
    public void ALongTitleLeavesRoomForThePlotOfASmallChart() {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "C1" }, new[] { new OfficeSeries("S", new[] { 12D }) { SeriesStyle = new OfficeChartPointStyle(Up, showOutline: false) } })) {
            Name = "Long title",
            Title = string.Join(" ", Enumerable.Repeat("Long words here", 20)),
            Width = OfficeLength.Points(150D),
            Height = OfficeLength.Points(100D),
            Layout = new OfficeChartLayout { ShowLegend = false, PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true } }
        }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics);

        Assert.True(Assert.Single(Shapes(drawing), shape => shape.Shape.FillColor == Up).Shape.Height > 10D);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Message.Contains("title"));
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Pie)]
    public void ALegendBandTooNarrowForAnEntryIsReported(OfficeChartType kind) {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("A", new[] { 12D }) })) {
            Name = "Narrow",
            Width = OfficeLength.Points(kind == OfficeChartType.Line ? 30D : 24D),
            Height = OfficeLength.Points(200D),
            Layout = new OfficeChartLayout {
                LegendPosition = OfficeChartLegendPosition.Bottom, LegendFontSize = OfficeLength.Points(10D), ShowCategoryAxisLabels = false,
                PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true }
            }
        }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics);

        Assert.DoesNotContain(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "A");
        Assert.Single(diagnostics, diagnostic => diagnostic.Message.Contains("legend"));
    }

    [Theory]
    [InlineData(OfficeChartType.Scatter)]
    [InlineData(OfficeChartType.BarClustered)]
    public void EveryLineOfAnAxisTitleHasItsOwnRow(OfficeChartType kind) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind,
            new OfficeChartData(new[] { "1", "2" }, new[] { new OfficeSeries("S", new[] { 12D, 14D }) })) {
            Name = "Titles",
            Width = OfficeLength.Points(200D),
            Height = OfficeLength.Points(500D),
            Layout = new OfficeChartLayout { ShowLegend = false, CategoryAxisTitle = "Speed\nper hour", ValueAxisTitle = "Speed\nper hour" }
        });

        OfficeDrawingText[] lines = drawing.Elements.OfType<OfficeDrawingText>().Where(text => text.Text is "Speed" or "per hour").ToArray();
        Assert.Equal(4, lines.Length);
        Assert.All(lines.GroupBy(line => line.RotationDegrees), title =>
            Assert.True(title.Key == 0D ? title.Last().Y - title.First().Y >= title.First().Font.Size : DrawnCenter(title.Last()).X - DrawnCenter(title.First()).X >= title.First().Font.Size));
        // The lines of the turned title are centred on each other, also where the chart is narrower than the plot is high.
        Assert.Single(lines.Where(line => line.RotationDegrees != 0D).Select(line => Math.Round(DrawnCenter(line).Y, 3)).Distinct());

        // A quarter turn to the left about the centre of rotation.
        static (double X, double Y) DrawnCenter(OfficeDrawingText text) => (text.RotationCenterX + text.Y + text.Height / 2D - text.RotationCenterY,
            text.RotationCenterY - text.X - text.Width / 2D + text.RotationCenterX);
    }

    [Fact]
    public void TheTitleOfASecondaryBarAxisStaysAboveItsLabels() {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered,
            new OfficeChartData(new[] { "C1", "C2" }, new[] { new OfficeSeries("S", new[] { 12D, 14D }),
                new OfficeSeries("T", new[] { 1D, 2D }) { ChartType = OfficeChartType.BarClustered, AxisGroup = OfficeChartAxisGroup.Secondary } })) {
            Name = "Secondary",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(150D),
            Layout = new OfficeChartLayout { ShowLegend = false,
                SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum: 0, maximum: 4).WithTitle(string.Join("\n", Enumerable.Repeat("Row", 10))) }
        }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics);

        ILookup<bool, OfficeDrawingText> texts = drawing.Elements.OfType<OfficeDrawingText>().ToLookup(text => text.Text == "Row");
        Assert.InRange(texts[true].Count(), 1, 9);
        Assert.True(texts[true].Max(row => row.Y + row.Height) <= texts[false].Min(label => label.Y) + 0.01D);
        Assert.Single(diagnostics, diagnostic => diagnostic.Message.Contains("axis title"));
    }

    [Theory]
    [InlineData(nameof(OfficeChartSecondPlotSplit.Automatic), 0D, new[] { 4, 5, 6 })]
    [InlineData(nameof(OfficeChartSecondPlotSplit.Position), 2D, new[] { 5, 6 })]
    [InlineData(nameof(OfficeChartSecondPlotSplit.Percent), 10D, new[] { 3, 4, 5, 6 })]
    [InlineData(nameof(OfficeChartSecondPlotSplit.Value), 5D, new[] { 5, 6 })]
    [InlineData(nameof(OfficeChartSecondPlotSplit.Custom), 0D, new[] { 1, 5 })]
    public void SecondPlotTakesTheSplitPoints(string split, double at, int[] expected) {
        var second = new OfficeChartSecondPlot(Bars: true, (OfficeChartSecondPlotSplit)Enum.Parse(typeof(OfficeChartSecondPlotSplit), split), at, new[] { 1, 5 }, 100, 75, ShowConnectors: false, Connector: null);
        Assert.Equal(expected, second.SelectPoints(new[] { 40D, 25D, 15D, 8D, 6D, 4D, 2D }));
    }

    [Fact]
    public void AutomaticAxisKeepsTheDigitsOfVerySmallValues() {
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { OfficeAxisSteps = true },
            new OfficeSeries("S", new[] { 2E-12D, 5E-12D }));

        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "5E-12");
    }

    // The axis steps PowerPoint, Word and Excel 16.113 draw in the exports beside the AutomaticColors fixtures.
    [Theory]
    [InlineData(4.5D, 5D, 0.5D)]
    [InlineData(5D, 6D, 1D)]
    [InlineData(47D, 50D, 5D)]
    public void AutomaticAxisUsesTheStepsOfTheOfficeExports(double maximum, double top, double step) {
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { OfficeAxisSteps = true },
            new OfficeSeries("S", new[] { maximum / 2D, maximum }));

        string[] expected = Enumerable.Range(0, (int)Math.Round(top / step) + 1)
            .Select(index => (index * step).ToString("0.#", System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        Assert.Equal(expected, drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text)
            .Where(text => double.TryParse(text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out _))
            .OrderBy(text => double.Parse(text, System.Globalization.CultureInfo.InvariantCulture)).ToArray());
    }

    // A legend is as wide as its names, however short they are, and one without any room is reported.
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered, false, 480D, true)]
    [InlineData(OfficeChartType.ColumnClustered, true, 480D, true)]
    [InlineData(OfficeChartType.Radar, false, 480D, true)]
    [InlineData(OfficeChartType.ColumnClustered, false, 120D, true)]
    [InlineData(OfficeChartType.ColumnClustered, false, 40D, false)]
    public void ShortLegendNamesAreDrawnOrReported(OfficeChartType kind, bool overlay, double width, bool drawn) {
        var snapshot = new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "C1", "C2", "C3" },
            new[] { new OfficeSeries("A", new[] { 1D, 2D, 3D }), new OfficeSeries("B", new[] { 3D, 2D, 1D }) })) {
            Width = OfficeLength.Points(width),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { LegendPosition = OfficeChartLegendPosition.Right, OverlayLegend = overlay, PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true } }
        };
        var diagnostics = new List<OfficeDiagnostic>();

        string[] texts = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.Equal(drawn, texts.Contains("A") && texts.Contains("B"));
        Assert.Equal(drawn, diagnostics.Count == 0);
    }

    // Labels next to an axis that crosses at the top of the plot stay inside it; labels placed high stay above it.
    [Theory]
    [InlineData(OfficeChartAxisTickLabelPosition.NextTo, false)]
    [InlineData(OfficeChartAxisTickLabelPosition.High, true)]
    public void CategoryLabelsOfNegativeColumnsFollowTheirStoredPosition(OfficeChartAxisTickLabelPosition position, bool above) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "C1", "C2" }, new[] { new OfficeSeries("S", new[] { -2D, -4D }) })) {
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, HorizontalAxisTickLabelPosition = position, PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true } }
        });

        OfficeDrawingText[] texts = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        Assert.Equal(above, texts.Single(text => text.Text == "C1").Y < texts.Single(text => text.Text == "0").Y);
    }

    // A waterfall keeps its own columns whatever a layout asks for blanks and point colours, and explicit colours stay.
    [Fact]
    public void WaterfallKeepsItsColumnsAndExplicitColours() {
        OfficeColor plum = OfficeColor.Parse("#8E4585"), green = OfficeColor.Parse("#2E8B57");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Waterfall,
            new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("S", new[] { 10D, double.NaN, 5D }) { Color = green, PointColors = new OfficeColor?[] { plum, null, null } } })) {
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, BlankDisplay = OfficeChartBlankDisplay.Zero, VaryColorsByPoint = true }
        });

        OfficeDrawingShape[] columns = drawing.Elements.OfType<OfficeDrawingShape>().Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle).ToArray();
        OfficeDrawingShape first = Assert.Single(columns, column => column.Shape.FillColor == plum);
        Assert.Contains(columns, column => column.Shape.FillColor == green && Math.Abs(column.Y + column.Shape.Height - first.Y) < 0.01D && Math.Abs(column.Shape.Height - first.Shape.Height / 2D) < 0.01D);
    }

    // The totals of a chart read from a file come without the shadow of its series.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void WaterfallColumnsKeepTheShadowOfTheirSeries(bool stored) {
        var effects = new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 4D), null);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Waterfall,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("S", new[] { 10D, 5D }) { SeriesStyle = new OfficeChartPointStyle().WithEffects(effects) } })) {
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, PlotDetails = stored ? new OfficeChartPlotDetails { Waterfall = new OfficeChartWaterfall() } : null }
        });

        Assert.Equal(2, CountShadows(drawing));

        static int CountShadows(OfficeDrawing part) => part.Elements.Sum(element => element is OfficeDrawingGroup group ? CountShadows(group.InnerDrawing)
            : element is OfficeDrawingShape { Shape.Shadow: not null } ? 1 : 0);
    }

    // The columns and connector lines of totals given with the series are those of totals stored with the chart.
    [Theory]
    [InlineData(new[] { 2 })]
    [InlineData(new int[0])]
    public void WaterfallTotalsOfTheSeriesCountForColumnsAndLines(int[] totals) {
        string expected = Draw(null, totals);

        Assert.Equal(expected, Draw(totals, null));
        Assert.Equal(expected, Draw(totals, new[] { 1 }));

        static string Draw(int[]? own, int[]? stored) => OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Waterfall,
            new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("S", new[] { 100D, 20D, 120D }) { Totals = own } })) {
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { PlotDetails = new OfficeChartPlotDetails {
                SeriesLines = new OfficeChartPointStyle(), Waterfall = new OfficeChartWaterfall(stored == null ? null : new[] { stored })
            } }
        }));
    }

    [Fact]
    public void WaterfallTotalsStayWhenTheLayoutIsReplaced() {
        OfficeColor plum = OfficeColor.Parse("#8E4585");
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Waterfall,
            new OfficeChartData(new[] { "A", "B", "C" }, new[] { new OfficeSeries("S", new[] { 90D, -40D, 50D }) { PointStyles = new[] { new OfficeChartPointStyle(plum), null, new OfficeChartPointStyle(plum) } } })) {
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { PlotDetails = new OfficeChartPlotDetails { Waterfall = new OfficeChartWaterfall(new[] { new[] { 2 } }) } }
        };

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { Layout = new OfficeChartLayout { ShowLegend = false } });

        // The total stands on the axis like the first column.
        double[] ends = drawing.Elements.OfType<OfficeDrawingShape>().Where(shape => shape.Shape.FillColor == plum).Select(shape => shape.Y + shape.Shape.Height).ToArray();
        Assert.Equal(2, ends.Length);
        Assert.Equal(ends[0], ends[1], 3);
    }
}
