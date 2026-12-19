using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public class DrawingChartAxisLayoutTests {
    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    public void BarClusterWidthFollowsNativeDefaultGapWidth(OfficeChartType kind) {
        OfficeColor first = OfficeColor.FromRgb(200, 20, 20);
        OfficeColor second = OfficeColor.FromRgb(20, 20, 200);
        OfficeDrawing Render(params OfficeSeries[] series) => OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A" }, series)) {
                Width = global::OfficeIMO.OfficeLength.Points(480),
                Height = global::OfficeIMO.OfficeLength.Points(260),
                Layout = new OfficeChartLayout() {
                    ShowLegend = false,
                    BarGapWidthPercent = 150,
                    BarOverlapPercent = 0
                }
            });
        var single = Render(new OfficeSeries("First", new[] { 10d }) { Color = first });
        var paired = Render(new OfficeSeries("First", new[] { 10d }) { Color = first },
            new OfficeSeries("Second", new[] { 10d }) { Color = second });
        double singleSize = kind == OfficeChartType.BarClustered
            ? single.Shapes.Single(shape => shape.Shape.FillColor == first).Shape.Height
            : single.Shapes.Single(shape => shape.Shape.FillColor == first).Shape.Width;
        double pairedSize = kind == OfficeChartType.BarClustered
            ? paired.Shapes.Single(shape => shape.Shape.FillColor == first).Shape.Height
            : paired.Shapes.Single(shape => shape.Shape.FillColor == first).Shape.Width;
        Assert.Equal(2.5D / 3.5D, pairedSize / singleSize, 3);
    }

    [Theory]
    [InlineData(.705, "0%", "71%")]
    [InlineData(-.705, "0%", "-71%")]
    [InlineData(12.5, "0", "13")]
    [InlineData(-12.5, "0", "-13")]
    [InlineData(12.345, "0.00", "12.35")]
    public void NumericChartLabels_RoundMidpointsConsistently(double value, string format, string expected) {
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "Point" }, new[] { new OfficeSeries("Value", new[] { value }) })) {
            Name = "Rounding",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(260),
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelNumberFormat = format
            }
        });
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == expected);
    }
    [Theory]
    [InlineData(0.005)]
    [InlineData(0.002)]
    public void NumericAxes_KeepAdjacentFractionalTicksDistinct(double majorUnit) {
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "One", "Two" }, new[] { new OfficeSeries("Rate", new[] { 0.005, 0.02 }) })) {
            Name = "Fractional ticks",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(260),
            Layout = new OfficeChartLayout() {
                VerticalAxisMinimum = 0,
                VerticalAxisMaximum = 0.02,
                VerticalAxisMajorUnit = majorUnit
            }
        });
        string[] labels = drawing.Elements.OfType<OfficeDrawingText>().Select(label => label.Text).ToArray();
        Assert.Contains(majorUnit == 0.005 ? "0.015" : "0.012", labels);
        Assert.Equal(1, labels.Count(label => label == "0.01"));
        Assert.Equal(1, labels.Count(label => label == "0.02"));
    }

    [Fact]
    public void NumericAxes_KeepSmallNonzeroTicksDistinctFromZero() {
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "One", "Two" }, new[] { new OfficeSeries("Rate", new[] { 0.00025, 0.001 }) })) {
            Name = "Small ticks",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(260),
            Layout = new OfficeChartLayout() { VerticalAxisMinimum = 0, VerticalAxisMaximum = 0.001, VerticalAxisMajorUnit = 0.00025 }
        });
        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.Contains("0.00025", labels);
        Assert.Contains("0.001", labels);
        Assert.DoesNotContain(labels, text => text.Contains("%"));
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.BarClustered)]
    [InlineData(OfficeChartType.Scatter)]
    public void NumericAxes_DoNotInferPercentagesFromFractionalTicks(OfficeChartType kind) {
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "One", "Two", "Three" }, new[] {
                new OfficeSeries("Measurements", new[] { 1d, 3d, 2d }) { XValues = new[] { 1d, 2d, 3d } } })) {
            Name = "Numeric ticks",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(260),
            Layout = new OfficeChartLayout() {
                HorizontalAxisMinimum = 0,
                HorizontalAxisMaximum = 3,
                HorizontalAxisMajorUnit = 0.75,
                VerticalAxisMinimum = 0,
                VerticalAxisMaximum = 3,
                VerticalAxisMajorUnit = 0.75
            }
        });
        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.Contains("0.75", labels);
        Assert.DoesNotContain(labels, text => text.Contains("%"));
    }

    [Theory]
    [InlineData(OfficeChartType.Line, "0%")]
    [InlineData(OfficeChartType.LineStacked100, null)]
    public void PercentageAxes_RetainExplicitOrPercentStackedFormatting(OfficeChartType kind, string? format) {
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "One", "Two" }, new[] { new OfficeSeries("Rate", new[] { 0.25, 0.5 }) })) {
            Name = "Percentage ticks",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(260),
            Layout = new OfficeChartLayout() {
                VerticalAxisNumberFormat = format,
                VerticalAxisMinimum = 0,
                VerticalAxisMaximum = 1,
                VerticalAxisMajorUnit = 0.25
            }
        });
        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.Contains("25%", labels);
        Assert.Contains("100%", labels);
    }

    [Fact]
    public void OfficeChartDrawingRenderer_BoundsCategoryLabelMeasurementWork() {
        const int categoryCount = 5_000;
        string oversizedLabel = new string('W', 100_000);
        string[] categories = Enumerable.Repeat(oversizedLabel, categoryCount).ToArray();
        double[] values = Enumerable.Repeat(1D, categoryCount).ToArray();

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered, new OfficeChartData(categories, new[] { new OfficeSeries("Series", values) })) {
            Name = "Bounded categories",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { MaxHorizontalCategoryAxisLabels = 8 }
        });

        Assert.NotEmpty(drawing.Elements);
        Assert.True(drawing.Elements.OfType<OfficeDrawingText>().Count() < 100,
            "A large category collection should still render a bounded number of labels.");
    }

    [Fact]
    public void OfficeChartDrawingRenderer_ReservesMeasuredVerticalValueAxisLabelBand() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1200000D, 1800000D })
                })) {
            Name = "Measured vertical axis",
            Title = "Measured Vertical Axis",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { VerticalAxisNumberFormat = "$#,##0.00" }
        });

        OfficeDrawingText valueAxisLabel = drawing.Elements
            .OfType<OfficeDrawingText>()
            .First(label => label.Text == "$2,000,000.00");

        Assert.True(valueAxisLabel.Width > 60D, "Long formatted value-axis labels should reserve measured width instead of using the legacy fixed band.");
        Assert.True(valueAxisLabel.X >= 0D);
    }

    [Fact]
    public void OfficeChartDrawingRenderer_ReservesMeasuredHorizontalValueAxisLabelWidth() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 1200000D, 1800000D })
                })) {
            Name = "Measured horizontal axis",
            Title = "Measured Horizontal Axis",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { HorizontalAxisNumberFormat = "$#,##0.00" }
        });

        OfficeDrawingText valueAxisLabel = drawing.Elements
            .OfType<OfficeDrawingText>()
            .First(label => label.Text == "$2,000,000.00");

        Assert.True(valueAxisLabel.Width > 60D, "Long formatted horizontal value-axis labels should not be forced into the legacy 34-point box.");
        Assert.True(valueAxisLabel.X >= 0D);
        Assert.True(valueAxisLabel.X + valueAxisLabel.Width <= drawing.Width);
    }

    [Fact]
    public void OfficeChartDrawingRenderer_AppliesCategoryAxisNumberFormatToNumericLabels() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered, new OfficeChartData(
                new[] { "1", "2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 12D, 18D })
                })) {
            Name = "Formatted categories",
            Title = "Formatted Categories",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { CategoryAxisNumberFormat = "0.0" }
        });

        string[] labels = drawing.Elements
            .OfType<OfficeDrawingText>()
            .Select(label => label.Text)
            .ToArray();

        Assert.Contains("1.0", labels);
        Assert.Contains("2.0", labels);
    }

    [Theory]
    [InlineData("1.5", "h", "12")]
    [InlineData("32", "m", "2")]
    [InlineData("32", "d", "1")]
    public void OfficeChartDrawingRenderer_UsesCustomSingleLetterCategoryDateFormats(
        string serial, string format, string expected) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { serial },
                new[] { new OfficeSeries("Actual", new[] { 1200D }) })) {
            Name = "Single letter date format",
            Title = "Single letter date format",
            Width = OfficeLength.Points(320D),
            Height = OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                ShowValueAxisLabels = false,
                CategoryAxisNumberFormat = format
            }
        });

        Assert.Contains(expected, drawing.Elements.OfType<OfficeDrawingText>()
            .Select(label => label.Text));
    }

    [Fact]
    public void OfficeChartDrawingRenderer_ScatterAxesIgnoreSkippedPointPairs() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "1", "999" },
                new[] {
                    new OfficeSeries("Points", new[] { 10D, double.NaN }) { XValues = new[] { 1D, 999D } }
                })) {
            Name = "Scatter skipped pairs",
            Title = "Scatter Skipped Pairs",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });

        string[] labels = drawing.Elements
            .OfType<OfficeDrawingText>()
            .Select(label => label.Text)
            .ToArray();

        Assert.DoesNotContain("999", labels);
        Assert.DoesNotContain("NaN", labels);
    }

    [Fact]
    public void OfficeChartDrawingRenderer_ClampsColumnBaselineToExplicitVisibleAxisRange() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Actual", new[] { 10D, 12D })
                })) {
            Name = "Visible axis minimum",
            Title = "Visible Axis Minimum",
            Width = global::OfficeIMO.OfficeLength.Points(320D),
            Height = global::OfficeIMO.OfficeLength.Points(190D),
            Layout = new OfficeChartLayout() { ShowLegend = false, VerticalAxisMinimum = 5D, VerticalAxisMaximum = 15D }
        });

        OfficeDrawingShape[] filledRectangles = drawing.Elements
            .OfType<OfficeDrawingShape>()
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.FillColor.HasValue)
            .ToArray();

        Assert.NotEmpty(filledRectangles);
        Assert.All(filledRectangles, shape => Assert.True(
            shape.Y + shape.Shape.Height <= drawing.Height,
            "Column bars should stay inside the drawing when the visible value-axis range excludes zero."));
    }

    [Fact]
    public void OfficeChartDrawingRenderer_RendersMixedBarAndColumnSeriesWithAxisAlignedColumns() {
        OfficeColor columnColor = OfficeColor.Parse("#2563EB");
        OfficeColor barColor = OfficeColor.Parse("#DC2626");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Columns", new[] { 10D, 12D }) {
                        Color = columnColor,
                        ShowMarkers = true,
                        ChartType = OfficeChartType.ColumnClustered
                    },
                    new OfficeSeries("Bars", new[] { 8D, 14D }) {
                        Color = barColor,
                        ShowMarkers = true,
                        ChartType = OfficeChartType.BarClustered
                    }
                })) {
            Name = "Mixed bar column",
            Title = "Mixed Bar Column",
            Width = global::OfficeIMO.OfficeLength.Points(340D),
            Height = global::OfficeIMO.OfficeLength.Points(220D),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });

        OfficeDrawingShape[] columnBars = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.FillColor == columnColor)
            .ToArray();
        OfficeDrawingShape[] axisAlignedBars = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.FillColor == barColor)
            .ToArray();

        Assert.NotEmpty(columnBars);
        Assert.NotEmpty(axisAlignedBars);
        Assert.All(columnBars, shape => Assert.True(shape.Shape.Height > shape.Shape.Width));
        Assert.All(axisAlignedBars, shape => Assert.True(shape.Shape.Height > shape.Shape.Width));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void OfficeChartDrawingRenderer_AlignsMixedLinePointsWithColumnCategoryCenters(bool reverseCategoryAxis) {
        OfficeColor columnColor = OfficeColor.Parse("#2563EB");
        OfficeColor lineColor = OfficeColor.Parse("#DC2626");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Columns", new[] { 10D, 12D, 14D }) {
                        Color = columnColor,
                        ShowMarkers = false,
                        ChartType = OfficeChartType.ColumnClustered
                    },
                    new OfficeSeries("Line", new[] { 6D, 6D, 6D }) {
                        Color = lineColor,
                        ShowMarkers = false,
                        ChartType = OfficeChartType.Line
                    }
                })) {
            Name = "Mixed column line",
            Title = "Mixed Column Line",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D),
            Layout = new OfficeChartLayout() { ShowLegend = false, ReverseCategoryAxis = reverseCategoryAxis }
        });

        OfficeDrawingShape[] columns = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle && shape.Shape.FillColor == columnColor)
            .OrderBy(shape => shape.X)
            .ToArray();
        OfficeDrawingShape[] lineSegments = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Line && shape.Shape.StrokeColor == lineColor)
            .OrderBy(shape => shape.X)
            .ToArray();

        Assert.Equal(3, columns.Length);
        Assert.Equal(2, lineSegments.Length);
        Assert.Equal(columns[0].X + columns[0].Shape.Width / 2D, lineSegments[0].X, 6);
        Assert.Equal(columns[2].X + columns[2].Shape.Width / 2D,
            lineSegments[1].X + lineSegments[1].Shape.Width, 6);
    }

    [Fact]
    public void OfficeChartDrawingRenderer_FiltersUnsupportedMixedScatterSeriesFromLegend() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2" },
                new[] {
                    new OfficeSeries("Columns", new[] { 10D, 12D }) {
                        ShowMarkers = true,
                        ChartType = OfficeChartType.ColumnClustered
                    },
                    new OfficeSeries("Scatter", new[] { 8D, 14D }) {
                        XValues = new[] { 1D, 2D },
                        ShowMarkers = true,
                        ChartType = OfficeChartType.Scatter
                    }
                })) {
            Name = "mixed-scatter-category-guard",
            Title = "Mixed Scatter Category Guard",
            Width = global::OfficeIMO.OfficeLength.Points(340D),
            Height = global::OfficeIMO.OfficeLength.Points(220D)
        });

        string[] text = drawing.Elements.OfType<OfficeDrawingText>().Select(label => label.Text).ToArray();

        Assert.Contains("Columns", text);
        Assert.DoesNotContain("Scatter", text);
    }

    [Fact]
    public void OfficeChartDrawingRenderer_UsesIndependentSecondaryValueAxisRange() {
        OfficeColor columnColor = OfficeColor.Parse("#2563EB");
        OfficeColor lineColor = OfficeColor.Parse("#DC2626");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
                new[] { "Q1", "Q2", "Q3" },
                new[] {
                    new OfficeSeries("Revenue", new[] { 100D, 150D, 200D }) {
                        Color = columnColor,
                        ShowMarkers = false,
                        ChartType = OfficeChartType.ColumnClustered
                    },
                    new OfficeSeries("Margin", new[] { 1D, 1.5D, 2D }) {
                        Color = lineColor,
                        ShowMarkers = true,
                        ChartType = OfficeChartType.Line,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                })) {
            Name = "Secondary axis",
            Title = "Secondary Axis",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });

        OfficeDrawingShape[] marginLines = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Line && shape.Shape.StrokeColor == lineColor)
            .ToArray();
        Assert.NotEmpty(marginLines);
        double verticalSpan = marginLines.Max(shape => shape.Y + shape.Shape.Height) -
                              marginLines.Min(shape => shape.Y);
        Assert.True(verticalSpan > 40D,
            "Secondary-axis line values should use their own 0-2 range rather than the primary 0-200 range.");
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), label => label.Text == "200");
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), label => label.Text == "2");
    }

    [Fact]
    public void OfficeChartDrawingRenderer_UsesIndependentSecondaryRangeForHorizontalBars() {
        OfficeColor primaryColor = OfficeColor.Parse("#2563EB");
        OfficeColor secondaryColor = OfficeColor.Parse("#DC2626");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered, new OfficeChartData(
                new[] { "North", "South" },
                new[] {
                    new OfficeSeries("Primary", new[] { 100D, 200D }) {
                        Color = primaryColor,
                        ShowMarkers = false,
                        ChartType = OfficeChartType.BarClustered
                    },
                    new OfficeSeries("Secondary", new[] { 1D, 2D }) {
                        Color = secondaryColor,
                        ShowMarkers = false,
                        ChartType = OfficeChartType.BarClustered,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                })) {
            Name = "Horizontal secondary axis",
            Title = "Horizontal Secondary Axis",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });

        OfficeDrawingShape[] secondaryBars = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle &&
                            shape.Shape.FillColor == secondaryColor)
            .ToArray();
        Assert.Equal(2, secondaryBars.Length);
        Assert.True(secondaryBars.Max(shape => shape.Shape.Width) > 100D,
            "Secondary horizontal bars should use their own 0-2 scale rather than the primary 0-200 scale.");
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), label => label.Text == "200");
        Assert.Contains(drawing.Elements.OfType<OfficeDrawingText>(), label => label.Text == "2");
    }

    [Fact]
    public void OfficeChartDrawingRenderer_UsesAssignedAxisRangeForScatterSeries() {
        OfficeColor primaryColor = OfficeColor.Parse("#2563EB");
        OfficeColor secondaryColor = OfficeColor.Parse("#DC2626");
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(
                new[] { "1", "2" },
                new[] {
                    new OfficeSeries("Primary", new[] { 0D, 100D }) {
                        XValues = new[] { 1D, 2D },
                        Color = primaryColor,
                        ShowMarkers = true,
                        ChartType = OfficeChartType.Scatter
                    },
                    new OfficeSeries("Secondary", new[] { 0D, 1D }) {
                        XValues = new[] { 1D, 2D },
                        Color = secondaryColor,
                        ShowMarkers = true,
                        ChartType = OfficeChartType.Scatter,
                        AxisGroup = OfficeChartAxisGroup.Secondary
                    }
                })) {
            Name = "Scatter axes",
            Title = "Scatter Axes",
            Width = global::OfficeIMO.OfficeLength.Points(360D),
            Height = global::OfficeIMO.OfficeLength.Points(220D),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });

        OfficeDrawingShape[] secondaryMarkers = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Ellipse &&
                            shape.Shape.FillColor == secondaryColor)
            .ToArray();
        Assert.Equal(2, secondaryMarkers.Length);
        double verticalSpan = secondaryMarkers.Max(shape => shape.Y) - secondaryMarkers.Min(shape => shape.Y);
        Assert.True(verticalSpan > 40D,
            "Secondary scatter values should use their own 0-1 range instead of the primary 0-100 range.");
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    public void AxisCrossingAtTheMaximumIsDrawnOverTheGridlineThere(OfficeChartType kind) {
        OfficeColor axis = OfficeColor.FromRgb(200, 20, 20), gridline = OfficeColor.FromRgb(20, 20, 200);
        bool bars = kind == OfficeChartType.BarClustered;
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("First", new[] { 5d, 10d }) })) {
            Width = OfficeLength.Points(480),
            Height = OfficeLength.Points(260),
            Style = new OfficeChartStyle { CategoryAxisColor = axis, ValueGridlineColor = gridline },
            Layout = new OfficeChartLayout {
                HorizontalAxisCrossingPosition = bars ? OfficeChartAxisCrossingPosition.AutoZero : OfficeChartAxisCrossingPosition.Maximum,
                VerticalAxisCrossingPosition = bars ? OfficeChartAxisCrossingPosition.Maximum : OfficeChartAxisCrossingPosition.AutoZero
            }
        });
        var lines = drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Line).ToList();
        int axisIndex = lines.FindIndex(shape => shape.Shape.StrokeColor == axis);
        int gridlineIndex = lines.FindIndex(shape => shape.Shape.StrokeColor == gridline
            && (bars ? Math.Abs(shape.X - lines[axisIndex].X) : Math.Abs(shape.Y - lines[axisIndex].Y)) < 0.01D);

        Assert.InRange(gridlineIndex, 0, axisIndex - 1);
    }
}
