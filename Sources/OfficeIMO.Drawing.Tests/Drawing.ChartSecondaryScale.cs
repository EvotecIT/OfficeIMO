using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartSecondaryScaleTests {
    [Fact]
    public void SecondaryOneSidedMaximumOutsideDataStillClipsItsLine() {
        OfficeColor primary = OfficeColor.Parse("#2A9D8F");
        OfficeColor secondary = OfficeColor.Parse("#D900AA");
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 1d, 2d }) { Color = primary },
            new OfficeSeries("Secondary", new[] { 10d, 20d }) {
                Color = secondary,
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowMarkers = false,
            SecondaryValueAxis = new OfficeChartValueAxisLayout(maximum: 5)
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        for (int y = 0; y < raster.Height; y++)
            for (int x = 0; x < raster.Width; x++)
                Assert.NotEqual(secondary, raster.GetPixel(x, y));
    }

    [Fact]
    public void ValueAxisLayout_RejectsInvalidNumericAndTickSettings() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartValueAxisLayout(minimum: double.NaN));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartValueAxisLayout(maximum: double.PositiveInfinity));
        Assert.Throws<ArgumentException>(() => new OfficeChartValueAxisLayout(minimum: 2, maximum: 1));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartValueAxisLayout(majorUnit: 0));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartValueAxisLayout(minorUnit: -1));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartValueAxisLayout(majorTickMark: (OfficeChartAxisTickMark)99));
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    public void ValueAxisTicks_KeepInsideOutsideAndCrossPositions(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A", "B" },
            new[] { new OfficeSeries("Values", new[] { 1d, 2d }) });
        bool horizontal = kind == OfficeChartType.BarClustered;
        double Position(OfficeChartAxisTickMark mark) {
            var layout = new OfficeChartLayout() {
                ShowLegend = false,
                HorizontalAxisMajorTickMark = horizontal ? mark : OfficeChartAxisTickMark.None,
                VerticalAxisMajorTickMark = horizontal ? OfficeChartAxisTickMark.None : mark
            };
            var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
                Width = global::OfficeIMO.OfficeLength.Points(360),
                Height = global::OfficeIMO.OfficeLength.Points(240),
                Layout = layout
            });
            var ticks = drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Line &&
                (horizontal ? shape.Shape.Width == 0 && shape.Shape.Height == 4 : shape.Shape.Width == 4 && shape.Shape.Height == 0)).ToArray();
            Assert.NotEmpty(ticks);
            return horizontal ? ticks[0].Y : ticks[0].X;
        }
        double inside = Position(OfficeChartAxisTickMark.Inside);
        double outside = Position(OfficeChartAxisTickMark.Outside);
        double cross = Position(OfficeChartAxisTickMark.Cross);
        Assert.Equal(horizontal ? 4 : -4, outside - inside, 8);
        Assert.Equal((inside + outside) / 2, cross, 8);
    }

    [Fact]
    public void SecondaryAxis_RendersItsOwnMajorAndMinorTicks() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 100d, 200d }),
            new OfficeSeries("Secondary", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        OfficeDrawing Render(OfficeChartAxisTickMark mark) {
            var layout = new OfficeChartLayout() {
                ShowLegend = false,
                SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum: 0, maximum: 4, majorUnit: 1, minorUnit: 0.5,
                    majorTickMark: mark, minorTickMark: mark)
            };
            return OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
                Width = global::OfficeIMO.OfficeLength.Points(360),
                Height = global::OfficeIMO.OfficeLength.Points(240),
                Layout = layout
            });
        }
        var without = Render(OfficeChartAxisTickMark.None);
        var with = Render(OfficeChartAxisTickMark.Outside);
        Assert.Equal(without.Shapes.Count + 9, with.Shapes.Count);
        var ticks = with.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.Width == 4 && shape.Shape.Height == 0).ToArray();
        Assert.Equal(9, ticks.Length);
        Assert.Single(ticks.Select(tick => tick.X).Distinct());
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnClustered)]
    [InlineData(OfficeChartType.BarClustered)]
    public void SecondaryAxis_RendersAutomaticMinorTicksWhenVisible(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 100d, 200d }),
            new OfficeSeries("Secondary", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = kind,
                AxisGroup = OfficeChartAxisGroup.Secondary
            } });
        int ShapeCount(OfficeChartAxisTickMark mark) {
            var layout = new OfficeChartLayout() {
                ShowLegend = false,
                SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum: 0, maximum: 4, majorUnit: 1,
                    minorTickMark: mark)
            };
            return OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
                Width = global::OfficeIMO.OfficeLength.Points(360),
                Height = global::OfficeIMO.OfficeLength.Points(240),
                Layout = layout
            }).Shapes.Count;
        }
        Assert.Equal(ShapeCount(OfficeChartAxisTickMark.None) + 16,
            ShapeCount(OfficeChartAxisTickMark.Outside));
    }

    [Fact]
    public void SecondaryScaleAndFormatRemainIndependentOfPrimaryAxis() {
        var primaryLayout = new OfficeChartLayout() {
            ShowLegend = false,
            VerticalAxisNumberFormat = "0.0",
            VerticalAxisMinimum = 0,
            VerticalAxisMaximum = 200
        };
        var layout = primaryLayout with { SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum: 0,
            maximum: 4, majorUnit: 1, numberFormat: "0%") };
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 100d, 200d }),
            new OfficeSeries("Secondary", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Name = "Scale",
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });
        var labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.Contains("200.0", labels);
        Assert.Contains("400%", labels);
        Assert.DoesNotContain("20000%", labels);
        Assert.Null(primaryLayout.SecondaryValueAxis);
        Assert.Null(OfficeChartLayout.Default.SecondaryValueAxis);
    }

    [Fact]
    public void MixedSecondarySeriesDoNotApplyPercentLabelsToAnOrdinaryAxis() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 5d, 6d }),
            new OfficeSeries("Share", new[] { 1d, 2d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.LineStacked100,
                AxisGroup = OfficeChartAxisGroup.Secondary
            },
            new OfficeSeries("Amount", new[] { 2d, 3d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var snapshot = new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                SecondaryValueAxis = new OfficeChartValueAxisLayout()
            }
        };
        var labels = OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>()
            .Select(text => text.Text).ToArray();
        Assert.Contains("3", labels);
        Assert.DoesNotContain(labels, label => label.Contains('%'));
    }

    [Fact]
    public void LogarithmicSecondaryAxisSpacesPowersEvenlyAndLabelsSourceValues() {
        OfficeColor secondary = OfficeColor.Parse("#D900AA");
        var data = new OfficeChartData(new[] { "A", "B", "C" }, new[] {
            new OfficeSeries("Primary", new[] { 1d, 2d, 3d }),
            new OfficeSeries("Secondary", new[] { 10d, 100d, 1000d }) {
                Color = secondary,
                ShowMarkers = false,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            SecondaryValueAxis = new OfficeChartValueAxisLayout().WithLogarithmicScale(10D)
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });

        // 10, 100 and 1000 are one power apart, so the line falls by the same height on each step.
        static IEnumerable<OfficeDrawingShape> Shapes(OfficeDrawing source) => source.Shapes.Concat(
            source.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => Shapes(group.Drawing)));
        double[] ys = Shapes(drawing).Where(shape => shape.Shape.StrokeColor == secondary && shape.Shape.Kind == OfficeShapeKind.Line)
            .SelectMany(shape => shape.Shape.Points.Select(point => Math.Round(shape.Y + point.Y, 6))).Distinct().OrderByDescending(y => y).ToArray();
        Assert.Equal(3, ys.Length);
        Assert.Equal(ys[0] - ys[1], ys[1] - ys[2], 3);
        string[] labels = drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        Assert.Contains("10", labels);
        Assert.Contains("100", labels);
    }

    [Theory]
    [InlineData(OfficeChartType.ColumnStacked100)]
    [InlineData(OfficeChartType.LineStacked100)]
    public void SecondarySharesOnALogarithmicAxisAreTheSameWithAndWithoutASeriesType(OfficeChartType type) {
        string own = Draw(type), inherited = Draw(null);

        Assert.Equal(own, inherited);

        string Draw(OfficeChartType? seriesType) => new OfficeChartSnapshot(type, new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("One", new[] { 1d, 3d }) { ChartType = seriesType },
            new OfficeSeries("Two", new[] { 3d, 1d }) { ChartType = seriesType },
            new OfficeSeries("Three", new[] { 5d, 20d }) { ChartType = seriesType, AxisGroup = OfficeChartAxisGroup.Secondary },
            new OfficeSeries("Four", new[] { 95d, 80d }) { ChartType = seriesType, AxisGroup = OfficeChartAxisGroup.Secondary }
        })) {
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = new OfficeChartLayout { SecondaryValueAxis = new OfficeChartValueAxisLayout().WithLogarithmicScale(10D) }
        } is var snapshot ? OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(snapshot)) : string.Empty;
    }

    [Fact]
    public void ReversedSecondaryAxisPutsItsMinimumAtTheTop() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 1d, 2d }),
            new OfficeSeries("Secondary", new[] { 40d, 50d }) {
                ShowMarkers = false,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum: 0, maximum: 50, majorUnit: 10).WithReversedScale(true)
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });

        OfficeDrawingText[] texts = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        OfficeDrawingText zero = Assert.Single(texts, text => text.Text == "0" && text.X > 300);
        OfficeDrawingText fifty = Assert.Single(texts, text => text.Text == "50");
        Assert.True(zero.Y < fifty.Y);
    }

    // Bounds within one power of the base plot as less than one major unit; the axis keeps its bounds as its ticks.
    [Theory]
    [InlineData(1D, 2D, new[] { "1", "2" })]
    [InlineData(1D, 100D, new[] { "1", "10", "100" })]
    public void LogarithmicAxesDrawBoundsWithinOnePower(double minimum, double maximum, string[] expected) {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Primary", new[] { 1.2d, 1.8d }),
            new OfficeSeries("Secondary", new[] { 1.5d, 1.9d }) {
                ShowMarkers = true,
                ChartType = OfficeChartType.Line,
                AxisGroup = OfficeChartAxisGroup.Secondary
            }
        });
        var secondary = new OfficeChartLayout() {
            ShowLegend = false,
            SecondaryValueAxis = new OfficeChartValueAxisLayout(minimum, maximum).WithLogarithmicScale(10D)
        };
        var primary = new OfficeChartLayout() {
            ShowLegend = false,
            VerticalAxisMinimum = minimum,
            VerticalAxisMaximum = maximum,
            HorizontalAxisLogBase = null,
            VerticalAxisLogBase = 10D
        };
        foreach ((OfficeChartLayout layout, bool right) in new[] { (secondary, true), (primary, false) }) {
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, data) {
                Width = global::OfficeIMO.OfficeLength.Points(360),
                Height = global::OfficeIMO.OfficeLength.Points(240),
                Layout = layout
            });
            // Only the labels beside the logarithmic axis: the secondary axis is on the right, the primary on the left.
            double[] labels = drawing.Elements.OfType<OfficeDrawingText>().Where(text => right ? text.X > 180D : text.X + text.Width < 180D)
                .Select(text => double.TryParse(text.Text, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double value) ? value : double.NaN)
                .Where(value => !double.IsNaN(value)).OrderBy(value => value).ToArray();
            Assert.Equal(expected.Select(label => double.Parse(label, System.Globalization.CultureInfo.InvariantCulture)), labels);
        }
    }
}
