using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartRadialLayoutTests {
    [Fact]
    public void NamesAroundARadarAreWrittenWhole() {
        string[] names = { "12/01/2024", "12/10/2024", "12/20/2024", "12/24/2024", "12/28/2024", "12/31/2024" };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar,
            new OfficeChartData(names, new[] { new OfficeSeries("Values", new[] { 2D, 9D, 3D, 8D, 1D, 6D }) })) {
            Width = OfficeLength.Points(420), Height = OfficeLength.Points(300)
        });

        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);

        Assert.All(names, name => Assert.Contains(">" + name + "<", svg));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie, false)]
    [InlineData(OfficeChartType.Pie, true)]
    [InlineData(OfficeChartType.Doughnut, false)]
    [InlineData(OfficeChartType.Doughnut, true)]
    public void EmptyOutsideLabelSelectionKeepsCompactRadialGeometry(
        OfficeChartType kind, bool filtered) {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 2d, 1d })
        });
        var plain = new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(140),
            Height = global::OfficeIMO.OfficeLength.Points(120),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        };
        var emptyOutside = new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(140),
            Height = global::OfficeIMO.OfficeLength.Points(120),
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                ShowDataLabels = true,
                ShowDataLabelCategoryNames = filtered,
                DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd,
                DataLabelSeriesIndexes = filtered ? Array.Empty<int>() : null
            }
        };
        OfficeDrawing expected = OfficeChartDrawingRenderer.Render(plain);
        OfficeDrawing actual = OfficeChartDrawingRenderer.Render(emptyOutside);
        Assert.Equal(expected.Shapes.Select(shape => (shape.X, shape.Y,
                shape.Shape.Width, shape.Shape.Height)),
            actual.Shapes.Select(shape => (shape.X, shape.Y,
                shape.Shape.Width, shape.Shape.Height)));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void FiniteExtremeSlicesKeepGeometryAndPercentLabels(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 1e308, 1e308 })
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelPercentages = true
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(360),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });
        OfficeDrawingShape[] slices = ChartSliceGeometry.Slices(drawing);
        Assert.Equal(2, slices.Length);
        Assert.All(slices, slice => Assert.True(slice.Shape.Width > 50D &&
            slice.Shape.Height > 50D, "Each equal finite slice should cover half the radial plot."));
        Assert.Equal(2, drawing.Elements.OfType<OfficeDrawingText>()
            .Count(label => label.Text == "50%"));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void OutsideValueLabelsPaintInTheirFrames(OfficeChartType kind) {
        OfficeColor ink = OfficeColor.Parse("#ED05AF");
        var data = new OfficeChartData(new[] { "Healthy", "Risk", "Watch" }, new[] {
            new OfficeSeries("Count", new[] { 3d, 2d, 3d })
        });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(450),
            Height = global::OfficeIMO.OfficeLength.Points(195),
            Style = new OfficeChartStyle() { DataLabelTextColor = ink },
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                ShowDataLabels = true,
                ShowDataLabelValues = true,
                DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
            }
        });
        OfficeDrawingText[] labels = drawing.Elements.OfType<OfficeDrawingText>()
            .Where(text => text.Text == "2" || text.Text == "3").ToArray();
        Assert.Equal(3, labels.Length);
        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing, 1D, OfficeColor.White);
        foreach (OfficeDrawingText label in labels) {
            bool painted = false;
            for (int y = Math.Max(0, (int)Math.Floor(label.Y));
                y < Math.Min(image.Height, (int)Math.Ceiling((label.Y + label.Height))); y++) {
                for (int x = Math.Max(0, (int)Math.Floor(label.X));
                    x < Math.Min(image.Width, (int)Math.Ceiling((label.X + label.Width))); x++) {
                    OfficeColor pixel = image.GetPixel(x, y);
                    if (pixel.R - pixel.G > 40 && pixel.B - pixel.G > 30) painted = true;
                }
            }
            Assert.True(painted, $"Value label {label.Text} must paint inside its frame.");
        }
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void OutsideLabelsUseLeadersAndDoNotOverlapOnEitherSide(OfficeChartType kind) {
        string[] categories = Enumerable.Range(0, 12).Select(index => $"Cat{index}").ToArray();
        var data = new OfficeChartData(categories, new[] {
            new OfficeSeries("Values", Enumerable.Repeat(1d, categories.Length).ToArray())
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(420),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Layout = layout
        });
        OfficeDrawingText[] labels = drawing.Elements.OfType<OfficeDrawingText>()
            .Where(text => text.Text.StartsWith("Cat", StringComparison.Ordinal)).ToArray();
        Assert.Equal(categories.Length, labels.Length);
        Assert.Equal(categories.Length * 2, drawing.Shapes.Count(shape =>
            shape.Shape.Kind == OfficeShapeKind.Line));
        Assert.True(drawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Line &&
            shape.Shape.Height < .01D) >= categories.Length);
        foreach (OfficeDrawingText label in labels) {
            Assert.InRange(label.X, 0, drawing.Width - label.Width);
            Assert.InRange(label.Y, 0, drawing.Height - label.Height);
        }
        double centerX = drawing.Width / 2D;
        foreach (OfficeDrawingText[] side in new[] {
            labels.Where(label => label.X + label.Width / 2D < centerX).OrderBy(label => label.Y).ToArray(),
            labels.Where(label => label.X + label.Width / 2D >= centerX).OrderBy(label => label.Y).ToArray()
        })
            for (int index = 1; index < side.Length; index++)
                Assert.True(side[index].Y >= side[index - 1].Y + side[index - 1].Height + 1D);
    }

    [Fact]
    public void OutsideLabelsShrinkPieBeforeEnteringLabelGutters() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 1d })
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, data) {
            Width = global::OfficeIMO.OfficeLength.Points(200),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });
        OfficeDrawingText[] labels = drawing.Elements.OfType<OfficeDrawingText>()
            .Where(text => text.Text is "A" or "B").ToArray();
        Assert.Equal(2, labels.Length);
        OfficeDrawingShape[] slices = ChartSliceGeometry.Slices(drawing);
        double left = slices.SelectMany(slice => ChartSliceGeometry.Vertices(slice.Shape).Select(point => slice.X + point.X)).Min();
        double right = slices.SelectMany(slice => ChartSliceGeometry.Vertices(slice.Shape).Select(point => slice.X + point.X)).Max();
        Assert.Contains(labels, label => label.X + label.Width < left);
        Assert.Contains(labels, label => label.X > right);
    }

    [Fact]
    public void LongOutsideLabelsUseTheRoomOfTheChartOrAreReported() {
        string[] names = { "Northern sales region", "South" };
        foreach (double width in new[] { 480D, 190D }) {
            var diagnostics = new List<OfficeDiagnostic>();
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie,
                new OfficeChartData(names, new[] { new OfficeSeries("Values", new[] { 1d, 1d }) })) {
                Name = "Regions",
                Width = global::OfficeIMO.OfficeLength.Points(width),
                Height = global::OfficeIMO.OfficeLength.Points(200),
                Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelCategoryNames = true, ShowDataLabelValues = false,
                    DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd }
            }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics);
            bool wide = width == 480D;
            Assert.Equal(wide ? 2 : 1, Labels(drawing, names).Count());
            Assert.All(Labels(drawing, names), label => Assert.InRange(label.X + label.Width, label.Width, drawing.Width));
            Assert.Equal(!wide, diagnostics.Any(item => item.Message.Contains("left out")));
        }
    }

    [Fact]
    public void OutsideLabelsMovedInsideAreLeftOutOnlyWhenTheirSliceIsTooSmall() {
        string[] names = { "East", "The region with a very long name" };
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(names, new[] { new OfficeSeries("Values", new[] { 1D, 1D }) })) {
                Width = global::OfficeIMO.OfficeLength.Points(140),
                Height = global::OfficeIMO.OfficeLength.Points(140),
                Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelCategoryNames = true, ShowDataLabelValues = false,
                    DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd }
            }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics);
        Assert.Equal("East", Assert.Single(Labels(drawing, names)).Text);
        Assert.Contains(diagnostics, item => item.Message.Contains("left out"));

        // A large pie that reaches the edges of the chart has no room beside it, but plenty inside.
        diagnostics.Clear();
        drawing = OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(names, new[] { new OfficeSeries("Values", new[] { 1D, 1D }) })) {
                Width = global::OfficeIMO.OfficeLength.Points(900),
                Height = global::OfficeIMO.OfficeLength.Points(900),
                Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelCategoryNames = true, ShowDataLabelValues = false,
                    DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd,
                    PlotAreaLayout = new OfficeChartManualLayout(0.05D, 0.05D, 0.9D, 0.9D) }
            }, new OfficeChartRenderOptions(), diagnostics);
        Assert.Equal(2, Labels(drawing, names).Count());
        Assert.DoesNotContain(diagnostics, item => item.Message.Contains("left out"));

        // A thin slice along the horizontal has room to the right, but its label would reach into the next one.
        diagnostics.Clear();
        drawing = OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(OfficeChartType.Pie, new OfficeChartData(names, new[] { new OfficeSeries("Values", new[] { 0.5D, 99.5D }) })) {
                Width = global::OfficeIMO.OfficeLength.Points(900),
                Height = global::OfficeIMO.OfficeLength.Points(900),
                RadialLayout = new OfficeChartRadialLayout(90),
                Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelCategoryNames = true, ShowDataLabelValues = false,
                    DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd,
                    PlotAreaLayout = new OfficeChartManualLayout(0.05D, 0.05D, 0.9D, 0.9D) }
            }, new OfficeChartRenderOptions(), diagnostics);
        Assert.Equal(names[1], Assert.Single(Labels(drawing, names)).Text);
        Assert.Contains(diagnostics, item => item.Message.Contains("left out"));
    }

    [Fact]
    public void OutsideLabelsThatDoNotFitTheCanvasAreLeftOutAndReported() {
        string[] categories = Enumerable.Range(0, 30).Select(index => $"Item{index}").ToArray();
        var data = new OfficeChartData(categories, new[] {
            new OfficeSeries("Values", Enumerable.Repeat(1d, categories.Length).ToArray())
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
        };
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(OfficeChartType.Pie, data) {
                Name = "Items",
                Width = global::OfficeIMO.OfficeLength.Points(300),
                Height = global::OfficeIMO.OfficeLength.Points(100),
                Layout = layout
            }, null, diagnostics);
        OfficeDrawingText[] labels = Labels(drawing, categories).ToArray();
        Assert.InRange(labels.Length, 1, categories.Length - 1);
        Assert.All(labels, label => Assert.InRange(label.Y, 0D, drawing.Height - label.Height));
        Assert.Contains(diagnostics, item => item.Message.Contains("left out"));
    }

    [Fact]
    public void MultiRingOutsideLabelsRequireLeadersToBeDisabled() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Inner", new[] { 1d, 2d }),
            new OfficeSeries("Outer", new[] { 2d, 1d })
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
        };
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
            Width = global::OfficeIMO.OfficeLength.Points(420),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Layout = layout
        };
        Assert.Throws<NotSupportedException>(() => OfficeChartDrawingRenderer.Render(snapshot));
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
            Width = global::OfficeIMO.OfficeLength.Points(420),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Layout = layout with { ShowDataLabelLeaderLines = false }
        });
        Assert.Equal(4, drawing.Elements.OfType<OfficeDrawingText>()
            .Count(text => text.Text is "A" or "B"));
    }

    [Fact]
    public void MultiRingOutsideLabelsAllowLeadersWhenOnlyOuterRingIsLabeled() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Inner", new[] { 1d, 2d }),
            new OfficeSeries("Outer", new[] { 2d, 1d })
        });
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd,
            DataLabelSeriesIndexes = new[] { 1 }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
            Width = global::OfficeIMO.OfficeLength.Points(420),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Layout = layout
        });
        Assert.Equal(4, drawing.Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Line));
    }

    [Fact]
    public void OutsideLabelsUsePaintedChartBackgroundForContrast() {
        var data = new OfficeChartData(new[] { "A", "B" }, new[] {
            new OfficeSeries("Values", new[] { 1d, 1d })
        });
        var style = new OfficeChartStyle() {
            BackgroundColor = OfficeColor.White,
            PlotAreaBackgroundColor = OfficeColor.Black
        };
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Pie, data) {
            Width = global::OfficeIMO.OfficeLength.Points(420),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Style = style,
            Layout = layout
        });
        Assert.All(drawing.Elements.OfType<OfficeDrawingText>()
            .Where(text => text.Text is "A" or "B"), text => Assert.Equal(OfficeColor.Black, text.Color));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    [InlineData(OfficeChartType.Radar)]
    public void SmallAuthoredCanvas_KeepsRadialGeometryInsideTheFrame(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A", "B", "C" },
            new[] { new OfficeSeries("Values", new[] { 3d, 4d, 5d }) });
        var drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
            Width = global::OfficeIMO.OfficeLength.Points(90),
            Height = global::OfficeIMO.OfficeLength.Points(30),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        }, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false });
        var polygons = drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Polygon || ChartSliceGeometry.IsSlice(shape)).ToArray();
        Assert.NotEmpty(polygons);
        foreach (var polygon in polygons)
            foreach (var point in ChartSliceGeometry.Vertices(polygon.Shape)) {
                Assert.InRange(polygon.X + point.X, -0.000001, 90.000001);
                Assert.InRange(polygon.Y + point.Y, -0.000001, 30.000001);
            }
    }

    [Theory]
    [InlineData(10)]
    [InlineData(50)]
    [InlineData(90)]
    public void RadialGeometry_HoleMatchesPercentageAndLabelAnchorStaysOnRing(int hole) {
        var data = new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Status", new[] { 7d }) });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
            Name = "Status",
            Width = global::OfficeIMO.OfficeLength.Points(400),
            Height = global::OfficeIMO.OfficeLength.Points(400),
            Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true },
            RadialLayout = new OfficeChartRadialLayout(90, hole)
        });
        OfficeDrawingShape ring = Assert.Single(drawing.Shapes, ChartSliceGeometry.IsSlice);
        double centerX = ring.X + ring.Shape.Width / 2;
        double centerY = ring.Y + ring.Shape.Height / 2;
        double Radius(OfficePoint point) => Math.Sqrt(Math.Pow(ring.X + point.X - centerX, 2) + Math.Pow(ring.Y + point.Y - centerY, 2));
        double outer = ChartSliceGeometry.Vertices(ring.Shape).Max(Radius);
        double inner = ChartSliceGeometry.Vertices(ring.Shape).Min(Radius);
        Assert.Equal(hole / 100d, inner / outer, 8);
        OfficePoint first = ChartSliceGeometry.Vertices(ring.Shape)[0];
        Assert.Equal(centerX + outer, ring.X + first.X, 8);
        Assert.Equal(centerY, ring.Y + first.Y, 8);
        OfficeDrawingText label = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "7");
        double labelRadius = Math.Sqrt(Math.Pow(label.X + label.Width / 2 - centerX, 2) + Math.Pow(label.Y + label.Height / 2 - centerY, 2));
        Assert.InRange(labelRadius, inner, outer);
        Assert.Equal((inner + outer) / 2, labelRadius, 8);
    }

    [Fact]
    public void RadialGeometry_FirstSeriesIsInnermostAndRingsMeetWithoutGaps() {
        var data = new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("Inner", new[] { 1d }) { Color = OfficeColor.Parse("#FF0000") },
            new OfficeSeries("Outer", new[] { 1d }) { Color = OfficeColor.Parse("#0000FF") }
        });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, data) {
            Name = "Rings",
            Width = global::OfficeIMO.OfficeLength.Points(400),
            Height = global::OfficeIMO.OfficeLength.Points(400),
            Layout = new OfficeChartLayout() { ShowLegend = false },
            RadialLayout = new OfficeChartRadialLayout(doughnutHolePercent: 50)
        });
        var rings = ChartSliceGeometry.Slices(drawing);
        Assert.Equal(2, rings.Length);
        Assert.Equal(OfficeColor.Parse("#FF0000"), rings[0].Shape.FillColor);
        Assert.Equal(OfficeColor.Parse("#0000FF"), rings[1].Shape.FillColor);
        double[] Radii(OfficeDrawingShape ring) {
            double cx = ring.Shape.Width / 2, cy = ring.Shape.Height / 2;
            return ChartSliceGeometry.Vertices(ring.Shape).Select(p => Math.Sqrt(Math.Pow(p.X - cx, 2) + Math.Pow(p.Y - cy, 2))).ToArray();
        }
        Assert.Equal(Radii(rings[0]).Max(), Radii(rings[1]).Min(), 8);
        Assert.Equal(0.5, Radii(rings[0]).Min() / Radii(rings[1]).Max(), 8);
    }

    [Fact]
    public void RadialGeometry_RejectsValuesOutsideNativeContract() {
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartRadialLayout(-1));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartRadialLayout(361));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartRadialLayout(doughnutHolePercent: 9));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartRadialLayout(doughnutHolePercent: 91));
    }

    // Excel 16 reference: a 480 x 288 pt chart whose plot area is placed at 12.5%/10% with half the chart's size
    // (60, 28.8, 240 x 144 pt) draws the pie, doughnut and inner radar web as a 144 pt circle centred at (180, 100.8).
    [Theory]
    [InlineData(OfficeChartType.Pie, OfficeChartLayoutTarget.Inner)]
    [InlineData(OfficeChartType.Pie, OfficeChartLayoutTarget.Outer)]
    [InlineData(OfficeChartType.Doughnut, OfficeChartLayoutTarget.Inner)]
    public void PlacedPlotAreaCentresThePieOnItsShorterSide(OfficeChartType kind, OfficeChartLayoutTarget target) {
        OfficeDrawing drawing = RenderPlaced(kind, new OfficeChartLayout() { ShowLegend = false }, Placed(target));

        // A pie has no axis labels, so both targets give the same square, centred in the wider rectangle.
        OfficePoint[] points = PolygonPoints(drawing).ToArray();
        Assert.Equal(108D, points.Min(point => point.X), 1);
        Assert.Equal(252D, points.Max(point => point.X), 1);
        Assert.Equal(28.8D, points.Min(point => point.Y), 1);
        Assert.Equal(172.8D, points.Max(point => point.Y), 1);
    }

    [Theory]
    [InlineData(OfficeChartLayoutTarget.Inner)]
    [InlineData(OfficeChartLayoutTarget.Outer)]
    public void PlacedPlotAreaBoundsTheRadarWebOrItsLabels(OfficeChartLayoutTarget target) {
        OfficeDrawing drawing = RenderPlaced(OfficeChartType.Radar, new OfficeChartLayout() { ShowLegend = false }, Placed(target));

        OfficePoint[] web = PolygonPoints(drawing).ToArray();
        OfficePoint top = web.OrderBy(point => point.Y).First();
        Assert.Equal(180D, top.X, 1);
        if (target == OfficeChartLayoutTarget.Inner) {
            // The inner rectangle is the web itself: its top vertex touches the top edge and the radius is half the shorter side.
            Assert.Equal(28.8D, top.Y, 1);
            Assert.Equal(100.8D + 72D * Math.Cos(Math.PI / 5D), web.Max(point => point.Y), 1);
        } else {
            // The outer rectangle also holds the category labels, so the web is smaller and the labels stay inside.
            Assert.True(top.Y > 40D, $"The web top {top.Y} leaves no room for its label.");
            Assert.All(Labels(drawing, Categories), label => {
                Assert.InRange(label.X, 60D - Edge, 300D - label.Width + Edge);
                Assert.InRange(label.Y, 28.8D - Edge, 172.8D - label.Height + Edge);
            });
        }
    }

    [Fact]
    public void OuterRadarRectangleHoldsItsSideCategoryLabels() {
        // A square 144 pt rectangle at (60, 28.8); the left and right labels are the widest reach.
        string[] compass = { "North", "12/01/2024", "South", "12/10/2024" };
        var square = new OfficeChartManualLayout(0.125D, 0.1D, 0.3D, 0.5D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(compass, new[] { new OfficeSeries("Values", new[] { 3d, 2d, 4d, 1d }) })) {
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(288),
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                PlotAreaLayout = square,
                TitleLayout = null,
                LegendLayout = null
            }
        });

        Assert.Equal(compass.Length, Labels(drawing, compass).Count());
        Assert.All(Labels(drawing, compass), label => {
            Assert.InRange(label.X, 60D - Edge, 204D - label.Width + Edge);
            Assert.InRange(label.Y, 28.8D - Edge, 172.8D - label.Height + Edge);
        });
    }

    [Fact]
    public void OuterRadarRectangleHoldsItsValueLabelsWithoutCategoryLabels() {
        // The outermost ring's value label is centred on the top of the web.
        var square = new OfficeChartManualLayout(0.125D, 0.1D, 0.3D, 0.5D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(new[] { "North", "East", "South", "West" }, new[] { new OfficeSeries("Values", new[] { 3d, 2d, 4d, 1d }) })) {
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(288),
            Layout = new OfficeChartLayout() {
                AxisLabelFontSize = OfficeLength.Points(7D),
                ShowLegend = false,
                ShowCategoryAxisLabels = false,
                PlotAreaLayout = square,
                TitleLayout = null,
                LegendLayout = null
            }
        });

        OfficeDrawingText[] labels = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        Assert.NotEmpty(labels);
        Assert.All(labels, label => Assert.InRange(label.Y, 28.8D - Edge, 172.8D - label.Height + Edge));
    }

    [Fact]
    public void OuterRadarRectangleTooSmallForItsLabelsIsDrawnAndReported() {
        // Value labels start just right of the centre and are 42 pt wide; a 72 pt wide area cannot hold them.
        AssertDrawnAndReported(OfficeChartType.Radar, new OfficeChartLayout() {
            ShowLegend = false,
            ShowCategoryAxisLabels = false,
            PlotAreaLayout = new OfficeChartManualLayout(0.4D, 0.1D, 0.15D, 0.6D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge)
        }, "axis labels");
        AssertDrawnAndReported(OfficeChartType.Radar, new OfficeChartLayout() {
            ShowLegend = false,
            PlotAreaLayout = new OfficeChartManualLayout(0.4D, 0.4D, 0.1D, 0.1D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge)
        }, "axis labels");
    }

    [Fact]
    public void PlacedOverlayLegendWithoutASizeKeepsItsAutomaticWidth() {
        // Only the position is given, so the legend keeps the width it would have beside the plot.
        var legend = new OfficeChartManualLayout(0.7D, 0.3D, xMode: OfficeChartLayoutMode.Edge, yMode: OfficeChartLayoutMode.Edge);
        var layout = new OfficeChartLayout() { LegendPosition = OfficeChartLegendPosition.Right, OverlayLegend = true };
        OfficeDrawing drawing = RenderPlaced(OfficeChartType.Pie, layout, null, legend);

        Assert.Equal(Categories.Length, Labels(drawing, Categories).Count());
        Assert.All(Labels(drawing, Categories), label => Assert.True(label.X >= 336D, $"{label.Text} starts at {label.X}."));
    }

    [Fact]
    public void PlacedLegendListsRadialCategoriesInItsRectangle() {
        var legend = new OfficeChartManualLayout(0.05D, 0.6D, 0.3D, 0.3D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge);
        OfficeDrawing drawing = RenderPlaced(OfficeChartType.Pie, new OfficeChartLayout(), null, legend);

        // Excel puts this legend at (24, 172.8) with a 144 x 86.4 pt box; the right-hand column stays empty.
        Assert.All(Labels(drawing, Categories), label => {
            Assert.InRange(label.X, 24D, 168D);
            Assert.InRange(label.Y, 172.8D, 259.2D);
        });
    }

    [Fact]
    public void PlacedPieKeepsItsSizeAndPutsOutsideLabelsBesideIt() {
        var layout = new OfficeChartLayout() {
            ShowLegend = false,
            ShowDataLabels = true,
            ShowDataLabelCategoryNames = true,
            DataLabelPosition = OfficeChartDataLabelPosition.OutsideEnd
        };
        OfficeDrawing drawing = RenderPlaced(OfficeChartType.Pie, layout, Placed(OfficeChartLayoutTarget.Inner));

        OfficePoint[] points = PolygonPoints(drawing).ToArray();
        Assert.Equal(144D, points.Max(point => point.X) - points.Min(point => point.X), 1);
        Assert.All(Labels(drawing, Categories), label =>
            Assert.True(label.X + label.Width < 108D || label.X > 252D, $"{label.Text} overlaps the pie."));

        // Moved to the left edge the pie leaves no room for its left labels, so they go into the slices.
        AssertDrawnAndReported(OfficeChartType.Pie, layout with {
            PlotAreaLayout = new OfficeChartManualLayout(0D, 0.1D, 0.5D, 0.5D, OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge)
        }, "inside them");
    }

    private static void AssertDrawnAndReported(OfficeChartType kind, OfficeChartLayout layout, string message) {
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(Categories, new[] { new OfficeSeries("Values", new[] { 3d, 2d, 4d, 1d, 5d }) })) {
            Name = "Placed",
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(288),
            Layout = layout
        }, null, diagnostics);
        Assert.NotEmpty(drawing.Elements.OfType<OfficeDrawingText>());
        Assert.Contains(diagnostics, item => item.Message.Contains(message));
    }

    // Labels may touch the rectangle's edge; allow for rounding there.
    private const double Edge = 1E-9;

    private static readonly string[] Categories = { "Alpha", "Beta", "Gamma", "Delta", "Epsilon" };

    private static OfficeChartManualLayout Placed(OfficeChartLayoutTarget target) => new(0.125D, 0.1D, 0.5D, 0.5D,
        OfficeChartLayoutMode.Edge, OfficeChartLayoutMode.Edge, target: target);

    private static OfficeDrawing RenderPlaced(OfficeChartType kind, OfficeChartLayout layout, OfficeChartManualLayout? plotArea,
        OfficeChartManualLayout? legend = null) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(Categories, new[] { new OfficeSeries("Values", new[] { 30d, 20d, 25d, 15d, 10d }) })) {
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(288),
            Layout = layout with { PlotAreaLayout = plotArea, TitleLayout = null, LegendLayout = legend }
        });

    private static IEnumerable<OfficePoint> PolygonPoints(OfficeDrawing drawing) => drawing.Shapes
        .Where(shape => shape.Shape.Kind == OfficeShapeKind.Polygon || ChartSliceGeometry.IsSlice(shape))
        .SelectMany(shape => ChartSliceGeometry.Vertices(shape.Shape).Select(point => new OfficePoint(shape.X + point.X, shape.Y + point.Y)));

    [Fact]
    public void LongNumbersOfAHorizontalAxisDoNotOverlap() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.BarClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("Values", new[] { 250_000_000D }) })) {
            Width = OfficeLength.Points(400), Height = OfficeLength.Points(240),
            Layout = new OfficeChartLayout() {
                ShowLegend = false, AxisLabelFontSize = OfficeLength.Points(20D), HorizontalAxisNumberFormat = "0",
                HorizontalAxisMinimum = 100_000_000D, HorizontalAxisMaximum = 300_000_000D, HorizontalAxisMajorUnit = 100_000_000D
            }
        });

        OfficeDrawingText[] labels = Labels(drawing, new[] { "100000000", "200000000", "300000000" }).OrderBy(label => label.X).ToArray();
        Assert.Equal(3, labels.Length);
        for (int i = 1; i < labels.Length; i++) Assert.True(labels[i - 1].X + labels[i - 1].Width <= labels[i].X + Edge);
    }

    private static IEnumerable<OfficeDrawingText> Labels(OfficeDrawing drawing, IEnumerable<string> texts) {
        OfficeDrawingText[] labels = drawing.Elements.OfType<OfficeDrawingText>().Where(text => texts.Contains(text.Text)).ToArray();
        Assert.NotEmpty(labels);
        return labels;
    }
}
