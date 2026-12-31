using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class DrawingChartPointStylesTests {
    [Fact]
    public void RadarHonorsIndependentGridlineAndCategoryLabelVisibility() {
        OfficeColor categoryGrid = OfficeColor.Parse("#B900D0");
        OfficeColor valueGrid = OfficeColor.Parse("#0077AA");
        var series = new OfficeSeries("Values", new[] { 1d, 2d, 3d }) {
            ShowMarkers = false,
            ConnectLine = false
        };
        OfficeChartSnapshot Snapshot(bool category, bool value, bool labels) => new OfficeChartSnapshot(OfficeChartType.Radar, new OfficeChartData(new[] { "A", "B", "C" }, new[] { series })) {
            Width = OfficeLength.Points(320),
            Height = OfficeLength.Points(240),
            Style = new OfficeChartStyle() {
                CategoryGridlineColor = categoryGrid,
                ValueGridlineColor = valueGrid,
                ShowCategoryGridlines = category,
                ShowValueGridlines = value
            },
            Layout = new OfficeChartLayout() { ShowLegend = false, ShowCategoryAxisLabels = labels }
        };
        OfficeDrawing hidden = OfficeChartDrawingRenderer.Render(Snapshot(false, false, false));
        Assert.DoesNotContain(hidden.Shapes, shape => shape.Shape.StrokeColor == categoryGrid || shape.Shape.StrokeColor == valueGrid);
        Assert.DoesNotContain(hidden.Elements.OfType<OfficeDrawingText>(), item => item.Text is "A" or "B" or "C");
        OfficeDrawing visible = OfficeChartDrawingRenderer.Render(Snapshot(true, true, true));
        Assert.Contains(visible.Shapes, shape => shape.Shape.StrokeColor == categoryGrid);
        Assert.Contains(visible.Shapes, shape => shape.Shape.StrokeColor == valueGrid);
        Assert.Contains(visible.Elements.OfType<OfficeDrawingText>(), item => item.Text == "A");
    }

    [Fact]
    public void DoughnutLegendUsesTheFirstRenderableRingWhenOnlyInnerRingHasPointStyles() {
        var outer = new OfficeSeries("Outer", new[] { 3d, 2d }) { Color = OfficeColor.Parse("#1845A3") };
        var inner = new OfficeSeries("Inner", new[] { 4d, 1d }) {
            PointStyles = new OfficeChartPointStyle?[] {
                new(fillColor: OfficeColor.Parse("#D02020")), null
            }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Doughnut, new OfficeChartData(new[] { "A", "B" }, new[] { outer, inner })) {
            Width = global::OfficeIMO.OfficeLength.Points(480),
            Height = global::OfficeIMO.OfficeLength.Points(300),
            Layout = new OfficeChartLayout() { ShowLegend = true }
        });
        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("#1845A3", svg, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("#D02020", svg, StringComparison.OrdinalIgnoreCase);
        var legend = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == "A");
        Assert.Contains(drawing.Shapes, shape => shape.Y <= legend.Y + legend.Height &&
            shape.Y + shape.Shape.Height >= legend.Y && shape.Shape.FillColor == OfficeColor.Parse("#1845A3"));
    }

    [Theory]
    [InlineData(OfficeChartType.Line)]
    [InlineData(OfficeChartType.Pie)]
    public void LegendWidthRespectsConfiguredChartRatio(OfficeChartType kind) {
        var data = new OfficeChartData(new[] { "A long category", "B" },
            new[] { new OfficeSeries("A long series name", new[] { 3d, 2d }) });
        var layout = new OfficeChartLayout() { SeriesLegendWidthRatio = 0.1, CategoryLegendWidthRatio = 0.1 };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, data) {
            Name = "Legend",
            Width = global::OfficeIMO.OfficeLength.Points(400),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = layout
        });
        string name = kind == OfficeChartType.Pie ? "A long category" : "A long series name";
        OfficeDrawingText legend = Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(), text => text.Text == name);
        Assert.True(legend.Width < 40, $"Legend text width {legend.Width} exceeds the 40-point legend budget.");
    }

    [Theory]
    [InlineData(OfficeChartType.Pie, false)]
    [InlineData(OfficeChartType.Pie, true)]
    [InlineData(OfficeChartType.Doughnut, false)]
    [InlineData(OfficeChartType.Doughnut, true)]
    public void PointStyles_UnfilledSliceLabelsContrastWithTheVisibleBackground(OfficeChartType kind, bool dark) {
        OfficeColor background = dark ? OfficeColor.Black : OfficeColor.White;
        var series = new OfficeSeries("Results", new[] { 7d, 0d }) {
            PointStyles = new OfficeChartPointStyle?[] { new(noFill: true), null }
        };
        OfficeDrawing Draw(OfficeColor? labelColor = null) => OfficeChartDrawingRenderer.Render(
            new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B" }, new[] { series })) {
                Name = "Results",
                Width = global::OfficeIMO.OfficeLength.Points(640),
                Height = global::OfficeIMO.OfficeLength.Points(360),
                Style = new OfficeChartStyle() {
                    BackgroundColor = OfficeChartValues.Or(background, OfficeChartStyle.Default.BackgroundColor),
                    DataLabelTextColor = labelColor
                },
                Layout = new OfficeChartLayout() { ShowLegend = false, ShowDataLabels = true, ShowDataLabelValues = true }
            });
        var labels = Draw().Elements.OfType<OfficeDrawingText>().Where(text => text.Text == "7" || text.Text == "0").ToArray();
        Assert.Equal(2, labels.Length);
        Assert.All(labels, label => Assert.Equal(dark ? OfficeColor.White : OfficeColor.Black, label.Color));
        Assert.All(Draw(OfficeColor.Red).Elements.OfType<OfficeDrawingText>().Where(text => text.Text == "7" || text.Text == "0"),
            label => Assert.Equal(OfficeColor.Red, label.Color));
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void PointStyles_UnfilledRadialLabelsIgnoreTheUnpaintedPlotSurface(OfficeChartType kind) {
        var series = new OfficeSeries("Results", new[] { 7d, 0d }) {
            PointStyles = new OfficeChartPointStyle?[] { new(noFill: true), null }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(640),
            Height = global::OfficeIMO.OfficeLength.Points(360),
            Style = new OfficeChartStyle() {
                BackgroundColor = OfficeColor.White,
                PlotAreaBackgroundColor = OfficeColor.Black
            },
            Layout = new OfficeChartLayout() {
                ShowLegend = false,
                ShowDataLabels = true,
                ShowDataLabelValues = true
            }
        });
        Assert.Equal(OfficeColor.Black, Assert.Single(drawing.Elements.OfType<OfficeDrawingText>(),
            label => label.Text == "7").Color);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void PointStyles_WidthOnlyOutlinesRemainVisibleUnlessExplicitlyHidden(bool hidden) {
        var series = new OfficeSeries("Results", new[] { 8d }) {
            PointStyles = new OfficeChartPointStyle?[] { new(outlineWidth: global::OfficeIMO.OfficeLength.Points(2), showOutline: hidden ? false : null) }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(320),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });
        var bar = Assert.Single(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.FillColor == OfficeChartDrawingRenderer.GetSeriesColor(0) && shape.Shape.Height > 50);
        Assert.Equal(hidden ? null : OfficeColor.Black, bar.Shape.StrokeColor);
        Assert.Equal(hidden ? 0 : 2, bar.Shape.StrokeWidth);
    }

    [Fact]
    public void PointStyles_CopyKeepsBubbleAndSeriesContracts() {
        var source = OfficeSeries.CreateBubble("Results", new[] { 1d }, new[] { 2d }, new[] { 3d },
            showInLegend: false, markerOutlineColor: OfficeColor.Black, markerOutlineWidth: global::OfficeIMO.OfficeLength.Points(2),
            showMarkerOutline: false);
        var style = new OfficeChartPointStyle(noFill: true, outlineColor: OfficeColor.Black);
        var input = new OfficeChartPointStyle?[] { style };
        OfficeSeries copy = source with { PointStyles = input };
        input[0] = null;
        Assert.Same(style, copy.PointStyles![0]);
        Assert.Null(source.PointStyles);
        Assert.Equal(source.BubbleSizes, copy.BubbleSizes);
        Assert.Equal(source.XValues, copy.XValues);
        Assert.Equal(source.Values, copy.Values);
        Assert.Equal(source.ChartType, copy.ChartType);
        Assert.False(copy.ShowInLegend);
        Assert.False(copy.ShowMarkerOutline);
        Assert.Equal(source.MarkerOutlineWidth, copy.MarkerOutlineWidth);
        Assert.Null((copy with { PointStyles = null }).PointStyles);
        Assert.Throws<ArgumentException>(() => source with { PointStyles = Array.Empty<OfficeChartPointStyle?>() });
    }

    [Theory]
    [InlineData(OfficeChartHatchPattern.Horizontal)]
    [InlineData(OfficeChartHatchPattern.Vertical)]
    [InlineData(OfficeChartHatchPattern.ForwardDiagonal)]
    [InlineData(OfficeChartHatchPattern.BackwardDiagonal)]
    [InlineData(OfficeChartHatchPattern.Cross)]
    [InlineData(OfficeChartHatchPattern.DiagonalCross)]
    public void PointStyles_HatchesCoverEveryQuadrantOfThePoint(OfficeChartHatchPattern hatch) {
        OfficeColor ink = OfficeColor.Parse("#7300A3");
        var series = new OfficeSeries("Results", new[] { 8d }) {
            PointStyles = new OfficeChartPointStyle?[] { new(hatch: hatch, hatchColor: ink) }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(320),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Style = new OfficeChartStyle() { BackgroundColor = OfficeColor.Parse("#EEEEEE") },
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });
        var bar = drawing.Shapes.Single(shape => shape.Shape.Kind == OfficeShapeKind.Rectangle &&
            shape.Shape.FillColor == OfficeColor.White && shape.Shape.Height > 50);
        OfficeRasterImage raster = OfficeDrawingRasterRenderer.Render(drawing);
        for (int row = 0; row < 2; row++)
            for (int column = 0; column < 2; column++) {
                int pixels = 0;
                int left = (int)(bar.X + column * bar.Shape.Width / 2) + 3;
                int top = (int)(bar.Y + row * bar.Shape.Height / 2) + 3;
                int right = (int)(bar.X + (column + 1) * bar.Shape.Width / 2) - 3;
                int bottom = (int)(bar.Y + (row + 1) * bar.Shape.Height / 2) - 3;
                for (int y = top; y < bottom; y++)
                    for (int x = left; x < right; x++)
                        if (IsPurpleStroke(raster.GetPixel(x, y))) pixels++;
                Assert.True(pixels > 10, "Expected hatch coverage in quadrant " + row + "," + column);
            }
    }

    [Theory]
    [InlineData(OfficeChartMarkerShape.Dash)]
    [InlineData(OfficeChartMarkerShape.Plus)]
    [InlineData(OfficeChartMarkerShape.X)]
    public void PointStyles_LineOnlyScatterMarkersUseHatchForeground(OfficeChartMarkerShape markerShape) {
        OfficeColor ink = OfficeColor.Parse("#B900D0");
        var series = new OfficeSeries("Results", new[] { 4d }) {
            XValues = new[] { 2d },
            ShowMarkers = true,
            ConnectLine = false,
            MarkerShape = markerShape,
            PointStyles = new OfficeChartPointStyle?[] {
                new(hatch: OfficeChartHatchPattern.Cross, hatchColor: ink)
            }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(new[] { "2" }, new[] { series })) {
            Width = global::OfficeIMO.OfficeLength.Points(320),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });
        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Line && shape.Shape.StrokeColor == ink);
    }

    [Theory]
    [InlineData(OfficeChartMarkerShape.Dash)]
    [InlineData(OfficeChartMarkerShape.Plus)]
    [InlineData(OfficeChartMarkerShape.X)]
    public void PointStyles_LineOnlyScatterMarkersUsePointFillWhenNoOutlineIsSpecified(OfficeChartMarkerShape markerShape) {
        OfficeColor ink = OfficeColor.Parse("#B900D0");
        var series = new OfficeSeries("Results", new[] { 4d }) {
            XValues = new[] { 2d },
            ShowMarkers = true,
            ConnectLine = false,
            MarkerShape = markerShape,
            PointStyles = new OfficeChartPointStyle?[] { new(fillColor: ink) }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(new[] { "2" }, new[] { series })) {
            Width = global::OfficeIMO.OfficeLength.Points(320),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });
        Assert.Contains(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Line && shape.Shape.StrokeColor == ink);
    }

    [Fact]
    public void PointStyles_EnableBubbleOutlineOverDisabledSeriesOutline() {
        var series = OfficeSeries.CreateBubble("Results", new[] { 1d }, new[] { 2d }, new[] { 3d },
            showMarkerOutline: false) with { PointStyles = new OfficeChartPointStyle?[] { new(noFill: true, showOutline: true) } };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Bubble, new OfficeChartData(new[] { "A" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(320),
            Height = global::OfficeIMO.OfficeLength.Points(240),
            Layout = new OfficeChartLayout() { ShowLegend = false }
        });
        var bubble = Assert.Single(drawing.Shapes, shape => shape.Shape.Kind == OfficeShapeKind.Ellipse);
        Assert.Null(bubble.Shape.FillColor);
        Assert.Equal(OfficeColor.Black, bubble.Shape.StrokeColor);
        Assert.True(bubble.Shape.StrokeWidth > 0);
    }

    [Fact]
    public void PointStyles_RejectContradictoryAndUnboundedAppearance() {
        Assert.Throws<ArgumentException>(() => new OfficeChartPointStyle(OfficeColor.Black, noFill: true));
        Assert.Throws<ArgumentException>(() => new OfficeChartPointStyle(hatch: OfficeChartHatchPattern.Cross));
        Assert.Throws<ArgumentOutOfRangeException>(() => new OfficeChartPointStyle(outlineWidth: global::OfficeIMO.OfficeLength.Points(1585)));
    }

    [Theory]
    [InlineData(OfficeChartType.Area)]
    [InlineData(OfficeChartType.AreaStacked)]
    [InlineData(OfficeChartType.AreaStacked100)]
    public void PointStyles_ReportUnsupportedAreaAppearanceWithoutOmittingTheChart(OfficeChartType kind) {
        var series = new OfficeSeries("Results", new[] { 3d, 2d, 1d }) {
            PointStyles = new OfficeChartPointStyle?[] { null, new(noFill: true), null }
        };
        var snapshot = new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B", "C" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(640),
            Height = global::OfficeIMO.OfficeLength.Points(360)
        };
        var diagnostics = new List<OfficeDiagnostic>();
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, new OfficeChartRenderOptions { ExpandToMinimumCanvas = false }, diagnostics);
        Assert.Contains(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.NotEmpty(drawing.Shapes);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void PointStyles_StyleHiddenCategoryLegendByOriginalPointIndex(OfficeChartType kind) {
        var hatch = new OfficeChartPointStyle(OfficeColor.White, hatch: OfficeChartHatchPattern.Cross,
            hatchColor: OfficeColor.Parse("#7300A3"), outlineColor: OfficeColor.Black);
        var series = new OfficeSeries("Results", new[] { 3d, 2d, 1d }) {
            PointStyles = new OfficeChartPointStyle?[] { null, null, hatch }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B", "C" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(640),
            Height = global::OfficeIMO.OfficeLength.Points(360),
            Layout = new OfficeChartLayout() { HiddenCategoryLegendIndexes = new[] { 1 } }
        });
        string svg = OfficeDrawingSvgExporter.ToSvg(drawing);
        Assert.Contains("data:image/png", svg, StringComparison.Ordinal);
        Assert.Contains("clipPath", svg, StringComparison.Ordinal);
        Assert.DoesNotContain(">B<", svg, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(OfficeChartType.Pie)]
    [InlineData(OfficeChartType.Doughnut)]
    public void PointStyles_UnfilledCategoryKeepsItsInheritedLegendOutline(OfficeChartType kind) {
        var series = new OfficeSeries("Results", new[] { 8D }) {
            PointStyles = new OfficeChartPointStyle?[] { new(noFill: true) }
        };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "Could not evaluate" }, new[] { series })) {
            Name = "Results",
            Width = global::OfficeIMO.OfficeLength.Points(640D),
            Height = global::OfficeIMO.OfficeLength.Points(360D),
            Style = new OfficeChartStyle() { BackgroundColor = OfficeColor.Black },
            Layout = new OfficeChartLayout() { ShowLegend = true }
        });
        Assert.Contains(drawing.Shapes, shape =>
            shape.Shape.FillColor == null &&
            shape.Shape.StrokeColor == OfficeColor.White &&
            shape.Shape.Width <= 20D && shape.Shape.Height <= 20D);
    }
    // Thin hatch strokes blend with their background during antialiasing.
    private static bool IsPurpleStroke(OfficeColor pixel) =>
        pixel.R < 200 && pixel.G < 150 && pixel.B > pixel.G + 40 && pixel.R > pixel.G + 20;

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ManyBarsShareTheImageOfTheirFillInSvg(bool pattern) {
        var noise = new OfficeRasterImage(64, 64);
        for (int i = 0; i < 4096; i++) noise.SetPixel(i % 64, i / 64, OfficeColor.FromRgb((byte)(i * 7919 >> 3), (byte)(i * 104729 >> 5), (byte)(i * 1299709 >> 7)));
        OfficeChartFill fill = pattern ? new OfficeChartPatternFill(OfficePresetPatternType.Weave, OfficeColor.Red, OfficeColor.White)
            : new OfficeChartPictureFill(new OfficeChartPicture(OfficeRasterImageEncoder.Encode(noise, OfficeImageExportFormat.Png), "image/png", 48D, 48D), OfficeChartPictureLayout.Stack);

        string svg = OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(
            Enumerable.Range(1, 60).Select(value => "C" + value).ToArray(),
            new[] { new OfficeSeries("S", Enumerable.Range(1, 60).Select(value => (double)value).ToArray()) { SeriesStyle = OfficeChartPointStyle.CreateFilled(fill) } }))));

        Assert.Equal(1, svg.Split(new[] { "data:image/png" }, StringSplitOptions.None).Length - 1);
        Assert.True(svg.Split(new[] { "<use" }, StringSplitOptions.None).Length > 60);
    }

    [Fact]
    public void ATiledPictureThinnerThanAPointRepeatsAlongItsLongSide() {
        var picture = new OfficeRasterImage(2, 1);
        picture.SetPixel(0, 0, OfficeColor.Red);
        picture.SetPixel(1, 0, OfficeColor.Blue);
        var fill = new OfficeChartPictureFill(new OfficeChartPicture(OfficeRasterImageEncoder.Encode(picture, OfficeImageExportFormat.Png), "image/png", 20D, 1D), OfficeChartPictureLayout.Tile) { ScaleY = 0.0001D };

        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 4D }) { SeriesStyle = OfficeChartPointStyle.CreateFilled(fill) } })) {
            Width = OfficeLength.Points(300D),
            Height = OfficeLength.Points(200D),
            Layout = new OfficeChartLayout { ShowLegend = false }
        }));

        bool[] red = Enumerable.Range(0, image.Width).Select(x => image.GetPixel(x, image.Height / 2)).Where(pixel => pixel.G < 60 && pixel.R != pixel.B)
            .Select(pixel => pixel.R > pixel.B).ToArray();
        Assert.InRange(red.Zip(red.Skip(1), (left, right) => left != right).Count(turn => turn), 5, 60);
    }

    [Fact]
    public void AnInvertedFillSwapsPatternColorsAndTurnsAGradientAround() {
        OfficeGradientStop[] stops = [new(0D, OfficeColor.Red), new(0.25D, OfficeColor.Green), new(1D, OfficeColor.Blue)];
        var pattern = (OfficeChartPatternFill)OfficeChartPointStyle.CreateFilled(new OfficeChartPatternFill(OfficePresetPatternType.Wave, OfficeColor.Red, OfficeColor.Blue)).InvertFill().Fill!;
        var path = (OfficeChartPathFill)OfficeChartPointStyle.CreateFilled(new OfficeChartPathFill(OfficeChartGradientPath.Circle, new(0.5D, 0.5D, 0.5D, 0.5D), default, stops)).InvertFill().Fill!;

        var shared = OfficeChartPointStyle.CreateFilled(new OfficeChartPatternFill(OfficePresetPatternType.Wave, OfficeColor.Red, OfficeColor.Blue));
        Assert.Same(shared.InvertFill().Fill, shared.InvertFill().Fill);
        Assert.Equal((OfficeColor.Blue, OfficeColor.Red), (pattern.Foreground, pattern.Background));
        Assert.Equal(new[] { (0D, OfficeColor.Blue), (0.75D, OfficeColor.Green), (1D, OfficeColor.Red) }, path.Stops.Select(stop => (stop.Offset, stop.Color)));
    }

    [Fact]
    public void FilledRadarKeepsTheHatchOfItsSeries() {
        OfficeColor lines = OfficeColor.FromRgb(9, 8, 7);
        var series = new OfficeSeries("S", new[] { 4D, 6D, 5D, 7D }) { SeriesStyle = new OfficeChartPointStyle(OfficeColor.White, hatch: OfficeChartHatchPattern.Horizontal, hatchColor: lines) };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Radar,
            new OfficeChartData(new[] { "A", "B", "C", "D" }, new[] { series })) {
            Width = OfficeLength.Points(300D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, FillRadarSeries = true }
        });

        OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(drawing);
        Assert.Contains(lines, Enumerable.Range(0, image.Width * image.Height).Select(pixel => image.GetPixel(pixel % image.Width, pixel / image.Width)));
    }

    [Theory]
    [InlineData(255, 1D)]
    [InlineData(128, 0.8D)]
    public void PatternsKeepTheirShadowWhenTheBackgroundShowsThrough(int alpha, double strength) {
        // The lines cover a third or more of the tile, so the shadow is weaker than that of an opaque fill but stronger than that of the lines alone.
        var style = new OfficeChartPointStyle(OfficeColor.FromRgba(255, 255, 255, (byte)alpha), hatch: OfficeChartHatchPattern.WideForwardDiagonal, hatchColor: OfficeColor.Red)
            .WithEffects(new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 0D), null));
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "A" }, new[] { new OfficeSeries("S", new[] { 1D }) { SeriesStyle = style } })) { Layout = new OfficeChartLayout { ShowLegend = false } });

        Assert.InRange(Assert.Single(Shadows(drawing)).Opacity, 0.5D * strength - 0.1D, 0.5D * strength);

        static IEnumerable<OfficeShadow> Shadows(OfficeDrawing part) => part.Elements.SelectMany(element => element is OfficeDrawingGroup group ? Shadows(group.InnerDrawing)
            : element is OfficeDrawingShape { Shape.Shadow: OfficeShadow shadow } ? new[] { shadow } : Array.Empty<OfficeShadow>());
    }

    [Theory]
    [InlineData(new[] { 1D, 1D }, false)]
    [InlineData(new[] { 0D, 1D }, true)]
    public void GradientsThatFollowTheShapeAreRectanglesOnlyInARectangularArea(double[] values, bool circles) {
        var fill = new OfficeChartPathFill(OfficeChartGradientPath.Shape, new(0.5D, 0.5D, 0.5D, 0.5D), default, [new(0D, OfficeColor.White), new(1D, OfficeColor.Blue)]);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Area,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("S", values) { SeriesStyle = OfficeChartPointStyle.CreateFilled(fill) } })) { Layout = new OfficeChartLayout { ShowLegend = false } });

        Assert.Equal(circles, OfficeDrawingSvgExporter.ToSvg(drawing).Contains("<radialGradient", StringComparison.Ordinal));
    }

    [Fact]
    public void HatchesAcceptThemeColors() {
        var fill = (OfficeChartPatternFill)new OfficeChartPointStyle(hatch: OfficeChartHatchPattern.Cross, hatchColor: OfficeColor.Accent1).Fill!;

        Assert.Equal(OfficeColor.Accent1.Resolve(OfficeTheme.Default), fill.Foreground);
    }
}
