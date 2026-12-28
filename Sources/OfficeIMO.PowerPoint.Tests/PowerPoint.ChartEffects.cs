using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Compares the shadows and bevels of charts with the PowerPoint exports described in Documents/Charts/Effects/PROVENANCE.md.</summary>
public sealed class PowerPointChartEffectsTests {
    private static string FixtureFolder => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Effects");

    // Pixels of the 960 x 540 slide with the colours of the PowerPoint export.
    [Theory]
    [InlineData("effects", 4, 278, 400, "808080")] // beside a column
    [InlineData("effects", 4, 310, 460, "FFFFFF")] // the shadow ends at the plot area
    [InlineData("effects", 14, 230, 400, "6178A2")] // seen through a half transparent fill, which weakens it
    [InlineData("effects", 25, 452, 400, "FFFFFF")] // a point with its own fill has no shadow
    [InlineData("theme-effects", 3, 292, 400, "00B050")] // the second effect of the theme for style 18
    [InlineData("theme-effects", 5, 292, 400, "E6E6E6")] // no effect for style 34
    [InlineData("bevels", 6, 232, 300, "898989")] // the flat part in the light
    [InlineData("bevels", 6, 232, 195, "C5C5C5")] // the edge towards the light
    [InlineData("bevels", 6, 205, 400, "5D5D5D")] // an edge away from it
    [InlineData("bevels", 16, 238, 300, "888888")] // bevels that meet in the middle
    public void ShadowsAndBevelsHaveTheColoursOfOffice(string file, int number, int x, int y, string expected) {
        OfficeImageExportResult image = Render(file, number, OfficeChartFidelity.Strict);

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        OfficeColor actual = raster!.GetPixel(x, y), wanted = OfficeColor.Parse("#" + expected);
        Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
            $"{actual.ToRgbHex()} instead of {expected}");
    }

    [Theory]
    [InlineData("effects", 7)] // a resized shadow
    [InlineData("effects", 28)] // an inner shadow
    [InlineData("effects", 29)] // a glow
    [InlineData("bevels", 8)] // another light
    [InlineData("bevels", 10)] // another profile
    [InlineData("bevels", 19)] // a gradient
    public void OtherEffectsAreReported(string file, int number) =>
        Assert.Contains(Render(file, number, OfficeChartFidelity.BestEffort).Diagnostics,
            diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);

    [Theory]
    [InlineData(20, 200, 760, false)] // twenty bubbles of about thirty facets
    [InlineData(6000, 6000, 6160, true)] // one shape for each bubble
    public void AChartWithManyPointsKeepsItsShapesButNotTheirEffects(int points, int least, int most, bool reported) {
        double[] values = Enumerable.Range(1, points).Select(value => (double)value).ToArray();
        var style = new OfficeChartPointStyle(OfficeColor.Red).WithEffects(
            new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 4D), new OfficeChartBevel(5D, 2D, 0D)));
        OfficeSeries series = OfficeSeries.CreateStoredBubble("Bubbles", values, values, values, OfficeColor.Red, null,
            markerOutlineColor: null, markerOutlineWidth: null, showMarkerOutline: false) with { SeriesStyle = style };
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Bubble,
            new OfficeChartData(values.Select(value => value.ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray(), new[] { series }));
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot, null, diagnostics);

        Assert.InRange(CountShapes(drawing), least, most);
        Assert.Equal(reported, diagnostics.Any(diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation &&
            diagnostic.Severity == OfficeDiagnosticSeverity.Information && diagnostic.LossKind == OfficeConversionLossKind.Approximation));
    }

    // Every gap starts a new line with a shadow of its own.
    [Theory]
    [InlineData(400, true)]
    [InlineData(600, false)]
    public void ShadowsLoseTheirBlurWhenTheChartHasManyOfThem(int lines, bool blurred) {
        double[] values = Enumerable.Range(0, 3 * lines).Select(index => index % 3 == 2 ? double.NaN : 1D + index % 3).ToArray();
        OfficeSeries series = new OfficeSeries("Line", values) with { ShowMarkers = false,
            SeriesStyle = new OfficeChartPointStyle().WithEffects(new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 4D), null)) };
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Line,
            new OfficeChartData(values.Select((_, index) => "C" + index).ToArray(), new[] { series }));

        OfficeShadow[] shadows = Shapes(OfficeChartDrawingRenderer.Render(snapshot)).Select(shape => shape.Shadow).OfType<OfficeShadow>().ToArray();

        Assert.Equal(lines, shadows.Length);
        Assert.All(shadows, shadow => Assert.Equal(blurred, shadow.BlurRadius > 0D));
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void MarkerShadowsLieBelowTheLines(bool fixedAxis) {
        double[] values = { 1D, 2D, 3D };
        OfficeSeries series = new OfficeSeries("Line", values) with { XValues = values, ConnectLine = true, ShowMarkers = true, Color = OfficeColor.Red };
        series = series.WithLineDetails(new OfficeSeriesLineDetails(false, false, false) { MarkerEffects = new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 0D), null) });
        var snapshot = new OfficeChartSnapshot(OfficeChartType.Scatter, new OfficeChartData(new[] { "1", "2", "3" }, new[] { series })) {
            Layout = new OfficeChartLayout { ConnectScatterPoints = true, VerticalAxisMinimum = fixedAxis ? 0D : null }
        };

        List<OfficeShape> shapes = Shapes(OfficeChartDrawingRenderer.Render(snapshot)).ToList();

        int line = shapes.FindIndex(shape => shape.StrokeColor == OfficeColor.Red && shape.FillColor == null);
        Assert.Equal(3, shapes.Count(shape => shape.Shadow != null));
        Assert.InRange(shapes.FindLastIndex(shape => shape.Shadow != null), 0, line - 1);
    }

    [Fact]
    public void ThemeBevelsOfGradientsAreReported() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "theme-effects.pptx"));
        PowerPointPackageFixture.EditChartSpace(document.Slides[3].Charts.Single(), space => {
            var series = space.Descendants<C.BarChartSeries>().First();
            series.RemoveAllChildren<C.ChartShapeProperties>();
            series.InsertAfter(new C.ChartShapeProperties(Named("<c:spPr>" + Gradient + "</c:spPr>")), series.GetFirstChild<C.SeriesText>());
        });

        OfficeImageExportResult image = document.Slides[3].ToImage();

        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation && diagnostic.LossKind != OfficeConversionLossKind.None);
    }

    [Theory]
    [InlineData(true, 128, OfficeChartMarkerShape.Circle, true)]
    [InlineData(false, 128, OfficeChartMarkerShape.Circle, false)]
    [InlineData(true, 255, OfficeChartMarkerShape.X, true)] // no area
    [InlineData(true, 255, OfficeChartMarkerShape.Circle, false)]
    public void BevelsThatMarkersCannotShowAreReported(bool markers, byte alpha, OfficeChartMarkerShape shape, bool reported) {
        OfficeSeries series = new OfficeSeries("Line", new[] { 1D, 2D }) with { ShowMarkers = markers, MarkerShape = shape, Color = OfficeColor.FromRgba(255, 0, 0, alpha) };
        series = series.WithLineDetails(new OfficeSeriesLineDetails(false, false, false) { MarkerEffects = new OfficeChartEffects(null, new OfficeChartBevel(2D, 1D, 0D)) });
        var diagnostics = new List<OfficeDiagnostic>();

        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, new[] { series })), null, diagnostics);

        Assert.Equal(reported, diagnostics.Any(diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation));
    }

    // A bevel follows the inside of an area, which is above the baseline and then below it.
    [Fact]
    public void BevelsOfAnAreaThatCrossesItsBaselineStayInside() {
        OfficeRasterImage plain = Draw(null), bevelled = Draw(new OfficeChartBevel(8D, 4D, 0D));

        int changed = 0;
        for (int y = 0; y < plain.Height; y++)
            for (int x = 0; x < plain.Width; x++) {
                Assert.Equal(plain.GetPixel(x, y) == OfficeColor.White, bevelled.GetPixel(x, y) == OfficeColor.White);
                if (plain.GetPixel(x, y) != bevelled.GetPixel(x, y)) changed++;
            }
        Assert.True(changed > 100);

        static OfficeRasterImage Draw(OfficeChartBevel? bevel) => OfficeDrawingRasterRenderer.Render(AreaChart(new[] { 1D, -1D, 1D }, bevel, null));
    }

    [Theory]
    [InlineData(300, false)]
    [InlineData(301, true)] // its outline has more than 600 edges
    public void AnAreaWithVeryManyPointsReportsItsMissingBevel(int points, bool reported) {
        var diagnostics = new List<OfficeDiagnostic>();

        AreaChart(Enumerable.Repeat(1D, points).ToArray(), new OfficeChartBevel(2D, 1D, 0D), diagnostics);

        Assert.Equal(reported, diagnostics.Any(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Information));
    }

    [Fact]
    public void ShadowsLoseTheirBlurWhenTheyCoverTheChartManyTimes() {
        OfficeSeries series = new OfficeSeries("Area", new[] { 9D, 10D }) with {
            SeriesStyle = new OfficeChartPointStyle(OfficeColor.Red).WithEffects(new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 4D), null)) };

        Assert.All(Shadows(10), shadow => Assert.True(shadow.BlurRadius > 0D));
        Assert.All(Shadows(200), shadow => Assert.Equal(0D, shadow.BlurRadius));

        OfficeShadow[] Shadows(int count) {
            OfficeShadow[] shadows = Shapes(OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Area,
                new OfficeChartData(new[] { "A", "B" }, Enumerable.Repeat(series, count).ToArray())) { Layout = new OfficeChartLayout { ShowLegend = false } }))
                .Select(shape => shape.Shadow).OfType<OfficeShadow>().ToArray();
            Assert.Equal(count, shadows.Length);
            return shadows;
        }
    }

    private static OfficeDrawing AreaChart(double[] values, OfficeChartBevel? bevel, ICollection<OfficeDiagnostic>? diagnostics) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Area, new OfficeChartData(values.Select((_, index) => "C" + index).ToArray(),
            new[] { new OfficeSeries("Area", values) with { SeriesStyle = new OfficeChartPointStyle(OfficeColor.Red, showOutline: false).WithEffects(new OfficeChartEffects(null, bevel)) } })) {
            Layout = new OfficeChartLayout { ShowCategoryAxis = false, ShowValueAxis = false }
        }, null, diagnostics);

    [Fact]
    public void TheShadowOfALineGroupFallsOnTheGroupBefore() {
        var details = new OfficeChartPlotDetails { LineGroups = new Dictionary<int, OfficeChartPlotDetails> { [0] = new(), [1] = new() } };
        OfficeSeries[] series = new[] { OfficeColor.Red, OfficeColor.Blue }.Select((color, group) => (new OfficeSeries("Line " + group, new[] { 1D, 2D }) with {
            ShowMarkers = false, Color = color, SeriesStyle = new OfficeChartPointStyle().WithEffects(new OfficeChartEffects(new OfficeShadow(OfficeColor.Black, 0.5D, 2D, 2D, 0D), null))
        }).WithLineDetails(new OfficeSeriesLineDetails(false, false, false) { LineGroup = group })).ToArray();

        List<OfficeShape> shapes = Shapes(OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B" }, series)) {
            Layout = new OfficeChartLayout { PlotDetails = details, ShowLegend = false }
        })).ToList();

        int first = shapes.FindIndex(shape => shape.StrokeColor == OfficeColor.Red && shape.Shadow == null);
        int second = shapes.FindIndex(shape => shape.StrokeColor == OfficeColor.Blue && shape.Shadow == null);
        Assert.InRange(shapes.FindIndex(shape => shape.StrokeColor == OfficeColor.Blue && shape.Shadow != null), first + 1, second - 1);
    }

    [Fact]
    public void ShadowsOfAreaPointsAreReported() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "effects.pptx"));
        PowerPointPackageFixture.EditChartSpace(document.Slides[17].Charts.Single(), space => {
            var series = space.Descendants<C.AreaChartSeries>().First();
            series.InsertBefore(new C.DataPoint(Named("<c:dPt><c:idx val=\"0\"/><c:spPr>" + Shadow + "</c:spPr></c:dPt>")), series.GetFirstChild<C.CategoryAxisData>());
        });

        OfficeImageExportResult image = document.Slides[17].ToImage(new PowerPointImageExportOptions { ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });

        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation && diagnostic.LossKind != OfficeConversionLossKind.None);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart);
    }

    [Fact]
    public void ALinePointWithItsOwnPropertiesHasNoShadowOfTheSeries() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "effects.pptx"));
        PowerPointChart chart = document.Slides[15].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var series = space.Descendants<C.LineChartSeries>().Single();
            series.InsertAfter(new C.DataPoint(Named("<c:dPt><c:idx val=\"0\"/><c:spPr><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></c:spPr></c:dPt>")),
                series.GetFirstChild<C.Marker>());
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        OfficeSeries line = snapshot!.Data.Series.Single();
        Assert.NotNull(line.LineDetails!.MarkerEffects!.Shadow);
        Assert.Equal(OfficeChartEffects.None, line.PointStyles![0]!.Effects);
    }

    private static IEnumerable<OfficeShape> Shapes(OfficeDrawing drawing) => drawing.Elements.SelectMany(element => element switch {
        OfficeDrawingShape shape => new[] { shape.Shape },
        OfficeDrawingGroup group => Shapes(group.Drawing),
        _ => Enumerable.Empty<OfficeShape>()
    });

    private static int CountShapes(OfficeDrawing drawing) => drawing.Elements.Count + drawing.Elements.OfType<OfficeDrawingGroup>().Sum(group => CountShapes(group.Drawing));

    [Theory]
    [InlineData("<c:dPt><c:idx val=\"0\"/><c:spPr>" + Bevel + "</c:spPr></c:dPt>", "")] // on the gradient of the series
    [InlineData("", "<c:serLines><c:spPr><a:ln w=\"9525\"/>" + Shadow + "</c:spPr></c:serLines>")] // on a line between stacked columns
    public void EffectsOfPartsDrawnWithoutThemAreReported(string point, string lines) {
        using PowerPointDocument document = PowerPointDocument.Create();
        PowerPointChart chart = document.AddSlide().AddChart(OfficeChartType.ColumnStacked,
            new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("S", new[] { 1D, 2D }) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            var bars = space.Descendants<C.BarChart>().Single();
            var series = bars.GetFirstChild<C.BarChartSeries>()!;
            series.RemoveAllChildren<C.ChartShapeProperties>();
            series.InsertAfter(new C.ChartShapeProperties(Named("<c:spPr>" + Gradient + "</c:spPr>")),
                series.GetFirstChild<C.SeriesText>());
            if (point.Length > 0) series.InsertBefore(new C.DataPoint(Named(point)),
                series.GetFirstChild<C.CategoryAxisData>());
            if (lines.Length > 0) bars.InsertBefore(new C.SeriesLines(Named(lines)),
                bars.GetFirstChild<C.AxisId>());
        });

        OfficeImageExportResult image = document.Slides[0].ToImage(new PowerPointImageExportOptions { ChartRendering = { Fidelity = OfficeChartFidelity.BestEffort } });

        Assert.Contains(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation && diagnostic.LossKind != OfficeConversionLossKind.None);
    }

    private static string Named(string xml) => xml.Insert(xml.IndexOf('>'), " xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"");

    private const string Shadow = "<a:effectLst><a:outerShdw dist=\"38100\"><a:srgbClr val=\"000000\"/></a:outerShdw></a:effectLst>";
    private const string Bevel = "<a:scene3d><a:camera prst=\"orthographicFront\"/><a:lightRig rig=\"threePt\" dir=\"t\"/></a:scene3d><a:sp3d><a:bevelT/></a:sp3d>";
    private const string Gradient = "<a:gradFill><a:gsLst><a:gs pos=\"0\"><a:srgbClr val=\"FF0000\"/></a:gs><a:gs pos=\"100000\"><a:srgbClr val=\"0000FF\"/></a:gs></a:gsLst><a:lin ang=\"0\"/></a:gradFill>";

    private static OfficeImageExportResult Render(string file, int number, OfficeChartFidelity fidelity) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, file + ".pptx"));
        return document.Slides[number - 1].ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Png, ChartRendering = { Fidelity = fidelity }
        });
    }
}
