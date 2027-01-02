using DocumentFormat.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;
using A = DocumentFormat.OpenXml.Drawing;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Draws the 3-D charts described in Documents/Charts/ThreeD/PROVENANCE.md.</summary>
public sealed class PowerPointChartThreeDTests {
    // The charts stand at 72, 63 points on their slides.
    private const double FrameLeft = 72D, FrameTop = 63D;

    // Where the coloured parts of the charts begin and end in PowerPoint's own export: columns at right angles, in perspective, in a view
    // without angles, turned to the left and behind each other, areas, pies from 30 and 15 degrees, and a pie that is pulled apart.
    [Theory]
    [InlineData(1, 141.1, 113.4, 587.8, 353.7)]
    [InlineData(2, 180D, 115.6, 547.4, 346.7)]
    [InlineData(5, 126D, 105.5, 604.3, 359.9)]
    [InlineData(8, 142.8, 113.4, 589.4, 353.7)]
    [InlineData(26, 157.2, 143.7, 552D, 341D)]
    [InlineData(51, 184.1, 129.8, 550.1, 351.5)]
    [InlineData(56, 133.9, 106.7, 586.3, 371.7)]
    [InlineData(60, 214.8, 107.2, 505.7, 372.2)]
    [InlineData(65, 126D, 107.2, 588.2, 371.2)]
    public void SolidsStandWherePowerPointDrawsThem(int slide, double left, double top, double right, double bottom) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(slide));
        OfficeDrawingShape[] solids = drawing.Shapes.Where(item => IsColoured(GetFill(item))).ToArray();

        double[] expected = { left, top, right, bottom };
        double[] actual = {
            FrameLeft + solids.Min(item => item.X), FrameTop + solids.Min(item => item.Y),
            FrameLeft + solids.Max(item => item.X + item.Shape.Width), FrameTop + solids.Max(item => item.Y + item.Shape.Height)
        };
        Assert.All(expected.Zip(actual, (one, other) => (one, other)), pair => Assert.InRange(pair.other, pair.one - 7D, pair.one + 7D));
    }

    [Fact]
    public void SidesOfAColumnAreDarkerThanItsFront() {
        OfficeColor[] fills = OfficeChartDrawingRenderer.Render(Read(1)).Shapes.Select(GetFill).OfType<OfficeColor>().Where(color => IsColoured(color)).Distinct().ToArray();

        // Two series with a front, a side and a top each.
        Assert.Equal(6, fills.Length);
        Assert.Contains(OfficeColor.Parse("#156082"), fills);
        Assert.Contains(OfficeColor.Parse("#E97132"), fills);
        Assert.Equal(2, fills.Count(color => color.B > color.R && color.B < 0x82));
        Assert.Equal(2, fills.Count(color => color.R > color.B && color.R < 0xE9));
    }

    [Fact]
    public void RoundSidesDrawThePatternOfTheirSeries() {
        int[] drawn = Enumerable.Range(1, 80).Where(slide => HasRoundBars(slide)).Select(slide => CountRed(slide)).ToArray();

        Assert.NotEmpty(drawn);
        Assert.All(drawn, count => Assert.InRange(count, 200, int.MaxValue));

        static bool HasRoundBars(int slide) => Read(slide).Data.Series.Any(series => series.LineDetails?.Solid is OfficeChartSolid.Cylinder or OfficeChartSolid.Cone or OfficeChartSolid.ConeToMaximum);

        static int CountRed(int slide) {
            OfficeChartSnapshot chart = Read(slide);
            var fill = OfficeChartPointStyle.CreateFilled(new OfficeChartPatternFill(OfficePresetPatternType.Wave, OfficeColor.Red, OfficeColor.White));
            var patterned = new OfficeChartSnapshot(chart.ChartType, new OfficeChartData(chart.Data.Categories, chart.Data.Series.Select(series => series with { SeriesStyle = fill, PointStyles = null }).ToArray())) {
                Width = chart.Width, Height = chart.Height, Style = chart.Style, Layout = chart.Layout with { ShowLegend = false }
            };
            OfficeRasterImage image = OfficeDrawingRasterRenderer.Render(OfficeChartDrawingRenderer.Render(patterned));
            return Enumerable.Range(0, image.Width * image.Height).Count(pixel => image.GetPixel(pixel % image.Width, pixel / image.Width) is { R: > 200, G: < 120, B: < 120 });
        }
    }

    // The colours of a surface stand for steps of its value axis, so its legend lists those instead of the series.
    [Fact]
    public void LegendOfASurfaceListsItsBands() {
        string[] texts = OfficeChartDrawingRenderer.Render(Read(67)).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.All(Enumerable.Range(0, 9), band => Assert.Contains(band + "-" + (band + 1), texts));
        Assert.Contains("Series 4", texts);
    }

    // A stored width without a colour is not a black frame around the key of a ribbon.
    [Fact]
    public void LegendKeysOfRibbonsHaveNoBlackFrame() {
        using PowerPointDocument document = PowerPointDocument.Create(new MemoryStream());
        PowerPointChart chart = document.AddSlide().AddChart(OfficeChartType.Line3D, new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("One", new double[] { 1, 3 }) }));
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));

        Assert.DoesNotContain(OfficeChartDrawingRenderer.Render(snapshot!).Shapes, item => item.Shape.Kind == OfficeShapeKind.Polygon && item.Shape.StrokeColor == OfficeColor.Black && item.Shape.StrokeWidth > 0D);
    }

    // A stored end of the axis between two steps still has its part of the surface, and deleted legend entries stay away.
    [Fact]
    public void BandsOfASurfaceReachTheEndOfTheAxis() {
        OfficeChartSnapshot snapshot = Read(67, space => {
            C.ValueAxis axis = space.Descendants<C.ValueAxis>().Single();
            axis.Scaling!.AddChild(new C.MaxAxisValue { Val = 8.5 }, true);
            axis.Scaling.AddChild(new C.MinAxisValue { Val = 1 }, true);
            axis.AddChild(new C.MajorUnit { Val = 2 }, true);
            space.Descendants<C.Legend>().Single().AddChild(new C.LegendEntry(new C.Index { Val = 1U }, new C.Delete { Val = true }), true);
        });
        string[] texts = OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();

        Assert.Contains("1-3", texts);
        Assert.DoesNotContain("3-5", texts);
        Assert.Contains("7-8.5", texts);
    }

    // A line leaves the plot where it reaches a stored end of the axis, not at its next point, and may be asked to cross an empty point.
    [Theory]
    [InlineData(1D, OfficeChartBlankDisplay.Gap, 0.5D)]
    [InlineData(null, OfficeChartBlankDisplay.Gap, 0D)]
    [InlineData(null, OfficeChartBlankDisplay.Span, 2D)]
    [InlineData(1E308D, OfficeChartBlankDisplay.Gap, 0D)]
    public void RibbonsEndAtTheAxisAndCrossEmptyPointsWhenAsked(double? second, OfficeChartBlankDisplay blanks, double categories) {
        OfficeChartSnapshot stored = Read(86);
        var values = new OfficeSeries("Values", new[] { 0D, second ?? double.NaN, 0D }) { Color = OfficeColor.Red };
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.Line, new OfficeChartData(new[] { "A", "B", "C" }, new[] { values })) {
            Width = stored.Width,
            Height = stored.Height,
            Style = stored.Style,
            Layout = stored.Layout with { VerticalAxisMinimum = 0D, VerticalAxisMaximum = 0.5D, BlankDisplay = blanks, ShowLegend = false }
        });
        OfficeDrawingShape[] ribbon = drawing.Shapes.Where(item => item.Shape.StrokeColor == OfficeColor.Red).ToArray();

        Assert.Equal(second.HasValue || blanks == OfficeChartBlankDisplay.Span, ribbon.Length > 0);
        double category = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "B").X - drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "A").X;
        Assert.Equal(categories, ribbon.Select(item => item.Shape.Width / category).DefaultIfEmpty(0D).Max(), 1);
    }

    // The labels of the value axis follow its crossing, and high or low counts from the first category.
    [Theory]
    [InlineData(91, 4)]
    [InlineData(92, 4)]
    [InlineData(93, 2)]
    [InlineData(94, 0)]
    public void ValuesOfBarsFollowTheCrossingAndTheReversedNames(int slide, int namesBelow) {
        OfficeDrawingText[] texts = OfficeChartDrawingRenderer.Render(Read(slide)).Elements.OfType<OfficeDrawingText>().ToArray();
        double value = texts.Single(text => text.Text == "7").Y;

        OfficeDrawingText[] names = texts.Where(text => text.Text is "One" or "Two" or "Three" or "Four").ToArray();
        Assert.Equal(4, names.Length);
        Assert.Equal(namesBelow, names.Count(text => text.Y > value));
    }

    // The value axis stands between the columns, and its labels beside it or outside the wall.
    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    public void ValuesOfColumnsStandBesideTheCrossingOrOutsideTheWall(bool low, int namesBefore) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(95, space => {
            if (low) space.Descendants<C.ValueAxis>().Single().Elements<C.TickLabelPosition>().Single().Val = C.TickLabelPositionValues.Low;
        }));
        OfficeDrawingText[] texts = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        OfficeDrawingText value = texts.Single(text => text.Text == "7");
        double end = value.X + value.Width;

        Assert.Equal(namesBefore, texts.Count(text => text.Text is "One" or "Two" or "Three" or "Four" && text.X + text.Width / 2D < end));
        // The gridlines show where the walls are.
        if (low) Assert.True(end <= drawing.Shapes.Where(item => item.Shape.Kind == OfficeShapeKind.Line).Min(item => item.X) + 0.5D);
    }

    // Areas with the values 4, 7, 3 and 6 begin at a crossing of 4, so they reach from 3 to 7.
    [Theory]
    [InlineData(97)]
    [InlineData(103)]
    public void AreasBeginWhereTheCategoryAxisCrosses(int slide) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(slide));
        OfficeDrawingText[] texts = drawing.Elements.OfType<OfficeDrawingText>().ToArray();
        double unit = (texts.Single(text => text.Text == "2").Y - texts.Single(text => text.Text == "6").Y) / 4D;
        OfficeColor first = OfficeColor.FromRgb(21, 96, 130);

        Assert.Equal(4D, drawing.Shapes.Where(item => GetFill(item) == first).Max(item => item.Shape.Height) / unit, 1);
    }

    [Fact]
    public void ASurfaceBandWithoutAFillIsLeftOpen() {
        int open = CountFills(space => { }), filled = CountFills(space => space.Descendants<C.BandFormats>().Single().RemoveAllChildren());

        Assert.InRange(open, 1, filled - 1);

        // The legend has fills of its own.
        static int CountFills(Action<C.ChartSpace> edit) => OfficeChartDrawingRenderer.Render(Read(99, space => {
            space.Descendants<C.Legend>().Single().Remove();
            edit(space);
        })).Shapes.Count(item => IsColoured(GetFill(item)));
    }

    // The last stored day lies outside the axis, so the line runs on to its end.
    [Fact]
    public void ALineRunsToTheStoredEndOfADateAxis() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(101));

        Assert.True(drawing.Shapes.Where(item => IsColoured(GetFill(item))).Max(item => item.X + item.Shape.Width) > drawing.Elements.OfType<OfficeDrawingText>().Where(text => text.Text == "7").Max(text => text.X));
    }

    // Four names have a minor mark each; the seven steps of the value axis have more.
    [Theory]
    [InlineData(1, true, 4)]
    [InlineData(1, false, 7)]
    [InlineData(32, true, 4)]
    [InlineData(32, false, 7)]
    public void MinorTickMarksStandOnEveryAxis(int slide, bool names, int least) {
        int Count(C.TickMarkValues mark) => OfficeChartDrawingRenderer.Render(Read(slide, space => {
            OpenXmlCompositeElement axis = names ? space.Descendants<C.CategoryAxis>().Single() : space.Descendants<C.ValueAxis>().Single();
            axis.Elements<C.MinorTickMark>().Single().Val = mark;
        })).Shapes.Count();
        int marks = Count(C.TickMarkValues.Outside) - Count(C.TickMarkValues.None);

        Assert.True(names ? marks == least : marks >= least, "There are " + marks + " marks.");
    }

    // PowerPoint places the categories of a surface side by side, so the limits of a date axis move nothing out of its walls.
    [Fact]
    public void TheLimitsOfADateAxisDoNotMoveASurface() {
        string[] free = GetPlaces(Read(102)), limited = GetPlaces(Read(102, space => {
            C.Scaling scaling = space.Descendants<C.DateAxis>().Single().Scaling!;
            scaling.AddChild(new C.MaxAxisValue { Val = 45298 }, true);
            scaling.AddChild(new C.MinAxisValue { Val = 45292 }, true);
        }));

        Assert.Equal(free, limited);

        static string[] GetPlaces(OfficeChartSnapshot snapshot) => OfficeChartDrawingRenderer.Render(snapshot).Shapes
            .Select(item => FormattableString.Invariant($"{item.X:0.##} {item.Y:0.##} {item.Shape.Width:0.##} {item.Shape.Height:0.##}")).ToArray();
    }

    // Thirteen marks, 30 days apart, have room on an axis whose days have none.
    [Fact]
    public void MinorTickMarksOfADateAxisFollowTheStoredStep() {
        int Count(C.TickMarkValues mark) => OfficeChartDrawingRenderer.Render(Read(101, space => {
            C.DateAxis axis = space.Descendants<C.DateAxis>().Single();
            axis.Scaling!.GetFirstChild<C.MaxAxisValue>()!.Val = 45292 + 364;
            axis.Elements<C.MinorTickMark>().Single().Val = mark;
            axis.AddChild(new C.MinorUnit { Val = 30 }, true);
            axis.AddChild(new C.MinorTimeUnit { Val = C.TimeUnitValues.Days }, true);
        })).Shapes.Count();

        Assert.Equal(13, Count(C.TickMarkValues.Outside) - Count(C.TickMarkValues.None));
    }

    // Seen almost from its side and from nearby, a chart still fills its height, and its values stand outside the wall as in PowerPoint.
    [Theory]
    [InlineData(280, 0, true)]
    [InlineData(80, 30, false)]
    public void ChartsSeenFromTheirSideKeepTheirSizeAndLabels(ushort rotation, sbyte elevation, bool atEnd) {
        OfficeChartSnapshot snapshot = Read(1, space => {
            C.View3D view = space.Descendants<C.View3D>().Single();
            view.GetFirstChild<C.RotateX>()!.Val = elevation;
            view.GetFirstChild<C.RotateY>()!.Val = rotation;
            view.GetFirstChild<C.RightAngleAxes>()!.Val = false;
            view.GetFirstChild<C.Perspective>()!.Val = 160;
            if (atEnd) space.Descendants<C.ValueAxis>().Single().GetFirstChild<C.Crosses>()!.Val = C.CrossesValues.Maximum;
        });
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot);
        OfficeDrawingShape[] columns = drawing.Shapes.Where(item => IsColoured(GetFill(item)) && item.Shape.Height > 20D).ToArray();
        OfficeDrawingText value = drawing.Elements.OfType<OfficeDrawingText>().Single(text => text.Text == "0");

        Assert.True(columns.Max(item => item.Y + item.Shape.Height) - columns.Min(item => item.Y) > drawing.Height / 3D);
        if (atEnd) Assert.True(value.X > columns.Max(item => item.X + item.Shape.Width));
        else Assert.True(value.X + value.Width < columns.Min(item => item.X));
    }

    // Where PowerPoint writes the names and titles of four charts with details: walls and a floor that are 20 percent thick, the title of a
    // series axis, names with two levels, and drop lines. Each place is the middle of a text.
    [Theory]
    [InlineData(2, "walls", "7", 148.7, 119.3, "0", 157.4, 279.8, "One", 237.4, 332.4, "Four", 491.6, 365.9)]
    [InlineData(26, "title", "0", 95.8, 306.4, "Four", 398.2, 357.8, "Series 3", 511.8, 280.9, "Series title", 579.1, 310.4)]
    [InlineData(2, "levels", "0", 146.8, 288.7, "Four", 498.2, 346.4, "North", 246.8, 333.3, "South", 444D, 358.9)]
    [InlineData(46, "drop lines", "7", 96.6, 147.8, "0", 106.5, 303.7, "Four", 474.3, 363.8, "Series 3", 598.8, 273.5)]
    public void DetailsStandWherePowerPointDrawsThem(int slide, string detail, string first, double firstX, double firstY, string second, double secondX, double secondY,
        string third, double thirdX, double thirdY, string fourth, double fourthX, double fourthY) {
        OfficeDrawingText[] texts = OfficeChartDrawingRenderer.Render(Read(slide, space => AddDetail(space, detail))).Elements.OfType<OfficeDrawingText>().ToArray();

        Check(first, firstX, firstY);
        Check(second, secondX, secondY);
        Check(third, thirdX, thirdY);
        Check(fourth, fourthX, fourthY);

        void Check(string name, double x, double y) {
            OfficeDrawingText text = texts.Single(item => item.Text == name);
            Assert.InRange(FrameLeft + text.X + text.Width / 2D, x - 8D, x + 8D);
            Assert.InRange(FrameTop + text.Y + text.Height / 2D, y - 8D, y + 8D);
        }
    }

    // Names that are placed high stand outside the wall behind the series, and the names of their groups farther out.
    [Theory]
    [InlineData(2, true)]
    [InlineData(33, false)]
    public void HighNamesAndTheirGroupsStandOutsideTheWall(int slide, bool columns) {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(slide, space => {
            AddDetail(space, "levels");
            space.Descendants<C.CategoryAxis>().Single().Elements<C.TickLabelPosition>().Single().Val = C.TickLabelPositionValues.High;
        }));
        OfficeDrawingShape[] solids = drawing.Shapes.Where(item => IsColoured(GetFill(item))).ToArray();
        (OfficeDrawingText name, OfficeDrawingText group) = (Find("Two"), Find("North"));

        if (columns) {
            Assert.True(name.Y + name.Height <= solids.Min(item => item.Y) + 2D);
            Assert.True(group.Y < name.Y - 10D);
        } else {
            Assert.True(name.X >= solids.Max(item => item.X + item.Shape.Width));
            Assert.True(group.X + group.Width / 2D > name.X + name.Width);
        }

        OfficeDrawingText Find(string text) => drawing.Elements.OfType<OfficeDrawingText>().Single(item => item.Text == text);
    }

    // Each row of areas is finished before the next nearer one covers it.
    [Fact]
    public void ANearerAreaCoversAFartherOne() {
        string[] painted = OfficeChartDrawingRenderer.Render(Read(49)).Shapes.Select(GetFill).OfType<OfficeColor>().Where(color => IsColoured(color))
            .Select(color => color.R > color.G && color.R > color.B ? "orange" : color.G > color.B ? "green" : "blue").ToArray();

        // The third series is the farthest one and the first series the nearest.
        Assert.Equal(new[] { "green", "orange", "blue" }, painted.Where((color, index) => index == 0 || color != painted[index - 1]));
    }

    // The title of the series axis keeps its lines, and that of a deleted axis has no part in the format of the others.
    [Fact]
    public void TheSeriesAxisTitleKeepsItsLinesAndLeavesWithItsAxis() {
        C.Title CreateTitle(int size, params string[] lines) => new(new C.ChartText(new C.RichText(new OpenXmlElement[] { new A.BodyProperties() }
            .Concat(lines.Select(line => new A.Paragraph(new A.Run(new A.RunProperties { FontSize = size }, new A.Text(line))))))), new C.Overlay { Val = false });
        string[] shown = Draw(space => space.Descendants<C.SeriesAxis>().Single().AddChild(CreateTitle(1000, "North", "America"), true));
        string[] deleted = Draw(space => {
            C.SeriesAxis axis = space.Descendants<C.SeriesAxis>().Single();
            axis.AddChild(CreateTitle(3000, "North", "America"), true);
            axis.Elements<C.Delete>().Single().Val = true;
            space.Descendants<C.CategoryAxis>().Single().AddChild(CreateTitle(1000, "Regions"), true);
        });

        Assert.Contains("North", shown);
        Assert.Contains("America", shown);
        Assert.Contains("Regions", deleted);
        Assert.DoesNotContain("North", deleted);

        static string[] Draw(Action<C.ChartSpace> change) => OfficeChartDrawingRenderer.Render(Read(26, change)).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
    }

    // Three lines with four points each have twelve drop lines in their stored colour.
    [Fact]
    public void EveryPointHasADropLine() {
        OfficeColor red = OfficeColor.FromRgb(200, 0, 0);
        OfficeDrawingShape[] lines = OfficeChartDrawingRenderer.Render(Read(46, space => AddDetail(space, "drop lines"))).Shapes.Where(item => item.Shape.StrokeColor == red).ToArray();

        Assert.Equal(12, lines.Length);
    }

    // PowerPoint draws neither trendlines nor error bars in a 3-D chart, but it writes the equation.
    [Fact]
    public void OnlyTheEquationOfATrendlineIsDrawn() {
        string[] texts = Draw(true, out int lines);
        Draw(false, out int plain);

        Assert.Contains("y = 0.2x + 4.5", texts);
        Assert.Equal(plain, lines);

        static string[] Draw(bool trendline, out int shapes) {
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(Read(2, space => {
                if (trendline) space.Descendants<C.BarChartSeries>().First().AddChild(new C.Trendline(new C.TrendlineType { Val = C.TrendlineValues.Linear },
                    new C.DisplayRSquaredValue { Val = false }, new C.DisplayEquation { Val = true }), true);
            }));
            shapes = drawing.Shapes.Count();
            return drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToArray();
        }
    }

    // A caller's layout that takes the view away is reported.
    [Fact]
    public void AReplacedViewIsReported() {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        var replaced = new OfficeChartRenderOptions { Layout = new OfficeChartLayout { ShowLegend = false } };
        Assert.Contains(document.Slides[45].Charts.Single().ToImage(new OfficeChartImageExportOptions { ChartRendering = replaced }).Diagnostics, item => item.Code == OfficeDiagnosticCodes.ChartFlattened);
        Assert.Contains(document.ConvertToPdfWithEvidence(new PowerPointPdfExportOptions { ChartRendering = replaced }).Warnings, item => item.Code == OfficeDiagnosticCodes.ChartFlattened);
    }

    // No view is flattened or simplified. A chart that is too small for its parts is still drawn.
    [Fact]
    public void EveryViewIsDrawnWithDepthAtAnySize() {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        var reported = new List<string>();
        foreach (PowerPointSlide slide in document.Slides) {
            PowerPointChart chart = slide.Charts.Single();
            OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg });
            // Which fonts are installed is not up to the chart.
            reported.AddRange(image.Diagnostics.Where(item => item.Code.StartsWith("chart", StringComparison.Ordinal)).Select(item => item.Code + ": " + item.Message));

            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
            foreach ((double width, double height) in new[] { (1D, 1D), (12D, 90D), (90D, 12D), (60D, 45D) })
                OfficeChartDrawingRenderer.Render(snapshot! with { Width = OfficeLength.Points(width), Height = OfficeLength.Points(height) });
        }
        Assert.Empty(reported);
    }

    private static string Fixture => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "ThreeD", "three-d.pptx");

    private static OfficeChartSnapshot Read(int slide, Action<C.ChartSpace>? edit = null) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        PowerPointChart chart = document.Slides[slide - 1].Charts.Single();
        if (edit != null) PowerPointPackageFixture.EditChartSpace(chart, edit);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        return snapshot!;
    }

    private static void AddDetail(C.ChartSpace space, string detail) {
        switch (detail) {
            case "walls":
                C.Chart chart = space.GetFirstChild<C.Chart>()!;
                chart.AddChild(new C.Floor(new C.Thickness { Val = 20 }), true);
                chart.AddChild(new C.SideWall(new C.Thickness { Val = 20 }), true);
                chart.AddChild(new C.BackWall(new C.Thickness { Val = 20 }), true);
                break;
            case "title":
                space.Descendants<C.SeriesAxis>().Single().AddChild(new C.Title(new C.ChartText(new C.RichText(new A.BodyProperties(),
                    new A.Paragraph(new A.Run(new A.RunProperties(), new A.Text("Series title"))))), new C.Overlay { Val = false }), true);
                break;
            case "levels":
                foreach (C.CategoryAxisData names in space.Descendants<C.CategoryAxisData>().ToArray()) {
                    names.RemoveAllChildren();
                    names.Append(new C.MultiLevelStringReference(new C.Formula("Sheet1!$A$2:$B$5"), new C.MultiLevelStringCache(new C.PointCount { Val = 4U },
                        new C.Level(Name(0, "One"), Name(1, "Two"), Name(2, "Three"), Name(3, "Four")), new C.Level(Name(0, "North"), Name(2, "South")))));
                }
                break;
            default:
                space.Descendants<C.Line3DChart>().Single().AddChild(new C.DropLines(new C.ChartShapeProperties(
                    new A.Outline(new A.SolidFill(new A.RgbColorModelHex { Val = "C80000" })))), true);
                break;
        }

        static C.StringPoint Name(uint index, string text) => new(new C.NumericValue(text)) { Index = index };
    }

    private static OfficeColor? GetFill(OfficeDrawingShape item) => item.Shape.FillGradient?.Stops[0].Color ?? item.Shape.FillColor;

    private static bool IsColoured(OfficeColor? color) => color is { } value && Math.Max(value.R, Math.Max(value.G, value.B)) - Math.Min(value.R, Math.Min(value.G, value.B)) > 20;
}
