using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Date axes, nested categories and data tables of charts read from files. The numbers come from the exports in Documents/Charts/CategoryAxes.</summary>
public sealed class DrawingChartCategoryAxisTests {
    private static readonly OfficeColor Bar = OfficeColor.FromRgb(1, 2, 3), Border = OfficeColor.FromRgb(4, 5, 6);

    private static OfficeDrawing Render(OfficeChartType kind, OfficeChartPlotDetails details, string[] categories, params double[] values) =>
        Render(kind, details, new OfficeSeries("Series", values) { SeriesStyle = new OfficeChartPointStyle(Bar, showOutline: false) }, categories);

    private static OfficeDrawing Render(OfficeChartType kind, OfficeChartPlotDetails details, OfficeSeries series, string[] categories) =>
        OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(categories, new[] { series })) {
            Name = "Categories",
            Width = OfficeLength.Points(480D),
            Height = OfficeLength.Points(300D),
            Layout = new OfficeChartLayout { ShowLegend = false, PlotDetails = details with { OfficeAxisSteps = true } }
        });

    private static List<OfficeDrawingShape> Bars(OfficeDrawing drawing) =>
        drawing.Shapes.Where(shape => shape.Shape.FillColor == Bar).OrderBy(shape => shape.X).ToList();

    private static List<string> Texts(OfficeDrawing drawing) => drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Text).ToList();

    // Months of two dates that would lie in different ones four years earlier, stored limits and a crossing date.
    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void DatesFrom1904DrawTheSameChart(bool months) {
        Assert.Equal(Draw(0), Draw(1462));

        List<string> Draw(int offset) {
            var axis = new OfficeChartDateAxis(months ? OfficeChartDateUnit.Months : null, null, null, "m/d/yyyy") { Minimum = 45353 - offset, Maximum = 45420 - offset };
            string[] dates = new[] { 45352, 45382, 45413 }.Select(day => (day - offset).ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray();
            OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
                new OfficeChartData(dates, new[] { new OfficeSeries("Values", new[] { 1D, 2D, 3D }) })) {
                Layout = new OfficeChartLayout { VerticalAxisCrossesAt = 45390 - offset,
                    PlotDetails = new OfficeChartPlotDetails { DateAxis = axis, Date1904 = offset != 0 } }
            });
            return Texts(drawing).Concat(drawing.Shapes.Select(shape => FormattableString.Invariant($"{shape.X:0.###} {shape.Y:0.###} {shape.Shape.Width:0.###} {shape.Shape.Height:0.###}"))).ToList();
        }
    }

    [Fact]
    public void ValueAxesAndLabelsShowDatesFrom1904() {
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" },
            new[] { new OfficeSeries("Series", new[] { 43891D }) })) {
            Layout = new OfficeChartLayout { ShowDataLabels = true, ShowDataLabelValues = true, DataLabelNumberFormat = "m/d/yyyy", AxisNumberFormat = "m/d/yyyy", VerticalAxisMinimum = 43880D,
                VerticalAxisMaximum = 43900D, PlotDetails = new OfficeChartPlotDetails { Date1904 = true } }
        });

        Assert.Contains("3/2/2024", Texts(drawing));
        Assert.Contains("2/20/2024", Texts(drawing));
    }

    [Theory]
    [InlineData(OfficeChartType.BarClustered)]
    [InlineData(OfficeChartType.ColumnClustered)]
    public void OuterNamesFollowTheirLabelsToTheFarSide(OfficeChartType kind) {
        var levels = new OfficeChartCategoryLevels(new[] { new[] { new OfficeChartCategoryGroup(0, "North"), new OfficeChartCategoryGroup(2, "South") } }, Joined: false);
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(kind, new OfficeChartData(new[] { "A", "B", "C" },
            new[] { new OfficeSeries("Series", new[] { 1D, 2D, 3D }) { SeriesStyle = new OfficeChartPointStyle(Bar, showOutline: false) } })) {
            Layout = new OfficeChartLayout { ShowLegend = false, HorizontalAxisTickLabelPosition = OfficeChartAxisTickLabelPosition.High,
                VerticalAxisTickLabelPosition = OfficeChartAxisTickLabelPosition.High, PlotDetails = new OfficeChartPlotDetails { OfficeAxisSteps = true, CategoryLevels = levels } }
        });

        OfficeDrawingText inner = Find("A"), outer = Find("North");
        if (kind == OfficeChartType.BarClustered) {
            Assert.True(inner.X >= Bars(drawing).Max(bar => bar.X + bar.Shape.Width));
            // The outer name is turned about the point that carries it to its place.
            double angle = outer.RotationDegrees * Math.PI / 180D, x = outer.X + outer.Width / 2D - outer.RotationCenterX, y = outer.Y + outer.Height / 2D - outer.RotationCenterY;
            Assert.True(outer.RotationCenterX + x * Math.Cos(angle) - y * Math.Sin(angle) > inner.X);
        } else {
            Assert.True(inner.Y + inner.Height <= Bars(drawing).Min(bar => bar.Y) + 1D);
            Assert.True(outer.Y < inner.Y);
        }

        OfficeDrawingText Find(string text) => drawing.Elements.OfType<OfficeDrawingText>().Single(element => element.Text == text);
    }

    [Fact]
    public void ColumnsStandAtTheirDates() {
        var axis = new OfficeChartDateAxis(null, null, null, "m/d/yyyy");
        // March 1, 6 and 3, 2024, stored out of order.
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { DateAxis = axis }, new[] { "45352", "45357", "45354" }, 1D, 2D, 3D);

        List<OfficeDrawingShape> bars = Bars(drawing);
        double day = (bars[1].X - bars[0].X) / 2D;
        Assert.Equal(5D * day, bars[2].X - bars[0].X, 3);
        Assert.Equal(new[] { 1D, 3D, 2D }, bars.Select(bar => Math.Round(bar.Shape.Height / bars[0].Shape.Height, 3)));
        Assert.True(bars[0].Shape.Width < day);
        Assert.Contains("3/4/2024", Texts(drawing));
    }

    [Fact]
    public void DateLimitsHideColumnsAndCutLinesAtTheEdges() {
        // March 1, 5 and 9, shown from March 3 to 7.
        string[] days = { "45352", "45356", "45360" };
        var details = new OfficeChartPlotDetails { DateAxis = new OfficeChartDateAxis(null, null, null, "m/d/yyyy") { Minimum = 45354D, Maximum = 45358D } };

        OfficeDrawing columns = Render(OfficeChartType.ColumnClustered, details, days, 1D, 5D, 9D);
        OfficeDrawingShape bar = Assert.Single(Bars(columns));
        Assert.Equal(Centre(columns, "3/5/2024"), bar.X + bar.Shape.Width / 2D, 1);
        Assert.DoesNotContain("3/1/2024", Texts(columns));

        OfficeColor line = OfficeColor.FromRgb(7, 8, 9);
        OfficeDrawing lines = Render(OfficeChartType.Line, details,
            new OfficeSeries("Series", new[] { 1D, 5D, 9D }) { SeriesStyle = new OfficeChartPointStyle(outlineColor: line), ShowMarkers = false }, days);
        List<OfficeDrawingShape> parts = lines.Shapes.Where(shape => shape.Shape.StrokeColor == line).ToList();
        double day = Centre(lines, "3/4/2024") - Centre(lines, "3/3/2024");
        // Five days are visible, each in the middle of its slot.
        Assert.Equal(5D * day, parts.Max(part => part.X + part.Shape.Width) - parts.Min(part => part.X), 1);
    }

    [Fact]
    public void TrendlinesAreFittedToTheDatesOfTheirPoints() {
        // A curve of the fourth order through uneven dates, whose powers are too large to fit without centring them.
        double[] offsets = { 0D, 1D, 2D, 5D, 9D, 14D };
        OfficeColor line = OfficeColor.FromRgb(7, 8, 9);
        var series = new OfficeSeries("Series", offsets.Select(day => 5D + (day - 3D) * (day - 8D) * (day - 11D) * day / 400D).ToArray()) {
            SeriesStyle = new OfficeChartPointStyle(Bar, showOutline: false),
            Trendline = new OfficeChartTrendline(OfficeChartTrendlineType.Polynomial, 4, color: line, displayRSquared: true)
        };
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { DateAxis = new OfficeChartDateAxis(null, null, null, null) }, series,
            offsets.Select(day => (45352D + day).ToString(System.Globalization.CultureInfo.InvariantCulture)).ToArray());

        Assert.Contains("R\u00B2 = 1", Texts(drawing));
        List<OfficeDrawingShape> bars = Bars(drawing);
        OfficeDrawingShape trend = drawing.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => group.Drawing.Shapes).Single(shape => shape.Shape.StrokeColor == line);
        Assert.Equal(bars[5].X - bars[0].X, trend.Shape.Width, 1);
    }

    [Fact]
    public void TrendlinesMeetPointsInTheMiddleOfTheirMonths() {
        OfficeColor line = OfficeColor.FromRgb(7, 8, 9);
        // January 15 and March 15 take the first and the third of three slots.
        var series = new OfficeSeries("Series", new[] { 2D, 4D }) {
            SeriesStyle = new OfficeChartPointStyle(Bar, showOutline: false), Trendline = new OfficeChartTrendline(OfficeChartTrendlineType.Linear, color: line)
        };
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { DateAxis = new OfficeChartDateAxis(OfficeChartDateUnit.Months, null, null, null) },
            series, new[] { "45306", "45366" });

        List<OfficeDrawingShape> bars = Bars(drawing);
        OfficeDrawingShape trend = drawing.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => group.Drawing.Shapes).Single(shape => shape.Shape.StrokeColor == line);
        Assert.Equal(bars[0].X + bars[0].Shape.Width / 2D, trend.X, 1);
        Assert.Equal(bars[1].X + bars[1].Shape.Width / 2D, trend.X + trend.Shape.Width, 1);
    }

    [Fact]
    public void DateLimitsLeaveNoOutlineWhereTheyCutAnArea() {
        OfficeColor line = OfficeColor.FromRgb(7, 8, 9);
        var details = new OfficeChartPlotDetails { DateAxis = new OfficeChartDateAxis(null, null, null, null) { Minimum = 45354D, Maximum = 45358D } };
        OfficeDrawing drawing = Render(OfficeChartType.Area, details,
            new OfficeSeries("Series", new[] { 4D, 4D, 4D }) { SeriesStyle = new OfficeChartPointStyle(Bar, outlineColor: line) }, new[] { "45352", "45356", "45360" });

        List<OfficeDrawingShape> outline = drawing.Shapes.Where(shape => shape.Shape.StrokeColor == line).ToList();
        Assert.NotEmpty(outline);
        Assert.All(outline, shape => Assert.Equal(0D, shape.Shape.Height, 3));
    }

    [Fact]
    public void DateLabelsFollowTheLabelLimitOfTheLayout() {
        var chart = new OfficeChartSnapshot(OfficeChartType.ColumnClustered,
            new OfficeChartData(new[] { "45352", "45353", "45354" }, new[] { new OfficeSeries("Series", new[] { 1D, 2D, 3D }) })) {
            Layout = new OfficeChartLayout { MaxCategoryAxisLabels = 1, PlotDetails = new OfficeChartPlotDetails { DateAxis = new OfficeChartDateAxis(null, null, null, "m/d/yyyy") } }
        };

        Assert.Equal(new[] { "3/1/2024" }, Texts(OfficeChartDrawingRenderer.Render(chart)).Where(text => text.EndsWith("/2024", StringComparison.Ordinal)));
    }

    private static double Centre(OfficeDrawing drawing, string label) =>
        drawing.Elements.OfType<OfficeDrawingText>().Where(item => item.Text == label).Select(item => item.X + item.Width / 2D).Single();

    // The label steps on PowerPoint's 538.6 point wide axes with 10 point labels.
    [Theory]
    [InlineData(70, 2)]
    [InlineData(84, 3)]
    [InlineData(120, 4)]
    [InlineData(180, 5)]
    [InlineData(360, 10)]
    [InlineData(600, 17)]
    public void MonthLabelsUseTheStepsOfTheOfficeExport(int months, int step) {
        var first = new DateTime(1960, 1, 1);
        string[] categories = { Serial(first), Serial(first.AddMonths(months - 1)) };
        OfficeChartDrawingRenderer.DateSlots slots = OfficeChartDrawingRenderer.DateSlots.Create(
            new OfficeChartDateAxis(OfficeChartDateUnit.Months, null, null, null), categories, date1904: false)!;

        Assert.Equal(months, slots.Count);
        Assert.Equal(step, slots.GetMajorSlots(538.6D / months, 10D)[1]);

        static string Serial(DateTime date) => date.ToOADate().ToString(System.Globalization.CultureInfo.InvariantCulture);
    }

    [Fact]
    public void OuterCategoryNamesAreCentredBelowTheirGroup() {
        var levels = new OfficeChartCategoryLevels(new[] { new[] { new OfficeChartCategoryGroup(0, "Wide"), new OfficeChartCategoryGroup(3, "Narrow") } }, Joined: false);
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { CategoryLevels = levels }, new[] { "A", "B", "C", "D" }, 1D, 2D, 3D, 4D);

        List<OfficeDrawingShape> bars = Bars(drawing);
        Assert.Equal(bars[1].X + bars[1].Shape.Width / 2D, Centre(drawing, "Wide"), 1);
        Assert.Equal(bars[3].X + bars[3].Shape.Width / 2D, Centre(drawing, "Narrow"), 1);
    }

    [Fact]
    public void DataTableListsEveryValueOnceAndLeavesMissingOnesEmpty() {
        var table = new OfficeChartDataTable(ShowKeys: true, ShowHorizontalBorders: true, ShowVerticalBorders: true, ShowOutline: true, Border, 1D);
        OfficeDrawing drawing = Render(OfficeChartType.ColumnClustered, new OfficeChartPlotDetails { DataTable = table }, new[] { "First", "Second", "Third" }, 131D, double.NaN, 257D);

        List<string> texts = Texts(drawing);
        // The row of categories takes the place of the axis labels.
        foreach (string text in new[] { "First", "Second", "Third", "Series", "131", "257" }) Assert.Single(texts, item => item == text);
        Assert.DoesNotContain("0", texts.Skip(texts.IndexOf("Series")));
        Assert.Contains(drawing.Shapes, shape => shape.Shape.StrokeColor == Border);
    }
}
