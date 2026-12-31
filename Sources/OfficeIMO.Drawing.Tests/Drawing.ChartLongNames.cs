using System.Globalization;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Long names of Office 2016 charts, as in the exports described in Documents/Charts/Office2016/PROVENANCE.md.</summary>
public sealed class DrawingChartLongNamesTests {
    private static string Draw(OfficeChartType type, string[] names, double width, double height = 216D) =>
        OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(new OfficeChartSnapshot(type,
            new OfficeChartData(names, new[] { new OfficeSeries("Values", names.Select((_, index) => 100D - index).ToArray()) })) {
            Width = OfficeLength.Points(width), Height = OfficeLength.Points(height),
            Layout = new OfficeChartLayout { ShowLegend = false, AxisLabelFontSize = OfficeLength.Points(9D), MaxCategoryAxisLabels = 100 }
        }));

    private static string[] Names(int count, string start) => Enumerable.Range(1, count).Select(index => start + index.ToString(CultureInfo.InvariantCulture)).ToArray();

    private static List<(string Text, string Turn, double Y)> Texts(string svg, char first) =>
        Regex.Matches(svg, "<text([^>]*)>([^<]*)</text>").Cast<Match>().Where(match => match.Groups[2].Value.StartsWith(first.ToString(), StringComparison.Ordinal))
            .Select(match => (match.Groups[2].Value, Regex.Match(match.Groups[1].Value, @"rotate\((-?\d+)").Groups[1].Value,
                double.Parse(Regex.Match(match.Groups[1].Value, " y=\"([^\"]+)\"").Groups[1].Value, CultureInfo.InvariantCulture))).ToList();

    [Theory]
    [InlineData(OfficeChartType.Waterfall, 6, "Result ", 420D, "", 1, "Result 1")]
    [InlineData(OfficeChartType.Waterfall, 6, "Quarterly result of region ", 460D, "", 2, "Quarterly result…")]
    [InlineData(OfficeChartType.Pareto, 6, "Quarterly result of region ", 700D, "", 2, "Quarterly result of…")]
    [InlineData(OfficeChartType.BoxWhisker, 6, "Quarterly result of region ", 460D, "", 2, "Quarterly result…")]
    [InlineData(OfficeChartType.Waterfall, 6, "Quarterly result of region ", 340D, "-30", 0, "Quarterly result…")]
    [InlineData(OfficeChartType.Waterfall, 16, "Result ", 390D, "-60", 0, "Result 1")]
    [InlineData(OfficeChartType.Waterfall, 16, "Quarterly result of region ", 400D, "-90", 0, "Quarterly result…")]
    public void EveryNameIsShownInRowsOrTilted(OfficeChartType type, int count, string start, double width, string turn, int rows, string expected) {
        List<(string Text, string Turn, double Y)> names = Texts(Draw(type, Names(count, start), width), start[0]);

        Assert.Equal(count, names.Count);
        Assert.Equal(expected, names[0].Text);
        Assert.All(names, name => Assert.Equal(turn, name.Turn));
        if (rows == 0) return;
        Assert.Equal(rows, names.Select(name => name.Y).Distinct().Count());
        Assert.Equal(rows == 2, names[0].Y > names[1].Y);
    }

    [Fact]
    public void ATallChartShowsLongerNames() {
        string[] names = Names(16, "Quarterly result of region ");

        Assert.Equal("Quarterly…", Texts(Draw(OfficeChartType.Waterfall, names, 480D, 160D), 'Q')[0].Text);
        Assert.Equal(names, Texts(Draw(OfficeChartType.Waterfall, names, 480D, 420D), 'Q').Select(name => name.Text));
    }

    [Fact]
    public void NamesAreLeftOutOnlyWhereUprightOnesWouldTouch() {
        List<(string Text, string Turn, double Y)> names = Texts(Draw(OfficeChartType.Waterfall, Names(60, "Result "), 480D), 'R');

        Assert.Equal(new[] { "Result 1", "Result 3", "Result 5" }, names.Take(3).Select(name => name.Text));
        Assert.All(names, name => Assert.Equal("-90", name.Turn));
    }
}
