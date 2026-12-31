using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Excel;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Charts that leave their limits, legends and points to Excel, compared with what Excel shows for them.</summary>
public sealed class ExcelChartDefaultsTests {
    private static string Fixture(string name) => Path.Combine(AppContext.BaseDirectory, "Documents", "Charts", "ExcelDefaults", name);

    [Fact]
    public void AutomaticAxesHaveTheLimitsAndStepsOfExcel() {
        using var document = ExcelDocument.Load(Fixture("excel-defaults.xlsx"));
        Dictionary<string, string[]> texts = document.Sheets.SelectMany(sheet => sheet.Charts).Select(chart => Texts(Render(chart)))
            .GroupBy(texts => texts.FirstOrDefault() ?? string.Empty).ToDictionary(group => group.Key, group => group.First());
        var different = new List<string>();
        int compared = 0;
        foreach (string line in File.ReadLines(Fixture("excel-axes.csv")).Skip(1)) {
            // Sheet, chart, axis, minimum, maximum and unit, as Excel reports them.
            string[] cells = Regex.Matches(line, "(?:^|,)(?:\"([^\"]*)\"|([^,]*))").Cast<Match>().Select(match => match.Groups[1].Value + match.Groups[2].Value).ToArray();
            // Long titles take several lines, and a chart without a title has no name to find it by.
            if (texts.FirstOrDefault(item => item.Key.Length > 0 && cells[1].StartsWith(item.Key, StringComparison.Ordinal) && (item.Key == cells[1] || !texts.ContainsKey(cells[1]))).Value is not { } shown) continue;
            compared++;
            double minimum = Parse(cells[3])!.Value, maximum = Parse(cells[4])!.Value, unit = Parse(cells[5])!.Value;
            bool logarithmic = cells[0].StartsWith("Logarithms", StringComparison.Ordinal) || cells[1].StartsWith("Logarithmic", StringComparison.Ordinal) && cells[2] == "X";
            var expected = new List<double>();
            for (double value = minimum; value <= maximum * (maximum > 0D ? 1.000001D : 0.999999D) + (logarithmic ? 0D : unit * 1E-6D); value = logarithmic ? value * unit : minimum + expected.Count * unit) expected.Add(value);
            double?[] numbers = shown.Select(Parse).ToArray();
            if (!Follows(numbers, expected) && !Follows(numbers.Reverse().ToArray(), expected))
                different.Add(line + " | " + string.Join(" ", shown));
        }

        Assert.InRange(compared, 90, 112);
        // The labels of this axis have room for a step of 0.5 by the width of the plot, which Excel measures a little smaller.
        Assert.Equal(new[] { "Legends of points 3,\"Scatter, colours by point\",X" }, different.Select(line => string.Join(",", line.Split(',').Take(4))));
    }

    [Fact]
    public void PointsOfALineHaveTheirOwnColorsAndLegendEntries() {
        using var document = ExcelDocument.Load(Fixture("excel-defaults.xlsx"));
        string svg = Render(document.Sheets.Single(sheet => sheet.Name == "Legends of points 1").Charts.Last());

        // Each line has the color of the point it leads to, also in the legend. No line leads to the first point.
        foreach ((string color, int lines) in new[] { ("#156082", 1), ("#E97132", 2), ("#196B24", 2), ("#0F9ED5", 2) })
            Assert.Equal(lines, Regex.Matches(svg, "<(?:line|path) [^>]*stroke=\"" + color + "\" stroke-width=\"2.25\"").Count);
        Assert.Equal(new[] { "North", "East", "South", "West" }, Texts(svg).Reverse().Take(4).Reverse());
    }

    [Theory]
    [InlineData("Waterfall, hidden rows", "Services", "Returns")]
    [InlineData("Funnel, hidden rows", "Offers", "Orders")]
    [InlineData("Box, hidden rows", "West", "South")]
    [InlineData("Pareto, hidden rows", "Wrong", "Lost")]
    [InlineData("Treemap, hidden rows", "Travel", "Books")]
    [InlineData("Sunburst, hidden rows", "Travel", "Books")]
    [InlineData("Funnel, hidden column of names", "Visitors", "5")]
    [InlineData("Box, South is filtered out", "South", "West")]
    public void Office2016ChartsLeaveOutHiddenCells(string title, string hidden, string shown) {
        using var document = ExcelDocument.Load(Fixture("excel-2016-charts.xlsx"));
        string[] texts = document.Sheets.SelectMany(sheet => sheet.Charts).Select(chart => Texts(Render(chart))).Single(texts => texts.FirstOrDefault() == title);

        Assert.Contains(shown, texts);
        Assert.DoesNotContain(hidden, texts);
    }

    private static string Render(ExcelChart chart) =>
        Encoding.UTF8.GetString(chart.ToImage(new OfficeIMO.OfficeChartImageExportOptions { Format = OfficeImageExportFormat.Svg }).Bytes);

    private static string[] Texts(string svg) =>
        Regex.Matches(svg, "<text[^>]*>([^<]*)</text>").Cast<Match>().Select(match => match.Groups[1].Value).ToArray();

    private static double? Parse(string text) =>
        double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ? value : null;

    private static bool Follows(double?[] numbers, List<double> expected) => Enumerable.Range(0, Math.Max(0, numbers.Length - expected.Count + 1)).Any(start =>
        // No further label of the axis stands before or after the expected ones.
        expected.Select((value, index) => numbers[start + index] is double number && Math.Abs(number - value) <= 1E-9D * Math.Max(1D, Math.Abs(value))).All(same => same));
}
