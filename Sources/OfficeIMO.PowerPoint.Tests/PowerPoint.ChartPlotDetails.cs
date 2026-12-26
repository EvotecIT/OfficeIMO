using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Reads the plot details of the charts described in the PROVENANCE.md files of Documents/Charts/PlotDetails, CategoryAxes, ChartFrame, SourceFormats and AxisDefaults.</summary>
public sealed class PowerPointChartPlotDetailsTests {
    private static string FixtureFolder => Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts");

    [Theory]
    [InlineData(1)]
    [InlineData(9, "#FFC000")]
    [InlineData(16, "#4EA72E", "#E97132")]
    [InlineData(17, "#F9F9F9", "#3F3F3F")]
    [InlineData(18)]
    [InlineData(19)]
    [InlineData(20)]
    [InlineData(21)]
    [InlineData(22, "stroke=\"#E97132\"")]
    [InlineData(24, "<linearGradient")]
    [InlineData(27, "fill=\"#FFFFFF\" stroke=\"#000000\"")]
    [InlineData(28, "#C00000")]
    [InlineData(29)]
    [InlineData(30, "#898989")]
    public void StoredPlotDetailsAreDrawnInStrictMode(int number, params string[] expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics);

        Assert.All(expected, text => Assert.Contains(text, svg, StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation && !diagnostic.Message.Contains("stock"));
    }

    // Dates between two points, outer category names, table borders and the bar colours of a chart style only appear when they are drawn.
    [Theory]
    [InlineData(2, "3/13/2024")]
    [InlineData(18, ">2023<")]
    [InlineData(19, ">Asia<")]
    [InlineData(31, "#898989")]
    [InlineData(36, "3/13/2024", "#898989")]
    [InlineData(39, "#FAE6E2", "#7D3916")]
    public void CategoryAxesAndTablesAreDrawnInStrictMode(int number, params string[] expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "CategoryAxes", "category-axes");

        Assert.All(expected, text => Assert.Contains(text, svg, StringComparison.OrdinalIgnoreCase));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // The last date of a stored limit, of forecasts by day and by month, bars that stay transparent despite a stored colour,
    // joined names beside bars, table values that a logarithmic axis cannot plot, and dates that count from 1904: months,
    // stored limits with the equation of the stored numbers, a data table and the names of an ordinary axis;
    // a group whose first category has no name, table values that are dates, and an axis lengthened for a smoothed line.
    [Theory]
    [InlineData(3, "3/8/2024", null)]
    [InlineData(19, "3/17/2024", null)]
    [InlineData(21, "2025", null)]
    [InlineData(27, "Q6", "#C00000")]
    [InlineData(35, ">North", null)]
    [InlineData(46, ">-5<", null)]
    [InlineData(49, "Mar 2024", "Feb 20")]
    [InlineData(50, "3/8/2024", "3/9/2024")]
    [InlineData(50, "+ 552.9", "2020")]
    [InlineData(51, "3/15/2024", "2020")]
    [InlineData(52, "3/15/2024", "2020")]
    [InlineData(55, ">2024<", null)]
    [InlineData(56, ">3/20/2024<", "2020")]
    [InlineData(60, ">12/26/2023<", null)]
    public void DateLimitsAndForecastsAreDrawnInStrictMode(int number, string expected, string? unexpected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "CategoryAxes", "axis-limits");

        Assert.Contains(expected, svg, StringComparison.Ordinal);
        if (unexpected != null) Assert.DoesNotContain(unexpected, svg, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // Which axes PowerPoint turns into date axes, and whose format each label shows, in the order the texts are drawn.
    [Theory]
    [InlineData(1, "|3/3/2024|3/4/2024|3/5/2024|3/6/2024|")] // Dates in between are named.
    [InlineData(5, "|3/3/2024|3/6/2024|")] // auto is 0.
    [InlineData(12, "|45352|45353|45354|45357|")] // The cells are plain numbers although the axis stores a date format.
    [InlineData(28, "|2024|2024|")]
    [InlineData(41, "|3/1/2024|45353|45354|45357|")]
    [InlineData(48, "|3/2/2024|3/3/2024|3/4/2024|")]
    [InlineData(59, "|3/1/2024|3/3/2024|3/5/2024|")] // A stored label step counts days.
    [InlineData(79, "|60%|50%|40%|")]
    [InlineData(83, "|25%|50%|38%|")]
    [InlineData(97, "|25%|0.50|0.375|60%|")]
    [InlineData(101, "|25%|0.400|50%|0.100|38%|0.300|60%|")]
    [InlineData(104, "|0.400|25%|0.100|50%|0.300|38%|60%|")]
    [InlineData(107, "|0.300|100%|90%|")]
    [InlineData(119, "|3/1/2024; 4.0|3/2/2024; 9.0|3/3/2024; 2.0|10.0|")]
    [InlineData(124, "|1,250.00; 19%|3,400.00; 50%|2,100.50; 31%|")]
    [InlineData(126, "|18.5%|50.4%|31.1%|")]
    [InlineData(136, "|1|0.9|0.8|")]
    [InlineData(142, "|3/1/2024|3/2/2024|3/3/2024|")]
    [InlineData(144, "|25%|0.50|0.375|")]
    public void AutomaticDateAxesAndSourceFormatsAreDrawnInStrictMode(int number, string expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "SourceFormats", "source-formats");

        Assert.Contains(expected, "|" + string.Join("|", Regex.Matches(svg, "<text[^>]*>([^<]*)</text>").Cast<Match>().Select(match => match.Groups[1].Value)) + "|", StringComparison.Ordinal);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // The largest bubble and the ends of both axes, measured in the PowerPoint export of the same slide.
    [Theory]
    [InlineData("bubble-axes", 5, 4, 65.6D, "0", "10", "0", "90")]
    [InlineData("bubble-axes", 8, 4, 134.7D, "-2", "12", "-20", "120")]
    [InlineData("bubble-axes", 10, 1, 65.6D, "0", "6", "0", "60")]
    [InlineData("bubble-axes", 15, 3, 65.6D, "98", "110", "0", "70")]
    [InlineData("bubble-axes", 31, 3, 65.6D, "3", "8", "35", "70")] // Bubbles outside the limits are left out.
    [InlineData("bubble-axes", 60, 4, 60.0D, "0", "10", "0", "90")]
    [InlineData("bubble-axes", 67, 4, 65.6D, "0", "10", "0", "90")] // One is negative and shown.
    [InlineData("bubble-axes", 74, 3, 65.6D, "0", "10", "0", "90")] // One has no X.
    [InlineData("bubble-axes", 76, 4, 65.6D, "0", "5", "0", "90")] // X is text.
    [InlineData("bubble-axes", 82, 2, 65.6D, "0", "5", "0", "70")]
    [InlineData("bubble-log-axes", 1, 3, 65.6D, "1", "100000", "0", "70")]
    [InlineData("bubble-log-axes", 17, 3, 65.6D, "1", "16384", "0", "70")]
    [InlineData("bubble-log-axes", 30, 2, 32.8D, "0", "5", "0", "70")] // Sizes without a Y value count for the largest one.
    [InlineData("bubble-sizes", 4, 4, 66.9D, "0", "10", "0", "100")]
    [InlineData("bubble-sizes", 18, 4, 55.4D, "0", "10", "0", "100")]
    public void BubblesAndTheirAxesHaveTheSizesOfOffice(string file, int number, int count, double largest, string left, string right, string bottom, string top) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "BubbleAxes", file + ".pptx"));
        OfficeImageExportResult image = document.Slides[number - 1].ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Svg, ChartRendering = { Fidelity = OfficeChartFidelity.Strict }
        });
        string svg = Encoding.UTF8.GetString(image.Bytes);
        double[] diameters = Regex.Matches(svg, "<ellipse [^>]*rx=\"([0-9.]+)\"").Cast<Match>().Select(match => 2D * double.Parse(match.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        string[] labels = Regex.Matches(svg, "<text[^>]*>([^<]*)</text>").Cast<Match>().Select(match => match.Groups[1].Value).ToArray();

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Equal(count, diameters.Length);
        Assert.InRange(diameters.Max(), largest - 0.3D, largest + 0.3D);
        foreach (string label in new[] { left, right, bottom, top }) Assert.Contains(label, labels);
    }

    [Fact]
    public void PointsAndNegativeColumnsHaveTheLookOfOffice() {
        // Columns without c:invertIfNegative, curves without c:smooth and series of a chart style without stored lines.
        Assert.Equal(2, Regex.Matches(RenderDefaults(104), "fill=\"#FFFFFF\" stroke=\"#000000\" stroke-width=\"0.75\"").Count);
        Assert.Single(Regex.Matches(RenderDefaults(169), "fill=\"#FFFFFF\" stroke=\"#000000\" stroke-width=\"0.75\"").Cast<Match>());
        Assert.Matches("<path d=\"M[0-9.]+ [0-9.]+(L[0-9.]+ [0-9.]+){9}", RenderDefaults(116));
        Assert.Contains("fill=\"#156082\" stroke=\"#0C445E\" stroke-width=\"1\"", RenderDefaults(140));
        Assert.Contains("stroke=\"#156082\" stroke-width=\"5\"", RenderDefaults(172));
    }

    // Numbered points, automatic limits, steps from a stored limit, large numbers, logarithmic stacks and dates before 1900.
    [Theory]
    [InlineData(1, "|3|2|1|0|1|2|3|4|")]
    [InlineData(9, "|0|North|South|East|West|")]
    [InlineData(13, "|0|North|South|")]
    [InlineData(20, "|105|100|95|90|85|80|75|")]
    [InlineData(21, "|120|100|80|60|40|20|0|")]
    [InlineData(60, "|100|98|96|94|92|90|88|86|")]
    [InlineData(68, "|1E+09|900000000|")]
    [InlineData(87, "|17|12|7|2|-3|")]
    [InlineData(166, "|13|8|3|")]
    [InlineData(94, "|100%|10%|One|")]
    [InlineData(101, "|100|10|1|0.1|One|")]
    [InlineData(165, "|1000|100|10|1|One|")]
    [InlineData(157, "|1|0|")]
    [InlineData(159, "|0|1/2/1900|2/2/1900|")]
    public void AutomaticAxesAreDrawnInStrictMode(int number, string expected) =>
        Assert.Contains(expected, "|" + string.Join("|", Regex.Matches(RenderDefaults(number), "<text[^>]*>([^<]*)</text>").Cast<Match>().Select(match => match.Groups[1].Value)) + "|", StringComparison.Ordinal);

    private static string RenderDefaults(int number) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "AxisDefaults", "axis-defaults");
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation || diagnostic.Code == "unsupported-chart");
        return svg;
    }

    // Days in a row agree with the ordinary axis beside the date axis, however many there are.
    [Fact]
    public void LongDateAxesBesideAnOrdinaryAxisAreDrawn() {
        const int count = 10_001;
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "CategoryAxes", "axis-limits.pptx"));
        PowerPointChart chart = document.Slides[52].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.PlotArea plot = space.GetFirstChild<C.Chart>()!.PlotArea!;
            foreach (C.NumberingCache cache in plot.Descendants<C.NumberingCache>()) {
                bool dates = cache.Ancestors<C.CategoryAxisData>().Any();
                cache.RemoveAllChildren<C.NumericPoint>();
                cache.PointCount!.Val = count;
                cache.Append(Enumerable.Range(0, count).Select(index => new C.NumericPoint(new C.NumericValue((dates ? 30000 + index : index % 9 + 1).ToString(System.Globalization.CultureInfo.InvariantCulture))) { Index = (uint)index }));
            }
            C.DateAxis axis = plot.GetFirstChild<C.DateAxis>()!;
            plot.InsertAfter(new C.CategoryAxis(new C.AxisId { Val = 6001 }, new C.Scaling(new C.Orientation { Val = C.OrientationValues.MinMax }), new C.Delete { Val = true },
                new C.AxisPosition { Val = C.AxisPositionValues.Bottom }, new C.CrossingAxis { Val = 5002 }), axis);
        });

        OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = new OfficeChartRenderOptions { Fidelity = OfficeChartFidelity.BestEffort }
        });

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Message.Contains("secondary one places them differently"));
        // The axis starts at serial 30000 of the 1904 date system.
        Assert.Contains(">2/19/1986<", Encoding.UTF8.GetString(image.Bytes), StringComparison.Ordinal);
    }

    // The text, lines, legend order and logarithmic labels that the PowerPoint export of these charts shows.
    [Theory]
    [InlineData(1, "font-size=\"18\"", "font-family=\"Arial", "stroke=\"#000000\"")]
    [InlineData(29, "#3F3F3F", "#595959", "fill=\"#FFFFFF\"")]
    public void AutomaticFrameIsDrawnLikePowerPoint(int number, params string[] expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out _, "ChartFrame", "chart-frame");

        Assert.All(expected, text => Assert.Contains(text, svg, StringComparison.OrdinalIgnoreCase));
    }

    [Theory]
    [InlineData(32, true)]
    [InlineData(36, false)]
    [InlineData(38, false)]
    [InlineData(39, true)]
    [InlineData(42, false)]
    [InlineData(48, false)]
    [InlineData(49, true)]
    public void LegendsListSeriesInOfficeOrder(int number, bool lastFirst) {
        string svg = Render(number, OfficeChartFidelity.Strict, out _, "ChartFrame", "chart-frame");

        int first = svg.IndexOf(">Series 1<", StringComparison.Ordinal), last = svg.IndexOf(">Series 3<", StringComparison.Ordinal);
        Assert.True(first >= 0 && last >= 0, "Both legend entries are drawn.");
        Assert.Equal(lastFirst, last < first);
    }

    // Values from 150 start at 1, a stored maximum of 5000 has no label, and labels count from a stored minimum of 20.
    [Theory]
    [InlineData(58, ">1<", ">10000<")]
    [InlineData(71, ">1000<", ">5000<")]
    [InlineData(92, ">2000<", ">5000<")]
    public void LogarithmicLabelsCountPowersFromTheMinimum(int number, string expected, string unexpected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out _, "ChartFrame", "chart-frame");

        Assert.Contains(expected, svg, StringComparison.Ordinal);
        Assert.DoesNotContain(unexpected, svg, StringComparison.Ordinal);
    }

    private static string Render(int number, OfficeChartFidelity fidelity, out IReadOnlyList<OfficeDiagnostic> diagnostics,
        string folder = "PlotDetails", string file = "plot-details") {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, folder, file + ".pptx"));
        PowerPointChart chart = document.Slides[number - 1].Charts.Single();
        OfficeImageExportResult image = chart.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg,
            ChartRendering = new OfficeChartRenderOptions { Fidelity = fidelity }
        });
        diagnostics = image.Diagnostics;
        return Encoding.UTF8.GetString(image.Bytes);
    }
}
