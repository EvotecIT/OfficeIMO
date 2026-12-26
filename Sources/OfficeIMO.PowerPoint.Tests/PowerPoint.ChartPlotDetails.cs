using System.Text;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Reads the plot details of the charts described in the PROVENANCE.md files of Documents/Charts/PlotDetails, CategoryAxes and ChartFrame.</summary>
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
