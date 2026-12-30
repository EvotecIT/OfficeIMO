using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;
using C = DocumentFormat.OpenXml.Drawing.Charts;

namespace OfficeIMO.Tests;

/// <summary>Reads the plot details of the charts described in the PROVENANCE.md files of Documents/Charts/PlotDetails, CategoryAxes, ChartFrame, SourceFormats, AxisDefaults, BubbleLabels, Fractions, DataLabels and SecondaryAxes.</summary>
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
    [InlineData("bubble-axes", 60, 8, 60.0D, "0", "10", "0", "90")] // Each legend key is a small bubble.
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

    // The fractions PowerPoint shows, which are not always the closest ones, in the order the labels are drawn.
    [Theory]
    [InlineData(2, "|0|1/9|1/8|1/8|1/7|1/7|1/6|1/6|1/6|1/5|")]
    [InlineData(4, "|2/7|1/3|1/3|1/3|1/3|1/3|1/3|3/8|3/8|2/5|")]
    [InlineData(6, "|1/2|1/2|1/2|1/2|1/2|5/9|5/9|4/7|4/7|3/5|")]
    [InlineData(11, "|0|0|0|1/99|1/81|1/30|5/81|10/81|1/7|")]
    [InlineData(16, "|317/433|511/583|100/111|239/242|98/99|100/101|203/204|")]
    [InlineData(19, "|1 1/9|1|2 2/7|3 1/7|13|0|5|-0|-0 2/7|-2 3/4|")]
    [InlineData(20, "|10/9|1/1|16/7|22/7|13/1|0/1|5/1|0/1|-2/7|-11/4|")]
    [InlineData(25, "|-0/1/2|0/0/1|0/0/1|0/0/1|-0/3/2|-0/1/1|0/2/1|")]
    [InlineData(26, "|-1 / 2|0 / 1|0 / 1|0 / 1|-3 / 2|-1 / 1|2 / 1|")]
    [InlineData(28, "|-4/8|0/8|0/8|0/8|-12/8|-8/8|16/8|")]
    [InlineData(24, "|0|0|1/8|1/8|4/8|4/8|4/8|1|1|1|")]
    public void FractionsAreThoseOfOffice(int number, string expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out _, "Fractions", "fractions");

        // Unused digits of the format leave blanks before the fraction.
        Assert.Contains(expected, "|" + string.Join("|", Regex.Matches(svg, "<text[^>]*>([^<]*)</text>").Cast<Match>().Select(match => match.Groups[1].Value.TrimStart())) + "|", StringComparison.Ordinal);
    }

    [Fact]
    public void FractionsHaveTheNegativeSignOfTheCulture() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "Fractions", "fractions.pptx"));
        Assert.True(document.Slides[18].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        var culture = (System.Globalization.CultureInfo)System.Globalization.CultureInfo.InvariantCulture.Clone();
        culture.NumberFormat.NegativeSign = "~";

        Assert.Contains(">~2 3/4<", OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(snapshot!, new OfficeChartRenderOptions { Culture = culture })), StringComparison.Ordinal);
    }

    // Labels with a key, everything, their own content, place, text and offset, and a series with its own settings.
    [Theory]
    [InlineData(7, 8, "30", "60", "40", "70")]
    [InlineData(12, 8, "Series 1; 2; 30; 1", "Series 1; 8; 70; 16")]
    [InlineData(57, 4, "30", "4", "40", "70")]
    [InlineData(58, 4, "30", "Own text", "40", "70")]
    [InlineData(59, 4, "30", "60", "40", "70")]
    [InlineData(61, 8, "1", "4", "9", "16", "80", "20", "90", "50")]
    [InlineData(64, 10, "30", "60", "40", "70", "9", "2", "4", "25")]
    [InlineData(79, 4, "30", "Own text", "40", "70")]
    [InlineData(81, 5, "30", "Own text", "40", "70")]
    [InlineData(82, 4, "Own text")]
    public void BubbleLabelsKeepTheSettingsOfEachPoint(int number, int circles, params string[] labels) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "BubbleLabels", "bubble-labels");

        Assert.Equal(circles, Regex.Matches(svg, "<ellipse ").Count);
        Assert.All(labels, label => Assert.Contains(">" + label + "</text>", svg, StringComparison.Ordinal));
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        if (number != 59) return;
        // The label is moved by a tenth of the chart, up and to the right.
        (double x, double y) = Place(svg);
        (double plainX, double plainY) = Place(Render(2, OfficeChartFidelity.Strict, out _, "BubbleLabels", "bubble-labels"));
        Assert.Equal(76.8D, x - plainX, 1);
        Assert.Equal(-43.2D, y - plainY, 1);

        static (double X, double Y) Place(string svg) {
            // The axis shows the same number further to the left.
            Match label = Regex.Matches(svg, "<text x=\"([0-9.]+)\" y=\"([0-9.]+)\"[^>]*text-anchor=\"middle\"[^>]*>60</text>").Cast<Match>().Single();
            return (double.Parse(label.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture), double.Parse(label.Groups[2].Value, System.Globalization.CultureInfo.InvariantCulture));
        }
    }

    // The centres of the labels in the PowerPoint export of the same slide: outside a pie, moved with and without leader lines, in two rings
    // and beside the bar of a bar-of-pie chart. Lines are leader lines or join the two plots.
    [Theory]
    [InlineData(5, 0, "10", 313.5, 115.3, "20", 233.8, 199.0, "40", 486.2, 199.0, "30", 313.5, 363.5)]
    [InlineData(39, 8, "10", 198.3, 70.1, "20", 147.4, 215.3, "40", 515.0, 199.0, "30", 371.1, 379.0)]
    [InlineData(42, 0, "10", 198.3, 70.1, "20", 147.4, 215.3, "40", 515.0, 199.0, "30", 371.1, 379.0)]
    [InlineData(58, 0, "10", 391.9, 141.4, "10", 337.3, 169.5, "20", 290.0, 216.8, "30", 337.3, 309.5, "30", 391.9, 337.5)]
    [InlineData(78, 2, "15", 249.1, 113.3, "9", 560.0, 185.6, "23", 418.7, 239.3, "8", 560.0, 250.9, "6", 560.0, 304.6)]
    public void RadialLabelsStandWhereOfficePlacesThem(int number, int lines, params object[] labels) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "DataLabels", "radial-labels.pptx"));
        OfficeImageExportResult image = document.Slides[number - 1].ToImage(new PowerPointImageExportOptions {
            Format = OfficeImageExportFormat.Svg, ChartRendering = { Fidelity = OfficeChartFidelity.Strict }
        });
        string svg = Encoding.UTF8.GetString(image.Bytes);

        (string Text, double X, double Y)[] texts = Regex.Matches(svg, "<text x=\"([0-9.]+)\" y=\"([0-9.]+)\"[^>]*>([^<]*)</text>").Cast<Match>()
            .Select(match => (match.Groups[3].Value, Number(match.Groups[1].Value), Number(match.Groups[2].Value))).ToArray();
        for (int index = 0; index < labels.Length; index += 3)
            // The baseline is 3 points below the centre.
            Assert.Contains(texts, text => text.Text == (string)labels[index] && Math.Abs(text.X - (double)labels[index + 1]) < 1.5D && Math.Abs(text.Y - 3D - (double)labels[index + 2]) < 2.5D);
        Assert.Equal(lines, Regex.Matches(svg, "<line ").Count);
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);

        static double Number(string value) => double.Parse(value, System.Globalization.CultureInfo.InvariantCulture);
    }

    // The label texts of the PowerPoint export of the same slide, in the order of the points. A label may take several lines.
    [Theory]
    [InlineData(1, "4|Slice 2|Series 1|From cell")]
    [InlineData(2, "Sum 4 pcs|Slice 2|7|Series 1: 3|6")]
    [InlineData(5, "4.00|7.0|3.0|6.0")]
    [InlineData(6, "Cached cell|7|3|6")]
    [InlineData(7, "Best|Second &amp; good|Last of all")]
    [InlineData(8, "Best; 4|Second &amp; good; 7|; 3|Last of all; 6")]
    [InlineData(11, "4|7|3|6")]
    [InlineData(12, "4|Second &amp; good; 7|3|6")]
    [InlineData(17, "1|7|From cell|6")]
    [InlineData(20, "Best; 40%|Second &amp; good; 30%|; 20%|Last of all; 10%")]
    public void LabelsShowFieldsAndTextFromCells(int number, string expected) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "DataLabels", "label-fields");

        string text = string.Concat(Regex.Matches(svg, "<text[^>]*>(?:<tspan[^>]*>)?([^<]*)<").Cast<Match>().Select(match => match.Groups[1].Value));
        Assert.Contains(expected.Replace("|", string.Empty).Replace(" ", string.Empty), text.Replace(" ", string.Empty), StringComparison.Ordinal);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // The colour of each axis line with its ticks, a hidden one, the labels of a deleted axis and its scale, and gridlines of the secondary axis.
    [Theory]
    [InlineData(4, "#FF0000", "#0000FF", "8", "100")]
    [InlineData(5, "#FF0000", null, "8", "100")]
    [InlineData(6, "#C00000", "#00B050", "8", "100")]
    [InlineData(8, "#C00000", null, "8", "100")]
    [InlineData(22, "#C00000", "#00B050", "8", "100")]
    [InlineData(7, "#C00000", null, "8", "100")]
    [InlineData(9, null, null, "8", null)]
    [InlineData(12, null, null, "100", null)]
    [InlineData(13, null, null, "100", null)]
    [InlineData(15, "#FF0000", null, "8", "100")]
    [InlineData(20, "#FF0000", "#0000FF", "8", "100")]
    public void SecondaryAxesKeepTheirOwnLook(int number, string? first, string? second, string maximum, string? secondMaximum) {
        string svg = Render(number, OfficeChartFidelity.Strict, out IReadOnlyList<OfficeDiagnostic> diagnostics, "SecondaryAxes", "secondary-axes");

        foreach (string color in new[] { "#FF0000", "#0000FF", "#C00000", "#00B050" })
            Assert.Equal(color == first || color == second, svg.IndexOf(color, StringComparison.OrdinalIgnoreCase) >= 0);
        foreach (string label in new[] { "8", "100" })
            Assert.Equal(label == maximum || label == secondMaximum ? 1 : 0, Regex.Matches(svg, ">" + label + "</text>").Count);
        Assert.DoesNotContain(diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
    }

    // Labels of both axes and of the points, divided by the units of their own axis, also when it is deleted, and powers of a logarithmic scale.
    [Theory]
    [InlineData(1, "Thousands|2.5|10", "2500")]
    [InlineData(2, "25|100", "2500|Hundreds")]
    [InlineData(3, "Hundreds|Thousands|0.04|2.5", "2500|9000")]
    [InlineData(4, "1|10|100|1000|10000", "0.1")]
    [InlineData(6, "Hundreds|0.01|0.1|100", "1000")]
    [InlineData(7, "1|10|100|1000|10000", "8")]
    [InlineData(8, "1|10|100|1000|10000", "8")]
    [InlineData(11, "Thousands|4000|0.25", "250")]
    [InlineData(12, "Thousands|250|2.5", "2500")]
    [InlineData(16, "Hundreds|Thousands|2.5", "2500|9000")]
    public void SecondaryAxesKeepTheirScaleAndUnits(int number, string shown, string absent) {
        string svg = Render(number, OfficeChartFidelity.Strict, out _, "SecondaryAxes", "secondary-scales");

        Assert.All(shown.Split('|'), text => Assert.Contains(">" + text + "</text>", svg));
        Assert.All(absent.Split('|'), text => Assert.DoesNotContain(">" + text + "</text>", svg));
    }

    // Beside a deleted axis both groups share bounds and logarithmic base, but each runs in its own direction.
    [Theory]
    [InlineData(9, true, false)]
    [InlineData(10, false, true)]
    [InlineData(13, true, true)]
    public void ADeletedAxisKeepsItsDirection(int number, bool columnsStandOnTheFloor, bool smallestIsHighest) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "SecondaryAxes", "secondary-scales.pptx"));
        Assert.True(document.Slides[number - 1].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot!);
        OfficeDrawingShape[] ShapesOf(int series) {
            OfficeColor color = snapshot!.Data.Series[series].Color!.Value;
            // A logarithmic axis cuts its line to the plot.
            return drawing.Shapes.Concat(drawing.Elements.OfType<OfficeDrawingGroup>().SelectMany(group => group.InnerDrawing.Shapes)).Where(shape => shape.Shape.FillColor == color && shape.Shape.Width > 1D && shape.Shape.Height > 1D).ToArray();
        }

        OfficeDrawingShape[] columns = ShapesOf(0);
        Assert.Equal(4, columns.Length);
        Assert.Single(columns.Select(column => Math.Round(columnsStandOnTheFloor ? column.Y + column.Shape.Height : column.Y, 2)).Distinct());
        Assert.True(columns.Select(column => Math.Round(column.Shape.Height, 2)).Distinct().Count() > 1);
        // The third point of the line has the largest or smallest value.
        OfficeDrawingShape[] markers = ShapesOf(1).OrderBy(marker => marker.X).ToArray();
        Assert.Equal(4, markers.Length);
        Assert.Equal(smallestIsHighest ? markers.Min(marker => marker.Y) : markers.Max(marker => marker.Y), markers[2].Y, 3);
    }

    // Nothing of a deleted axis is seen, whatever its look stores.
    [Theory]
    [InlineData(12, "r")]
    [InlineData(13, "l")]
    public void TheLookOfADeletedAxisDoesNotMatter(int number, string position) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "SecondaryAxes", "secondary-axes.pptx"));
        PowerPointChart chart = document.Slides[number - 1].Charts.Single();
        string plain = Draw(chart);
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.ValueAxis axis = space.Descendants<C.ValueAxis>().Single(item => item.AxisPosition!.Val!.InnerText == position);
            Assert.True(axis.GetFirstChild<C.Delete>()!.Val!.Value);
            axis.RemoveAllChildren<C.TextProperties>();
            axis.RemoveAllChildren<C.ChartShapeProperties>();
            axis.AddChild(new C.TextProperties("<c:txPr xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                "<a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"4000\"><a:latin typeface=\"Georgia\"/></a:defRPr></a:pPr></a:p></c:txPr>"), true);
            axis.AddChild(new C.ChartShapeProperties("<c:spPr xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                "<a:ln w=\"9525\" cmpd=\"dbl\"/></c:spPr>"), true);
        });

        Assert.Equal(plain, Draw(chart));

        static string Draw(PowerPointChart chart) {
            Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
            return OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(snapshot!));
        }
    }

    // Both groups follow the steps of the axis that is left, also when its text is much larger than that of the other one.
    [Fact]
    public void EqualValuesHaveEqualHeightsWhenOneValueAxisIsDeleted() {
        using PowerPointDocument document = PowerPointDocument.Create();
        PowerPointChart chart = document.AddSlide().AddChart(OfficeChartType.ColumnClustered, new OfficeChartData(new[] { "A" }, new[] {
            new OfficeSeries("First", new[] { 7D }) { Color = OfficeColor.FromRgb(1, 1, 1) },
            new OfficeSeries("Second", new[] { 7D }) { Color = OfficeColor.FromRgb(2, 2, 2), ChartType = OfficeChartType.ColumnClustered, AxisGroup = OfficeChartAxisGroup.Secondary }
        }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            foreach (C.ValueAxis axis in space.Descendants<C.ValueAxis>()) {
                bool primary = axis.AxisPosition!.Val!.InnerText == "l";
                if (primary) axis.GetFirstChild<C.Delete>()!.Val = true;
                axis.RemoveAllChildren<C.TextProperties>();
                if (!primary) axis.AddChild(new C.TextProperties("<c:txPr xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                    "<a:bodyPr/><a:p><a:pPr><a:defRPr sz=\"6000\"/></a:pPr></a:p></c:txPr>"), true);
            }
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot!);
        double Height(byte color) => drawing.Shapes.Where(shape => shape.Shape.FillColor == OfficeColor.FromRgb(color, color, color)).Max(shape => shape.Shape.Height);
        Assert.Equal(Height(1), Height(2), 3);
        // The scale has fewer steps than one with ordinary text.
        Assert.InRange(drawing.Elements.OfType<OfficeDrawingText>().Count(text => double.TryParse(text.Text, out _)), 2, 6);
    }

    // The title of the primary axis stands outside the low labels of the secondary one.
    [Fact]
    public void LowSecondaryLabelsLeaveRoomForThePrimaryTitle() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "SecondaryAxes", "secondary-axes.pptx"));
        Assert.True(document.Slides[10].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));

        OfficeDrawingText[] texts = OfficeChartDrawingRenderer.Render(snapshot! with { Layout = snapshot.Layout with { ValueAxisTitle = "Primary" } })
            .Elements.OfType<OfficeDrawingText>().ToArray();
        OfficeDrawingText title = texts.Single(text => text.Text == "Primary");
        OfficeDrawingText label = texts.Single(text => text.Text == "100");
        // A quarter turn about the centre of rotation.
        double right = title.RotationCenterX + title.Y + title.Height - title.RotationCenterY;
        Assert.True(right <= label.X + 1D, right + " > " + label.X);
    }

    // Neighbouring small slices push their labels apart, also when the pie starts between them.
    [Theory]
    [InlineData(1D, 1D, 98D)]
    [InlineData(1D, 98D, 1D)]
    [InlineData(.1, .1, .1, 99.7)]
    [InlineData(.1, 99.7, .1, .1)]
    [InlineData(.1, .1, .1, .1, 99.6)]
    [InlineData(0D, 0D, 0D, 1D)]
    [InlineData(0D, 1D, 0D, 0D)]
    [InlineData(1D, 0D, 0D, 0D, 0D)]
    public void LabelsOfNeighbouringSmallSlicesKeepApart(params double[] shares) {
        using PowerPointDocument document = PowerPointDocument.Create();
        PowerPointChart chart = document.AddSlide().AddChart(OfficeChartType.Pie,
            new OfficeChartData(shares.Select((_, index) => "Label " + index).ToArray(), new[] { new OfficeSeries("Share", shares) }));
        chart.DataLabels(showValue: false, showCategoryName: true).DataLabelPosition(OfficeChartDataLabelPosition.BestFit);

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot! with { Layout = snapshot.Layout with { ShowLegend = false } });
        string large = "Label " + Array.IndexOf(shares, shares.Max());
        OfficeDrawingText[] small = drawing.Elements.OfType<OfficeDrawingText>().Where(text => text.Text.StartsWith("Label", StringComparison.Ordinal) && text.Text != large).ToArray();
        Assert.Equal(shares.Length - 1, small.Length);
        AssertLabelsKeepApart(small, snapshot);
    }

    // The combined slice of a pie with a second plot stands before the first slice, though it is the last point,
    // and the labels of the second pie make room only for each other.
    [Fact]
    public void CrowdedLabelsKeepApartOnBothPiesOfAPieOfPie() {
        double[] shares = { .1, 99.6, .1, .1, .1, .0002, .0002, .1 };
        using PowerPointDocument document = PowerPointDocument.Create();
        PowerPointChart chart = document.AddSlide().AddChart(OfficeChartType.PieOfPie,
            new OfficeChartData(shares.Select((_, index) => "Label " + index).ToArray(), new[] { new OfficeSeries("Share", shares) }));
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            foreach (C.ShowCategoryName flag in space.Descendants<C.ShowCategoryName>()) flag.Val = true;
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        OfficeDrawing drawing = OfficeChartDrawingRenderer.Render(snapshot! with { Layout = snapshot.Layout with { ShowLegend = false } });
        OfficeDrawingText[] labels = drawing.Elements.OfType<OfficeDrawingText>().Where(text => text.Text.StartsWith("Label", StringComparison.Ordinal) || text.Text == "Other").ToArray();
        Assert.Equal(shares.Length + 1, labels.Length);
        AssertLabelsKeepApart(labels, snapshot);
        // The slices run clockwise from the right, so the combined slice is the upper one.
        Assert.True(labels.Single(text => text.Text == "Other").Y < labels.Single(text => text.Text == "Label 0").Y);
    }

    private static void AssertLabelsKeepApart(OfficeDrawingText[] small, OfficeChartSnapshot snapshot) {
        double width = snapshot.Layout.DataLabelFontSize.ToPoints() * 3.2D, height = snapshot.Layout.DataLabelFontSize.ToPoints() * .9D;
        for (int one = 0; one < small.Length; one++)
            for (int other = 0; other < one; other++) {
                double across = Math.Abs(small[one].X + small[one].Width / 2D - small[other].X - small[other].Width / 2D), down = Math.Abs(small[one].Y - small[other].Y);
                Assert.True(across >= width || down >= height, small[one].Text + ", " + small[other].Text + ": " + across + ", " + down);
            }
    }

    // A range without its texts is reported, and a field whose stored text is empty keeps its own colour.
    [Fact]
    public void CellRangesWithoutTextsAreReportedAndEmptyFieldsKeepTheirFormat() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "DataLabels", "label-fields.pptx"));
        PowerPointChart field = document.Slides[0].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(field, space => {
            DocumentFormat.OpenXml.Drawing.Field value = space.Descendants<DocumentFormat.OpenXml.Drawing.Field>().Single(item => item.Type!.Value == "VALUE");
            value.Text!.Text = string.Empty;
            value.RunProperties!.InnerXml = "<a:solidFill xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:srgbClr val=\"123456\"/></a:solidFill>";
        });
        Assert.True(field.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Contains(OfficeChartDrawingRenderer.Render(snapshot!).Elements.OfType<OfficeDrawingText>(), text => text.Text == "4" && text.Color == OfficeColor.Parse("#123456"));

        PowerPointChart cells = document.Slides[7].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(cells, space => space.Descendants().Single(element => element.LocalName == "dlblRangeCache").Remove());
        Assert.False(cells.TryGetOfficeSnapshot(out _));
        OfficeImageExportResult image = cells.ToImage(new OfficeChartImageExportOptions {
            Format = OfficeImageExportFormat.Svg, ChartRendering = new OfficeChartRenderOptions { Fidelity = OfficeChartFidelity.BestEffort }
        });
        Assert.Contains(image.Diagnostics, item => item.Code == OfficeDiagnosticCodes.ChartApproximation && item.Message.Contains("not stored in the chart"));

        // A deleted label needs no text, whatever it would show.
        PowerPointPackageFixture.EditChartSpace(cells, space => {
            foreach (var flag in space.Descendants().Where(element => element.LocalName == "showDataLabelsRange").ToArray()) {
                C.DataLabel? point = flag.Ancestors<C.DataLabel>().FirstOrDefault();
                if (point == null) flag.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("val", string.Empty, "0"));
            }
            C.DataLabels labels = space.Descendants<C.DataLabels>().First();
            labels.RemoveAllChildren<C.DataLabel>();
            labels.InsertAt(new C.DataLabel("<c:dLbl xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\"><c:idx val=\"0\"/><c:delete val=\"1\"/><c:extLst><c:ext uri=\"{CE6537A1-D6FC-4f65-9D91-7224C49458BB}\">" +
                "<c15:showDataLabelsRange xmlns:c15=\"http://schemas.microsoft.com/office/drawing/2012/chart\" val=\"1\"/></c:ext></c:extLst></c:dLbl>"), 0);
        });
        Assert.True(cells.TryGetOfficeSnapshot(out _));
    }

    // Labels from cells are the choice of a series, although none of the usual content is on.
    [Fact]
    public void LabelsForTheWholeChartLeaveLabelsFromCellsAlone() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "DataLabels", "label-fields.pptx"));
        PowerPointChart chart = document.Slides[6].Charts.Single();
        string before = SeriesLabels();
        Assert.Contains("showDataLabelsRange", before);

        chart.DataLabels(showValue: true).ClearDataLabels();

        Assert.Equal(before, SeriesLabels());

        string SeriesLabels() {
            string labels = string.Empty;
            PowerPointPackageFixture.EditChartSpace(chart, space => labels = string.Concat(space.Descendants<C.DataLabels>().Where(item => item.Parent!.LocalName == "ser").Select(item => item.OuterXml)));
            return labels;
        }
    }

    // The ellipsis takes the room of the letters before it, also when each letter is a run of its own.
    [Fact]
    public void CutLabelsOfManyRunsStayInsideTheirWidth() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "DataLabels", "label-fields.pptx"));
        PowerPointChart chart = document.Slides[38].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.DataLabel label = space.Descendants<C.DataLabel>().First();
            label.RemoveAllChildren<C.ChartText>();
            label.AddChild(new C.ChartText("<c:tx xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:rich><a:bodyPr/><a:p>" +
                string.Concat(Enumerable.Range(0, 300).Select(index => "<a:r><a:rPr b=\"" + index % 2 + "\"/><a:t>i</a:t></a:r>")) + "</a:p></c:rich></c:tx>"), true);
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        OfficeDrawingText[] letters = OfficeChartDrawingRenderer.Render(snapshot!).Elements.OfType<OfficeDrawingText>().Where(text => text.Text.Trim('i', '…').Length == 0 && text.Text.Length > 0).ToArray();
        OfficeDrawingText end = letters.Single(text => text.Text.EndsWith("…", StringComparison.Ordinal));
        double[] full = letters.Where(text => text.Y < end.Y - 1D).Select(text => text.X + text.Width).ToArray();
        Assert.NotEmpty(full);
        Assert.True(end.X + end.Width <= full.Max() + 3D, end.X + end.Width + " > " + full.Max());
    }

    // An empty first paragraph keeps its line, which shows the ellipsis when the label has no room for more.
    [Theory]
    [InlineData(0.5, "Note")]
    [InlineData(0.001, "…")]
    public void LabelsKeepAnEmptyFirstParagraph(double height, string expected) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "DataLabels", "label-fields.pptx"));
        PowerPointChart chart = document.Slides[38].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.DataLabel label = space.Descendants<C.DataLabel>().First();
            label.RemoveAllChildren<C.ChartText>();
            label.AddChild(new C.ChartText("<c:tx xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:rich><a:bodyPr/>" +
                "<a:p/><a:p><a:r><a:t>Note</a:t></a:r></a:p></c:rich></c:tx>"), true);
            foreach (var item in label.Descendants().Where(element => element.LocalName == "h").ToArray())
                item.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("val", string.Empty, height.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Equal("\nNote", string.Concat(snapshot!.Layout.DataLabelOverrides!.Values.Single(label => label.Text?.Any(run => run.Text == "Note") == true).Text!.Select(run => run.Text)));
        Assert.Equal(expected, OfficeChartDrawingRenderer.Render(snapshot).Elements.OfType<OfficeDrawingText>().Single(text => text.Text is "Note" or "…").Text);
    }

    // Labels that break or cut a long word keep characters of two code units whole, whatever stands before them.
    [Theory]
    [InlineData("", 0.05)]
    [InlineData("x", 0.05)]
    [InlineData("", 0.06)]
    [InlineData("x", 0.06)]
    [InlineData("x", 0.001)]
    public void BrokenLabelsKeepCharactersWhole(string before, double width) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "DataLabels", "label-fields.pptx"));
        PowerPointChart chart = document.Slides[38].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(chart, space => {
            C.DataLabel label = space.Descendants<C.DataLabel>().First();
            label.RemoveAllChildren<C.ChartText>();
            label.AddChild(new C.ChartText("<c:tx xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><c:rich><a:bodyPr/><a:p><a:r><a:t>" +
                before + string.Concat(Enumerable.Repeat("\U0001F600", 60)) + "</a:t></a:r></a:p></c:rich></c:tx>"), true);
            foreach (var item in label.Descendants().Where(element => element.LocalName == "w").ToArray())
                item.SetAttribute(new DocumentFormat.OpenXml.OpenXmlAttribute("val", string.Empty, width.ToString(System.Globalization.CultureInfo.InvariantCulture)));
        });

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        string[] lines = OfficeChartDrawingRenderer.Render(snapshot!).Elements.OfType<OfficeDrawingText>().Select(text => text.Text).Where(text => text.Any(char.IsSurrogate)).ToArray();
        Assert.True(lines.Length > 1);
        Assert.Contains(lines, line => line.EndsWith("…", StringComparison.Ordinal));
        Assert.All(lines, line => Assert.DoesNotContain("\uFFFD", Encoding.UTF8.GetString(Encoding.UTF8.GetBytes(line)), StringComparison.Ordinal));
    }

    // The box of a label belongs to that label, also when only its typed text shows it.
    [Theory]
    [InlineData(58)]
    [InlineData(79)]
    public void TypedBubbleLabelsKeepTheirOwnBox(int number) {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "BubbleLabels", "bubble-labels.pptx"));
        PowerPointChart chart = document.Slides[number - 1].Charts.Single();
        PowerPointPackageFixture.EditChartSpace(chart, space => space.Descendants<C.DataLabel>().Single().GetFirstChild<C.ChartText>()!
            .InsertAfterSelf(new C.ChartShapeProperties("<c:spPr xmlns:c=\"http://schemas.openxmlformats.org/drawingml/2006/chart\" xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
                "<a:solidFill><a:srgbClr val=\"FFFF00\"/></a:solidFill><a:ln w=\"12700\"><a:solidFill><a:srgbClr val=\"FF0000\"/></a:solidFill></a:ln></c:spPr>")));

        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        string svg = OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(snapshot!));
        Assert.Single(Regex.Matches(svg, "<rect [^>]*fill=\"#FFFF00\" stroke=\"#FF0000\"").Cast<Match>());
        Assert.Contains(">Own text</text>", svg, StringComparison.Ordinal);
    }

    // A field is drawn when the label shows nothing else, and a caller can hide all labels.
    [Fact]
    public void BubbleLabelsShowFieldsAndCanBeHidden() {
        using PowerPointDocument document = PowerPointDocument.Load(Path.Combine(FixtureFolder, "BubbleLabels", "bubble-labels.pptx"));
        Assert.Contains(">60</text>", Render(80, OfficeChartFidelity.Strict, out _, "BubbleLabels", "bubble-labels"), StringComparison.Ordinal);

        Assert.True(document.Slides[57].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot? snapshot));
        Assert.Contains("Own text", OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(snapshot!)), StringComparison.Ordinal);
        OfficeChartSnapshot hidden = snapshot! with { Layout = snapshot.Layout with { ShowDataLabels = false } };
        Assert.DoesNotContain("Own text", OfficeDrawingSvgExporter.ToSvg(OfficeChartDrawingRenderer.Render(hidden)), StringComparison.Ordinal);
    }

    [Fact]
    public void LogarithmicChartsBelowOneHaveTheLookOfOffice() {
        // Bars below the crossing are inverted, and the vertical axis of a scatter chart stands at 0.5 and not at 1.
        Assert.Equal(new[] { 1, 3, 3, 0 }, new[] { 61, 62, 93, 94 }.Select(number =>
            Regex.Matches(Frame(number), "fill=\"#FFFFFF\" stroke=\"#000000\" stroke-width=\"0.75\"").Count));
        // In a stack the value of each bar counts, not where it ends.
        Assert.Equal(new[] { 4, 2, 10 }, new[] { 100, 101, 173 }.Select(number =>
            Regex.Matches(RenderDefaults(number), "fill=\"#FFFFFF\" stroke=\"#000000\" stroke-width=\"0.75\"").Count));
        double[] lines = Regex.Matches(Frame(74), "<line x1=\"([0-9.]+)\" y1=\"[0-9.]+\" x2=\"([0-9.]+)\"[^>]*stroke=\"#000000\"").Cast<Match>()
            .SelectMany(match => new[] { match.Groups[1].Value, match.Groups[2].Value }).Select(value => double.Parse(value, System.Globalization.CultureInfo.InvariantCulture)).Distinct().OrderBy(value => value).ToArray();
        Assert.Equal(3, lines.Length);
        Assert.Equal(1D + Math.Log10(0.5D) / 2D, (lines[1] - lines[0]) / (lines[2] - lines[0]), 3);

        static string Frame(int number) => Render(number, OfficeChartFidelity.Strict, out _, "ChartFrame", "chart-frame");
    }

    [Fact]
    public void TheLegendListsThePointsOfASeriesWithAPointFill() {
        // The names stand at the axis and in the legend, with an inverted box for each negative column and key.
        string svg = RenderDefaults(111);
        Assert.All(new[] { "North", "South", "East", "West" }, name => Assert.Equal(2, Regex.Matches(svg, ">" + name + "</text>").Count));
        Assert.DoesNotContain("Series 1", svg, StringComparison.Ordinal);
        Assert.Equal(4, Regex.Matches(svg, "fill=\"#FFFFFF\" stroke=\"#000000\" stroke-width=\"0.75\"").Count);
        Assert.Contains(">Series 1</text>", RenderDefaults(112), StringComparison.Ordinal);
    }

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
