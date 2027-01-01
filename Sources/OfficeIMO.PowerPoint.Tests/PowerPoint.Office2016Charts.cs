using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint;
using Xunit;

namespace OfficeIMO.Tests;

/// <summary>Compares Office 2016 charts with the PowerPoint exports described in Documents/Charts/Office2016 and Hierarchy/PROVENANCE.md.</summary>
public sealed class PowerPointOffice2016ChartTests {
    private static readonly string Fixture = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Office2016", "office-2016-charts.pptx");
    private static readonly string Hierarchy = Path.Combine(RepositoryTestPaths.Find(), "Sources", "OfficeIMO.TestAssets", "Documents", "Charts", "Hierarchy", "hierarchy-charts.pptx");

    // Pixels of the 960 x 540 slide with the colours of the PowerPoint export.
    [Theory]
    [InlineData(1, 180, 160, "156082")] // funnel: the largest value fills the plot
    [InlineData(1, 180, 215, "FFFFFF")] // the next one is narrower and centred
    [InlineData(1, 230, 215, "156082")]
    [InlineData(5, 300, 215, "00B050")] // the fill of one bar
    [InlineData(6, 480, 300, "FFFFFF")] // a missing value keeps its place
    [InlineData(14, 200, 320, "FFFFFF")] // histogram: three values up to the underflow
    [InlineData(14, 300, 320, "156082")] // four in the first bin
    [InlineData(14, 800, 280, "156082")] // five above the overflow
    [InlineData(26, 205, 200, "156082")] // Pareto: the largest value comes first
    [InlineData(26, 418, 201, "E97132")] // the line of the shares
    [InlineData(26, 525, 365, "FFFFFF")]
    [InlineData(54, 230, 340, "FFC000")] // box: the fill of the series
    [InlineData(38, 215, 332, "156082")] // the median in the colour of the series, over a fill of its own
    [InlineData(38, 227, 356, "156082")] // a whisker
    [InlineData(54, 268, 240, "FFFFFF")] // between the whisker and the outlier
    [InlineData(63, 190, 400, "2A2A2A")] // waterfall: the outline of the chart style
    [InlineData(75, 180, 190, "E97132")] // two funnels over each other, each as wide as its own largest value
    [InlineData(75, 90, 190, "FFFFFF")]
    [InlineData(81, 313, 284, "156082")] // two histograms: the bins of each series beside those of the other
    [InlineData(81, 248, 384, "E97132")]
    [InlineData(82, 819, 444, "E97132")] // a bin that only the second series has
    [InlineData(83, 226, 404, "196B24")] // three series of names
    [InlineData(84, 224, 334, "196B24")] // two Pareto charts: the colours count the lines too
    [InlineData(84, 340, 262, "196B24")] // the first line lies below the columns of the second chart
    public void ChartsLookAsInOffice(int number, int x, int y, string expected) => AssertPixel(Render(number), x, y, expected);

    [Theory]
    [InlineData(36, 410, 340, "4EA72E")] // treemap: three tiles in the third column
    [InlineData(4, 150, 131, "FFFFFF")] // a banner over its group
    [InlineData(4, 150, 200, "156082")]
    [InlineData(17, 480, 460, "00B050")] // names are counted with their groups
    [InlineData(17, 250, 460, "7030A0")] // the fill of a group counts for its members
    [InlineData(88, 560, 250, "196B24")] // sunburst: the last of equal groups comes first
    [InlineData(88, 340, 250, "156082")]
    [InlineData(70, 330, 340, "FFFFFF")] // a name without members leaves the outer rings empty
    [InlineData(66, 320, 340, "00B050")]
    [InlineData(54, 226, 271, "0F9ED5")] // two series with names of their own: the second covers the first
    [InlineData(54, 603, 150, "196B24")]
    [InlineData(95, 655, 286, "0F9ED5")]
    [InlineData(95, 369, 407, "196B24")]
    public void NestedNamesLookAsInOffice(int number, int x, int y, string expected) => AssertPixel(Render(number, Hierarchy), x, y, expected);

    private static void AssertPixel(OfficeImageExportResult image, int x, int y, string expected) {
        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
        Assert.True(OfficePngReader.TryDecode(image.Bytes, out OfficeRasterImage? raster));
        OfficeColor actual = raster!.GetPixel(x, y), wanted = OfficeColor.Parse("#" + expected);
        Assert.True(Math.Abs(actual.R - wanted.R) <= 12 && Math.Abs(actual.G - wanted.G) <= 12 && Math.Abs(actual.B - wanted.B) <= 12,
            $"{actual.ToRgbHex()} instead of {expected}");
    }

    // Whiskers, quartiles, median, mean and outlier, with names where the file shows them. The export has the same texts.
    [Theory]
    [InlineData(39, "12", "16", "20", "24.5", "26", "48")]
    [InlineData(80, "North, 12", "North, 26", "North, 48", "North, 18", "North, 54", "South, 21.75")]
    public void BoxesHaveTheLabelsOfOffice(int number, params string[] expected) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        OfficeImageExportResult image = document.Slides[number - 1].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
        string svg = System.Text.Encoding.UTF8.GetString(image.Bytes);

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.All(expected, text => Assert.Contains(">" + text + "<", svg));
    }

    // A box takes a number for each sorted value, its quartiles, median and mean. The export shows the same numbers and values.
    [Fact]
    public void SettingsOfSingleBoxLabelsFollowTheNumbersOfOffice() {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        OfficeImageExportResult image = document.Slides[84].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
        string[] labels = System.Text.RegularExpressions.Regex.Matches(System.Text.Encoding.UTF8.GetString(image.Bytes), ">([0-9]+: [0-9.]+)<")
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value).ToArray();

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.Equal(new[] { "0: 12.0", "7: 26.0", "8: 48.0", "9: 16.0", "11: 24.5", "12: 22.2", "13: 2.0", "14: 30.0", "22: 30.5", "23: 36.0", "24: 45.5", "25: 35.2" },
            labels.OrderBy(label => int.Parse(label.Split(':')[0], System.Globalization.CultureInfo.InvariantCulture)));
    }

    // The counts and sums of both series, in the order they are drawn in. The export has the same labels.
    [Theory]
    [InlineData(86, "5 2 10 4 8 5 5 7 2")]
    [InlineData(87, "62 41 30 18 9 5 2 1 1 1 1 0")]
    public void EverySeriesHasBinsOfItsOwn(int number, string expected) {
        using PowerPointDocument document = PowerPointDocument.Load(Fixture);
        OfficeImageExportResult image = document.Slides[number - 1].ToImage(new PowerPointImageExportOptions { Format = OfficeImageExportFormat.Svg });
        IEnumerable<string> numbers = System.Text.RegularExpressions.Regex.Matches(System.Text.Encoding.UTF8.GetString(image.Bytes), ">([0-9]+)<")
            .Cast<System.Text.RegularExpressions.Match>().Select(match => match.Groups[1].Value);

        Assert.DoesNotContain(image.Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.ChartApproximation);
        Assert.StartsWith(expected + " ", string.Join(" ", numbers), StringComparison.Ordinal);
    }

    // A series names its axis, so the order of the axes means nothing.
    [Fact]
    public void ParetoAxesAreFoundByTheirSeries() {
        byte[] deck = PackageEntries.RewriteXml(File.ReadAllBytes(Fixture), "ppt/charts/chart26.xml", root => {
            var scales = root.Descendants().Where(element => element.Name.LocalName == "valScaling").Select(element => element.Parent!).ToArray();
            Assert.Equal(2, scales.Length);
            scales[1].Remove();
            scales[0].AddBeforeSelf(scales[1]);
        });
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));

        Assert.Equal(Render(26).Bytes, document.Slides[25].ToImage().Bytes);
    }

    [Fact]
    public void TotalsOfAWaterfallAreWrittenKeptAndReplaced() {
        static OfficeChartData Data(params int[]? totals) => new(new[] { "Start", "Costs", "End" }, new[] { new OfficeSeries("Amount", new[] { 90D, -40D, 50D }) { Totals = totals } });
        using var stream = new MemoryStream();
        using (PowerPointDocument created = PowerPointDocument.Create()) {
            created.AddSlide().AddChart(OfficeChartType.Waterfall, Data(2, 0, 2));
            created.Save(stream);
        }
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(stream.ToArray()));
        PowerPointChart chart = document.Slides[0].Charts.Single();
        IReadOnlyList<int>? Totals() => chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot) ? snapshot.Data.Series[0].Totals : null;

        Assert.Equal(new[] { 0, 2 }, Totals());
        chart.UpdateData(Data(null));
        Assert.Equal(new[] { 0, 2 }, Totals());
        chart.UpdateData(new OfficeChartData(new[] { "Start", "Costs" }, new[] { new OfficeSeries("Amount", new[] { 90D, -40D }) }));
        chart.UpdateData(Data(null)); // the last value came back as a change
        Assert.Equal(new[] { 0 }, Totals());
        chart.UpdateData(Data(1));
        Assert.Equal(new[] { 1 }, Totals());
        chart.UpdateData(Data());
        Assert.Empty(Totals()!);
        Assert.Throws<ArgumentOutOfRangeException>(() => Data(3));
    }

    // Every level is one step deeper into the chart, so their number has a limit.
    [Theory]
    [InlineData(1)]
    [InlineData(56)]
    public void NamesWithThousandsOfLevelsAreReported(int number) {
        byte[] deck = PackageEntries.RewriteXml(File.ReadAllBytes(Hierarchy), $"ppt/charts/chart{number}.xml", root => {
            System.Xml.Linq.XElement names = root.Descendants().Single(element => element.Name.LocalName == "strDim");
            System.Xml.Linq.XElement level = names.Elements().First(element => element.Name.LocalName == "lvl");
            names.Add(Enumerable.Range(0, 20_000).Select(_ => new System.Xml.Linq.XElement(level)));
        });
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));

        Assert.Contains(document.Slides[number - 1].ToImage().Diagnostics, diagnostic => diagnostic.Code == OfficeDiagnosticCodes.UnsupportedChart);
    }

    // Stored longer than the reader takes, or longer than the part may be at all.
    [Theory]
    [InlineData(20_000)]
    [InlineData(1_000_000)]
    public void ChartsWithAnOversizedColourPartAreReported(int length) {
        byte[] deck = PackageEntries.RewriteXml(File.ReadAllBytes(Hierarchy), "ppt/charts/colors1.xml", root => root.Add(new System.Xml.Linq.XComment(new string('x', length))));
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));

        Assert.Contains(document.Slides[0].ToImage().Diagnostics, diagnostic => diagnostic.Code is OfficeDiagnosticCodes.ChartApproximation or OfficeDiagnosticCodes.UnsupportedChart);
    }

    // Labels over pale fills are dark unless a single label has its own colour.
    [Fact]
    public void ALabelOverAPaleFillKeepsItsOwnColour() {
        byte[] deck = PackageEntries.RewriteXml(File.ReadAllBytes(Hierarchy), "ppt/charts/chart66.xml", root => {
            System.Xml.Linq.XElement labels = root.Descendants().Single(element => element.Name.LocalName == "dataLabels");
            System.Xml.Linq.XNamespace cx = labels.Name.Namespace, a = "http://schemas.openxmlformats.org/drawingml/2006/main";
            labels.Add(new System.Xml.Linq.XElement(cx + "dataLabel", new System.Xml.Linq.XAttribute("idx", 6), new System.Xml.Linq.XElement(cx + "txPr",
                new System.Xml.Linq.XElement(a + "bodyPr"), new System.Xml.Linq.XElement(a + "p", new System.Xml.Linq.XElement(a + "pPr", new System.Xml.Linq.XElement(a + "defRPr",
                    new System.Xml.Linq.XElement(a + "solidFill", new System.Xml.Linq.XElement(a + "srgbClr", new System.Xml.Linq.XAttribute("val", "0000FF")))))))));
        });
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));
        Assert.True(OfficePngReader.TryDecode(document.Slides[65].ToImage().Bytes, out OfficeRasterImage? raster));

        Assert.Contains(Enumerable.Range(0, raster!.Width * raster.Height), index => raster.GetPixel(index % raster.Width, index / raster.Width) is { R: < 60, G: < 60, B: > 200 });
    }

    [Fact]
    public void DarkLabelsFollowTheColourMapOfTheMaster() {
        byte[] deck = PackageEntries.RewriteXml(CreateDeck(OfficeChartType.Sunburst, null, out string part), part, root =>
            root.Descendants().Single(element => element.Name.LocalName == "dataLabels").Elements().Single(element => element.Name.LocalName == "txPr").Remove());
        string master = PackageEntries.Names(deck).First(name => name.StartsWith("ppt/slideMasters/slideMaster", StringComparison.Ordinal));
        byte[] mapped = PackageEntries.RewriteXml(deck, master, root => root.Elements().Single(element => element.Name.LocalName == "clrMap").SetAttributeValue("tx1", "lt1"));

        Assert.True(DarkText(mapped).R > DarkText(deck).R + 100);

        static OfficeColor DarkText(byte[] deck) {
            using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));
            Assert.True(document.Slides[0].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            return snapshot.Layout.PlotDetails!.Calculation!.Hierarchies!.Single().DarkText!.Value;
        }
    }

    [Fact]
    public void TotalsOfAWaterfallThatIsNotDrawnAreRead() {
        byte[] deck = PackageEntries.RewriteXml(CreateDeck(OfficeChartType.Waterfall, new[] { 0, 2 }, out string part), part, root =>
            root.Descendants().Single(element => element.Name.LocalName == "valScaling").SetAttributeValue("majorUnit", "0.0000001"));
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));
        PowerPointChart chart = document.Slides[0].Charts.Single();

        Assert.Equal(PowerPointImportedChartSupport.EditableWithoutRendering, chart.InspectImportedContent().Support);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal(new[] { 0, 2 }, snapshot.Data.Series[0].Totals);
    }

    // The notes that a restated chart carries mean nothing in a file.
    [Fact]
    public void AnExtensionOfAClassicChartDoesNotChangeItsType() {
        byte[] deck = PackageEntries.RewriteXml(CreateDeck(OfficeChartType.ColumnClustered, null, out string part), part, root => {
            System.Xml.Linq.XNamespace note = "urn:officeimo:chart:chartex:1", c = root.Name.Namespace;
            root.Descendants(c + "plotArea").Single().Add(new System.Xml.Linq.XElement(c + "extLst", new System.Xml.Linq.XElement(c + "ext",
                new System.Xml.Linq.XAttribute("uri", note.NamespaceName), new System.Xml.Linq.XElement(note + "calculation", new System.Xml.Linq.XAttribute("type", "Histogram")))));
        });
        using PowerPointDocument document = PowerPointDocument.Load(new MemoryStream(deck));

        Assert.True(document.Slides[0].Charts.Single().TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Null(snapshot.Layout.PlotDetails?.Calculation);
    }

    private static byte[] CreateDeck(OfficeChartType kind, int[]? totals, out string part) {
        using var stream = new MemoryStream();
        using (PowerPointDocument created = PowerPointDocument.Create()) {
            created.AddSlide().AddChart(kind, new OfficeChartData(new[] { "Start", "Costs", "End" }, new[] { new OfficeSeries("Amount", new[] { 90D, -40D, 50D }) { Totals = totals } }));
            created.Save(stream);
        }
        part = Assert.Single(PackageEntries.Names(stream.ToArray()), name => name.StartsWith("ppt/", StringComparison.Ordinal) && name.Contains("chart") && name.EndsWith(".xml", StringComparison.Ordinal) &&
            !name.Contains("style") && !name.Contains("color"));
        return stream.ToArray();
    }

    private static OfficeImageExportResult Render(int number, string? file = null) {
        using PowerPointDocument document = PowerPointDocument.Load(file ?? Fixture);
        return document.Slides[number - 1].ToImage();
    }
}
