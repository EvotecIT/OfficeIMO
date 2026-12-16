using System.Text;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using Xunit;
using static OfficeIMO.Tests.WordTestPackages;

namespace OfficeIMO.Tests;

/// <summary>
/// Chart elements inside extension lists are not chart content: lookups for axes, series and the chart a drawing
/// shows read only the schema positions.
/// </summary>
public sealed class WordChartExtensionMarkupTests : IDisposable {
    private const string ExtensionUri = "{8B2E5C61-3F0A-4D7E-9C1B-2A6F4E8D0C35}";
    private const string ChartNs = "http://schemas.openxmlformats.org/drawingml/2006/chart";
    private const string McNs = "http://schemas.openxmlformats.org/markup-compatibility/2006";
    private const string Wp14Ns = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing";
    private readonly string _directory = Path.Combine(Path.GetTempPath(), "officeimo-chart-ext-" + Guid.NewGuid().ToString("N"));

    public WordChartExtensionMarkupTests() => Directory.CreateDirectory(_directory);

    public void Dispose() {
        if (Directory.Exists(_directory)) Directory.Delete(_directory, true);
    }

    [Fact]
    public void AxisIdsInsideChartExtensionsDoNotRaiseTheAxisIdSeed() {
        string path = CreateBarChart("axis-seed.docx");
        RewriteChartPart(path, xml => xml.Replace("</c:chart>",
            "<c:extLst><c:ext uri=\"" + ExtensionUri + "\"><c:axId val=\"4000000000\" /></c:ext></c:extLst></c:chart>"));

        using var document = WordDocument.Load(path);
        document.AddChart(OfficeChartType.ColumnClustered, Sales("Values", 1, 2), new OfficeChartOptions { Title = "Added" });
        document.Save();

        string addedChart = ReadChartParts(path).Single(xml => xml.IndexOf("Added", StringComparison.Ordinal) >= 0);
        foreach (Match axis in Regex.Matches(addedChart, "<c:axId[^>]*val=\"(\\d+)\"", RegexOptions.None, TimeSpan.FromSeconds(5))) {
            Assert.True(uint.Parse(axis.Groups[1].Value, System.Globalization.CultureInfo.InvariantCulture) < 4000000000U);
        }
    }

    [Fact]
    public void SeriesInsidePlotAreaExtensionsAreNotEdited() {
        string path = CreateBarChart("series.docx");
        RewriteChartPart(path, xml => xml.Replace("</c:plotArea>",
            "<c:extLst><c:ext uri=\"" + ExtensionUri + "\"><c:barChart><c:ser><c:idx val=\"0\" /><c:order val=\"0\" />" +
            "<c:tx><c:v>Decoy</c:v></c:tx><c:val><c:numLit><c:ptCount val=\"1\" /><c:pt idx=\"0\"><c:v>42</c:v></c:pt></c:numLit></c:val>" +
            "</c:ser></c:barChart></c:ext></c:extLst></c:plotArea>"));

        using (var document = WordDocument.Load(path)) {
            WordChart chart = Assert.Single(document.AllCharts);
            chart.UpdateData(Sales("Edited", 7, 8));
            chart.SetDataPointStyle(0, 1, new OfficeChartPointStyle(fillColor: OfficeColor.Parse("#FF0000")));
            document.Save();
        }

        string xml = Assert.Single(ReadChartParts(path));
        int extension = xml.IndexOf("<c:extLst><c:ext uri=\"" + ExtensionUri, StringComparison.Ordinal);
        string content = xml.Substring(0, extension);
        string decoy = xml.Substring(extension);
        Assert.Contains("<c:v>Edited</c:v>", content, StringComparison.Ordinal);
        Assert.Contains("<c:v>8</c:v>", content, StringComparison.Ordinal);
        Assert.Contains("<c:dPt>", content, StringComparison.Ordinal);
        Assert.Contains("<c:v>Decoy</c:v>", decoy, StringComparison.Ordinal);
        Assert.Contains("<c:v>42</c:v>", decoy, StringComparison.Ordinal);
        Assert.DoesNotContain("<c:dPt>", decoy, StringComparison.Ordinal);
    }

    [Fact]
    public void ChartReferenceInsideDrawingExtensionsIsNotTheDrawnChart() {
        string path = CreateBarChart("reference.docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "(<wp:docPr [^>]*?)\\s*/>",
            "$1><a:extLst xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\"><a:ext uri=\"" + ExtensionUri + "\">" +
            "<c:chart xmlns:c=\"" + ChartNs + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdMissing\" />" +
            "</a:ext></a:extLst></wp:docPr>", RegexOptions.None, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.Equal("Sales", chart.Title);
        chart.UpdateData(Sales("2025", 5, 6));
    }

    [Fact]
    public void AxisIdsThatAreNotNumbersDoNotStopTheDocumentLoading() {
        string path = CreateBarChart("axis-text.docx");
        RewriteChartPart(path, xml => xml.Replace("</c:chart>", "<c:axId val=\"not-a-number\" /></c:chart>"));

        using var document = WordDocument.Load(path);
        Assert.Equal("Sales", Assert.Single(document.AllCharts).Title);
    }

    [Fact]
    public void TitleRunsInsideVendorMarkupAreNotTitleText() {
        string path = CreateBarChart("vendor-title.docx");
        RewriteChartPart(path, xml => ReplaceFirst(xml, "<a:r>",
            "<v:meta xmlns:v=\"urn:example:vendor\"><a:r><a:t>Meta</a:t></a:r></v:meta><a:r>"));

        using (var document = WordDocument.Load(path)) {
            WordChart chart = Assert.Single(document.AllCharts);
            Assert.Equal("Sales", chart.Title);
            chart.Title("Renamed");
            document.Save();
        }

        using (var document = WordDocument.Load(path)) {
            Assert.Equal("Renamed", Assert.Single(document.AllCharts).Title);
        }
        string xml = Assert.Single(ReadChartParts(path));
        Assert.Contains("<a:t>Renamed</a:t>", xml, StringComparison.Ordinal);
        Assert.Contains("<a:t>Meta</a:t>", xml, StringComparison.Ordinal);
    }

    [Fact]
    public void ChartFrameInsideVendorDrawingMarkupIsNotTheDrawnChart() {
        string path = CreateBarChart("vendor-reference.docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "(<wp:docPr [^>]*?)\\s*/>",
            "$1><v:payload xmlns:v=\"urn:example:vendor\"><wp:inline><a:graphic xmlns:a=\"http://schemas.openxmlformats.org/drawingml/2006/main\">" +
            "<a:graphicData uri=\"" + ChartNs + "\">" +
            "<c:chart xmlns:c=\"" + ChartNs + "\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\" r:id=\"rIdMissing\" />" +
            "</a:graphicData></a:graphic></wp:inline></v:payload></wp:docPr>",
            RegexOptions.None, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.Equal("Sales", chart.Title);
        chart.UpdateData(Sales("Edited", 1, 2));
    }

    [Fact]
    public void ChartFrameInsideAlternateContentIsTheDrawnChart() {
        string path = CreateBarChart("alternate-content.docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "(<wp:(inline|anchor)\\b.*?</wp:\\2>)",
            "<mc:AlternateContent xmlns:mc=\"" + McNs + "\"><mc:Choice Requires=\"wp14\" xmlns:wp14=\"" + Wp14Ns + "\">$1</mc:Choice></mc:AlternateContent>",
            RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using (var document = WordDocument.Load(path)) {
            WordChart chart = Assert.Single(document.AllCharts);
            Assert.Equal("Sales", chart.Title);
            chart.UpdateData(Sales("Edited", 1, 2));
            chart.Name = "Sales chart";
            chart.AltText = "Sales by region";
            document.Save();
        }

        using (var document = WordDocument.Load(path)) {
            WordChart chart = Assert.Single(document.AllCharts);
            Assert.Equal("Sales chart", chart.Name);
            Assert.Equal("Sales by region", chart.AltText);
        }
        Assert.Contains("<c:v>Edited</c:v>", Assert.Single(ReadChartParts(path)), StringComparison.Ordinal);
    }

    [Fact]
    public void ChartReferenceInsideAlternateContentIsTheDrawnChart() {
        string path = CreateBarChart("alternate-reference.docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "(<c:chart\\b[^>]*/>)",
            "<mc:AlternateContent xmlns:mc=\"" + McNs + "\"><mc:Choice Requires=\"wp14\" xmlns:wp14=\"" + Wp14Ns + "\">$1</mc:Choice></mc:AlternateContent>",
            RegexOptions.None, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.Equal("Sales", chart.Title);
        chart.UpdateData(Sales("Edited", 1, 2));
    }

    [Theory]
    [InlineData("v", "rIdMissing", "{0}")]
    [InlineData("wp14", "{0}", "rIdMissing")]
    public void AlternateContentUsesTheBranchWordSelects(string requires, string choiceId, string fallbackId) {
        string path = CreateBarChart("alternate-" + requires + ".docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "<c:chart\\b([^>]*?)(\\w+):id=\"([^\"]+)\"([^>]*)/>", match => {
            string Reference(string id) => "<c:chart" + match.Groups[1].Value + match.Groups[2].Value + ":id=\"" +
                string.Format(System.Globalization.CultureInfo.InvariantCulture, id, match.Groups[3].Value) + "\"" + match.Groups[4].Value + "/>";
            return "<mc:AlternateContent xmlns:mc=\"" + McNs + "\" xmlns:v=\"urn:example:vendor\" xmlns:wp14=\"" + Wp14Ns + "\"><mc:Choice Requires=\"" + requires + "\">" + Reference(choiceId) +
                "</mc:Choice><mc:Fallback>" + Reference(fallbackId) + "</mc:Fallback></mc:AlternateContent>";
        }, RegexOptions.None, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.Equal("Sales", chart.Title);
        chart.UpdateData(Sales("Edited", 1, 2));
    }

    [Fact]
    public void SnapshotReadsTheSeriesInTheSelectedCompatibilityBranch() {
        string path = CreateBarChart("alternate-snapshot.docx");
        RewriteChartPart(path, xml => Regex.Replace(xml, "(<c:ser>.*?</c:ser>)", "<mc:AlternateContent xmlns:mc=\"" + McNs + "\" xmlns:v=\"urn:example:vendor\">" +
            "<mc:Choice Requires=\"v\"><c:ser><c:idx val=\"0\" /><c:order val=\"0\" /><c:tx><c:v>Choice</c:v></c:tx></c:ser></mc:Choice>" +
            "<mc:Fallback>$1</mc:Fallback></mc:AlternateContent>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        OfficeSeries series = Assert.Single(snapshot.Data.Series);
        Assert.Equal("2025", series.Name);
        Assert.Equal(new[] { 1d, 2d }, series.Values);
    }

    [Fact]
    public void ChartExtensionChoicesAreTheBranchWordSelects() {
        string path = CreateBarChart("alternate-c14.docx");
        RewriteChartPart(path, xml => Regex.Replace(xml, "(<c:ser>.*?</c:ser>)", "<mc:AlternateContent xmlns:mc=\"" + McNs + "\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\">" +
            "<mc:Choice Requires=\"c14\">$1</mc:Choice>" +
            "<mc:Fallback><c:ser><c:idx val=\"0\" /><c:order val=\"0\" /><c:tx><c:v>Fallback</c:v></c:tx></c:ser></mc:Fallback></mc:AlternateContent>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("2025", Assert.Single(snapshot.Data.Series).Name);
    }

    [Fact]
    public void WrappedThreeDimensionalGroupHasAFlatSnapshot() {
        string path = Path.Combine(_directory, "alternate-3d.docx");
        using (var document = WordDocument.Create(path)) {
            document.AddChart(OfficeChartType.Column3DClustered, Sales("2025", 1, 2), new OfficeChartOptions { Title = "Sales" });
            document.Save();
        }
        RewriteChartPart(path, xml => Regex.Replace(xml, "(<c:bar3DChart\\b.*?</c:bar3DChart>)", "<mc:AlternateContent xmlns:mc=\"" + McNs + "\" xmlns:v=\"urn:example:vendor\">" +
            "<mc:Choice Requires=\"v\"><v:bar3DChart /></mc:Choice><mc:Fallback>$1</mc:Fallback></mc:AlternateContent>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using var reopened = WordDocument.Load(path);
        WordChart chart = Assert.Single(reopened.AllCharts);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("2025", Assert.Single(snapshot.Data.Series).Name);
    }

    [Fact]
    public void ResolvedChartKeepsTheColorMapOverride() {
        OfficeColor? ReadAutomaticColor(string name, bool wrap) {
            string path = CreateBarChart(name);
            RewriteChartPart(path, xml => {
                xml = Regex.Replace(xml, "(<c:ser>(?:(?!</c:ser>).)*?)<c:spPr>.*?</c:spPr>", "$1", RegexOptions.Singleline, TimeSpan.FromSeconds(5));
                xml = ReplaceFirst(xml, "<c:chart>", "<c:clrMapOvr bg1=\"lt1\" tx1=\"dk1\" bg2=\"lt2\" tx2=\"dk2\" accent1=\"accent6\" accent2=\"accent5\" " +
                    "accent3=\"accent4\" accent4=\"accent3\" accent5=\"accent2\" accent6=\"accent1\" hlink=\"hlink\" folHlink=\"folHlink\" /><c:chart>");
                return wrap ? Regex.Replace(xml, "(<c:ser>.*?</c:ser>)", "<mc:AlternateContent xmlns:mc=\"" + McNs + "\" xmlns:v=\"urn:example:vendor\">" +
                    "<mc:Choice Requires=\"v\"><v:ser /></mc:Choice><mc:Fallback>$1</mc:Fallback></mc:AlternateContent>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)) : xml;
            });
            using var document = WordDocument.Load(path);
            Assert.True(Assert.Single(document.AllCharts).TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
            return Assert.Single(snapshot.Data.Series).Color;
        }

        OfficeColor? plain = ReadAutomaticColor("color-map-plain.docx", wrap: false);
        Assert.NotNull(plain);
        Assert.Equal(plain, ReadAutomaticColor("color-map-wrapped.docx", wrap: true));
    }

    [Fact]
    public void ReadingAChartLeavesItsCompatibilityBranchesAsWritten() {
        string path = CreateBarChart("alternate-read.docx");
        RewriteChartPart(path, xml => Regex.Replace(xml, "(<c:ser>.*?</c:ser>)", "<mc:AlternateContent xmlns:mc=\"" + McNs + "\" xmlns:v=\"urn:example:vendor\">" +
            "<mc:Choice Requires=\"v\"><c:ser><c:idx val=\"0\" /><c:order val=\"0\" /><c:tx><c:v>Choice</c:v></c:tx></c:ser></mc:Choice>" +
            "<mc:Fallback>$1</mc:Fallback></mc:AlternateContent>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using (var document = WordDocument.Load(path)) {
            WordChart chart = Assert.Single(document.AllCharts);
            Assert.Equal("Sales", chart.Title);
            Assert.True(chart.TryGetOfficeSnapshot(out _));
            Assert.True(chart.TryGetLayoutSnapshot(out _));
            document.Save();
        }

        string saved = Assert.Single(ReadChartParts(path));
        Assert.Contains("<c:v>Choice</c:v>", Regex.Match(saved, "<mc:Choice.*?</mc:Choice>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)).Value, StringComparison.Ordinal);
        Assert.Contains("<c:v>2025</c:v>", Regex.Match(saved, "<mc:Fallback>.*?</mc:Fallback>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)).Value, StringComparison.Ordinal);
    }

    [Fact]
    public void NestedBranchesUseNamespacesDeclaredOnTheOuterBranch() {
        string path = CreateBarChart("alternate-nested.docx");
        RewriteChartPart(path, xml => Regex.Replace(xml, "(<c:ser>.*?</c:ser>)", "<mc:AlternateContent xmlns:mc=\"" + McNs + "\">" +
            "<mc:Choice Requires=\"x\" xmlns:x=\"" + Wp14Ns + "\"><mc:AlternateContent><mc:Choice Requires=\"x\">$1</mc:Choice>" +
            "<mc:Fallback><c:ser><c:idx val=\"0\" /><c:order val=\"0\" /><c:tx><c:v>Inner fallback</c:v></c:tx></c:ser></mc:Fallback></mc:AlternateContent></mc:Choice>" +
            "</mc:AlternateContent>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        Assert.True(chart.TryGetOfficeSnapshot(out OfficeChartSnapshot snapshot));
        Assert.Equal("2025", Assert.Single(snapshot.Data.Series).Name);
    }

    [Fact]
    public void ExtentInsideAlternateContentIsTheFrameSize() {
        string path = CreateBarChart("alternate-extent.docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "(<wp:extent\\b[^>]*/>)",
            "<mc:AlternateContent xmlns:mc=\"" + McNs + "\"><mc:Choice Requires=\"wp14\" xmlns:wp14=\"" + Wp14Ns + "\">$1</mc:Choice></mc:AlternateContent>",
            RegexOptions.None, TimeSpan.FromSeconds(5)));

        using var document = WordDocument.Load(path);
        WordChart chart = Assert.Single(document.AllCharts);
        chart.Size(OfficeLength.Points(200), OfficeLength.Points(100));
        Assert.True(chart.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
        Assert.Equal(OfficeLength.Points(200).ToEmus(), layout.Width.ToEmus());
    }

    [Fact]
    public void ChartFrameInsideAlternateContentIsMeasuredAndResized() {
        string path = CreateBarChart("alternate-size.docx");
        RewritePart(path, "word/document.xml", xml => Regex.Replace(xml, "(<wp:(inline|anchor)\\b.*?</wp:\\2>)",
            "<mc:AlternateContent xmlns:mc=\"" + McNs + "\"><mc:Choice Requires=\"wp14\" xmlns:wp14=\"" + Wp14Ns + "\">$1</mc:Choice></mc:AlternateContent>",
            RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using (var document = WordDocument.Load(path)) {
            WordChart chart = Assert.Single(document.AllCharts);
            Assert.True(chart.TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
            Assert.Equal(OfficeLength.Pixels(600).ToEmus(), layout.Width.ToEmus());
            chart.Size(OfficeLength.Points(200), OfficeLength.Points(100));
            document.Save();
        }

        using (var document = WordDocument.Load(path)) {
            Assert.True(Assert.Single(document.AllCharts).TryGetLayoutSnapshot(out WordDrawingLayoutInfo layout));
            Assert.Equal(OfficeLength.Points(200).ToEmus(), layout.Width.ToEmus());
            Assert.Equal(OfficeLength.Points(100).ToEmus(), layout.Height.ToEmus());
        }
    }

    [Fact]
    public void CompatibilityBlocksOutsideThePlotStayAsWritten() {
        const string style = "<mc:AlternateContent xmlns:mc=\"" + McNs + "\"><mc:Choice Requires=\"c14\" xmlns:c14=\"http://schemas.microsoft.com/office/drawing/2007/8/2/chart\">" +
            "<c14:style val=\"102\" /></mc:Choice><mc:Fallback><c:style val=\"2\" /></mc:Fallback></mc:AlternateContent>";
        string path = CreateBarChart("alternate-style.docx");
        RewriteChartPart(path, xml => ReplaceFirst(xml, "<c:chart>", style + "<c:chart>"));

        using (var document = WordDocument.Load(path)) {
            Assert.Single(document.AllCharts).UpdateData(Sales("Edited", 1, 2));
            document.Save();
        }

        string saved = Assert.Single(ReadChartParts(path));
        Assert.Contains("<c14:style val=\"102\"", saved, StringComparison.Ordinal);
        Assert.Contains("<c:style val=\"2\"", saved, StringComparison.Ordinal);
    }

    [Fact]
    public void MissingPieLabelsAreSavedAsBlankCategories() {
        string path = Path.Combine(_directory, "blank-label.docx");
        using (var document = WordDocument.Create(path)) {
            document.AddChart(OfficeChartType.Pie, new OfficeChartData(new[] { "", "B" }, new[] { new OfficeSeries("Share", new[] { 1d, 2d }) }));
            document.Save();
        }

        string categories = Regex.Match(Assert.Single(ReadChartParts(path)), "<c:cat>.*?</c:cat>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)).Value;
        Assert.Matches("<c:pt idx=\"0\"><c:v\\s*(/>|></c:v>)", categories);
        Assert.Contains("<c:v>B</c:v>", categories, StringComparison.Ordinal);
    }

    [Fact]
    public void SeriesInsideVendorMarkupDoNotTakePointStyles() {
        string path = CreateBarChart("vendor-series.docx");
        RewriteChartPart(path, xml => ReplaceFirst(xml, "<c:ser>",
            "<v:meta xmlns:v=\"urn:example:vendor\"><c:ser><c:idx val=\"0\" /><c:order val=\"0\" /><c:tx><c:v>Decoy</c:v></c:tx></c:ser></v:meta><c:ser>"));

        using (var document = WordDocument.Load(path)) {
            Assert.Single(document.AllCharts).SetDataPointStyle(0, 1, new OfficeChartPointStyle(fillColor: OfficeColor.Parse("#FF0000")));
            document.Save();
        }

        string xml = Assert.Single(ReadChartParts(path));
        string vendor = Regex.Match(xml, "<v:meta.*?</v:meta>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)).Value;
        Assert.Contains("<c:v>Decoy</c:v>", vendor, StringComparison.Ordinal);
        Assert.DoesNotContain("<c:dPt>", vendor, StringComparison.Ordinal);
        Assert.Contains("<c:dPt>", xml.Replace(vendor, string.Empty), StringComparison.Ordinal);
    }

    [Fact]
    public void ValuesInsideVendorMarkupDoNotScaleTheCountAxis() {
        string path = CreateBarChart("vendor-count.docx");
        RewriteChartPart(path, xml => ReplaceFirst(xml, "<c:ser>",
            "<v:meta xmlns:v=\"urn:example:vendor\"><c:val><c:numLit><c:ptCount val=\"1\" /><c:pt idx=\"0\"><c:v>999999999</c:v></c:pt></c:numLit></c:val></v:meta><c:ser>"));

        using (var document = WordDocument.Load(path)) {
            Assert.Single(document.AllCharts).CountAxis();
            document.Save();
        }

        string scaling = Regex.Match(Assert.Single(ReadChartParts(path)), "<c:valAx\\b.*?</c:scaling>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)).Value;
        Assert.Contains("<c:max val=\"3\"", scaling, StringComparison.Ordinal);
    }

    [Fact]
    public void PieSliceColorGoesBeforeTheSliceOutline() {
        string path = Path.Combine(_directory, "slice-outline.docx");
        using (var document = WordDocument.Create(path)) {
            WordChart chart = document.AddChart(OfficeChartType.Pie,
                new OfficeChartData(new[] { "A", "B" }, new[] { new OfficeSeries("Share", new[] { 1d, 2d }) }));
            chart.SetPieSliceColor(0, OfficeColor.Parse("#FF0000"));
            document.Save();
        }
        RewriteChartPart(path, xml => Regex.Replace(xml, "(<c:dPt>.*?</a:solidFill>)", "$1<a:ln w=\"9525\" />",
            RegexOptions.Singleline, TimeSpan.FromSeconds(5)));

        using (var document = WordDocument.Load(path)) {
            Assert.Single(document.AllCharts).SetPieSliceColor(0, OfficeColor.Parse("#0000FF"));
            document.Save();
        }

        string point = Regex.Match(Assert.Single(ReadChartParts(path)), "<c:dPt>.*?</c:dPt>", RegexOptions.Singleline, TimeSpan.FromSeconds(5)).Value;
        Assert.Contains("0000FF", point, StringComparison.Ordinal);
        Assert.True(point.IndexOf("<a:solidFill>", StringComparison.Ordinal) < point.IndexOf("<a:ln ", StringComparison.Ordinal));
    }

    private static string ReplaceFirst(string text, string value, string replacement) {
        int index = text.IndexOf(value, StringComparison.Ordinal);
        Assert.True(index >= 0);
        return text.Substring(0, index) + replacement + text.Substring(index + value.Length);
    }

    private string CreateBarChart(string name) {
        string path = Path.Combine(_directory, name);
        using var document = WordDocument.Create(path);
        document.AddChart(OfficeChartType.ColumnClustered, Sales("2025", 1, 2), new OfficeChartOptions { Title = "Sales" });
        document.Save();
        return path;
    }

    private static OfficeChartData Sales(string name, double north, double south) =>
        new(new[] { "North", "South" }, new[] { new OfficeSeries(name, new[] { north, south }) { Color = OfficeColor.Parse("#1F4E79") } });

    private static List<string> ReadChartParts(string path) =>
        PackageEntries.Names(path).Where(name => Regex.IsMatch(name, "charts/chart\\d+\\.xml$", RegexOptions.None, TimeSpan.FromSeconds(5)))
            .Select(name => PackageEntries.ReadText(path, name)).ToList();

    private static void RewriteChartPart(string path, Func<string, string> rewrite) =>
        RewritePart(path, name => Regex.IsMatch(name, "charts/chart\\d+\\.xml$", RegexOptions.None, TimeSpan.FromSeconds(5)), rewrite);
}
