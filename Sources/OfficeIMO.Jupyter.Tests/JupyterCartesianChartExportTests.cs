using System.Globalization;
using System.Net;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Jupyter.Html;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterCartesianChartExportTests {
    [Fact]
    public void DrawsNumericHeatmapGapsAndAlignedSubplotsFromSavedPlotlyOutputs() {
        using var notebook = JupyterDocument.Load(Path.Combine(AppContext.BaseDirectory, "Fixtures", "AdvancedOutputs",
            "Charts", "plotly-interactive.ipynb"));

        OfficeConversionReport report = null!;
        string html = notebook.ToHtml(new() { OnReport = r => report = r });

        XDocument[] figures = Regex.Matches(html, "src=\"data:image/svg\\+xml;base64,([^\"]+)\"").Cast<Match>()
            .Select(match => XDocument.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(match.Groups[1].Value))))
            .ToArray();
        XElement heatmap = Assert.Single(figures, figure => figure.Root!.Value.Contains("Station temperature heatmap", StringComparison.Ordinal)).Root!;
        XElement subplots = Assert.Single(figures, figure => figure.Root!.Value.Contains("Field survey comparison", StringComparison.Ordinal)).Root!;
        Assert.Contains("Sampling hour", heatmap.Value, StringComparison.Ordinal);
        Assert.Contains("Depth", heatmap.Value, StringComparison.Ordinal);
        Assert.Contains("Temperature", heatmap.Value, StringComparison.Ordinal);

        // The independent Plotly.py fixture has four hours at three depths, with the upper row's
        // second cell unmeasured. Paint only the other eleven tiles, with the gap in that column.
        XNamespace svg = heatmap.Name.Namespace;
        XElement[] tiles = heatmap.Descendants(svg + "rect").Where(rectangle =>
            Number(rectangle, "width") is > 70 and < 125 && Number(rectangle, "height") is > 55 and < 110).ToArray();
        Assert.Equal(11, tiles.Length);
        IGrouping<double, XElement>[] rows = tiles.GroupBy(tile => Number(tile, "y")).OrderBy(row => row.Key).ToArray();
        Assert.Equal(new[] { 3, 4, 4 }, rows.Select(row => row.Count()).ToArray());
        double[] columnPositions = rows[1].Select(tile => Number(tile, "x")).OrderBy(x => x).ToArray();
        Assert.DoesNotContain(rows[0], tile => Number(tile, "x") == columnPositions[1]);

        XElement firstTitle = Assert.Single(subplots.Descendants(svg + "text"), text => text.Value == "Water temperature");
        XElement secondTitle = Assert.Single(subplots.Descendants(svg + "text"), text => text.Value == "Samples per station");
        Assert.True(Number(firstTitle, "x") < Number(secondTitle, "x"));
        Assert.Contains("Degrees Celsius", subplots.Value, StringComparison.Ordinal);
        Assert.Contains("Sample count", subplots.Value, StringComparison.Ordinal);
        foreach (string series in new[] { "Surface", "Day 1", "Day 2" }) {
            XElement label = Assert.Single(subplots.Descendants(svg + "text"), text => text.Value == series);
            Assert.True(Number(label, "x") > Number(secondTitle, "x"));
        }
        Assert.Contains(report.Diagnostics, item => item.Code == "notebook-output-chart-static-preview" &&
            item.Location?.Contains("outputs[", StringComparison.Ordinal) == true);
    }

    [Fact]
    public void SingleHeatmapRowKeepsItsSavedCellSpacing() {
        double tall = ReadHeatmapMark("""
            {"data":[{"type":"heatmap","z":[[5]],"y0":10,"dy":10,"showscale":false}],
             "layout":{"yaxis":{"range":[0,20]}}}
            """, attribute: 3);
        double shortRow = ReadHeatmapMark("""
            {"data":[{"type":"heatmap","z":[[5]],"y0":10,"dy":2,"showscale":false}],
             "layout":{"yaxis":{"range":[0,20]}}}
            """, attribute: 3);

        Assert.InRange(tall / shortRow, 4.99, 5.01);
    }

    [Fact]
    public async Task ChartLabelsFollowTheCultureInEveryNotebookFormat() {
        using var notebook = JupyterDocument.Create();
        foreach (string specification in new[] {
            """{"data":[{"type":"bar","x":["A","B"],"y":[1.25,2.5]}],"layout":{"title":{"text":"Bars"}}}""",
            """{"data":[{"type":"heatmap","z":[[0.25,0.5],[0.75,1.5]]}]}"""
        }) {
            using var spec = JsonDocument.Parse(specification);
            notebook.AddCodeCell("x = 1.5").AddOutput(JupyterOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
                ["application/vnd.plotly.v1+json"] = spec.RootElement
            }));
        }
        CultureInfo german = CultureInfo.GetCultureInfo("de-DE");

        string invariant = Html(null), localized = Html(german);

        Assert.All(Figures(invariant), figure => Assert.Matches(@"\d\.\d", figure));
        Assert.All(Figures(localized), figure => { Assert.Matches(@"\d,\d", figure); Assert.DoesNotMatch(@"\d\.\d", figure); });
        Assert.Contains("1.5", WebUtility.HtmlDecode(localized), StringComparison.Ordinal);
        Assert.Matches(@"\d,\d", Figures(await MarkdownAsync(german))[0]);
        Assert.DoesNotMatch(@"\d,\d", PdfText(null));
        Assert.Matches(@"\d,\d", PdfText(german));
        Assert.Equal(WordPictures(null), WordPictures(CultureInfo.InvariantCulture));
        Assert.NotEqual(WordPictures(null), WordPictures(german));

        string PdfText(CultureInfo? culture) {
            using var pdf = OfficeIMO.Jupyter.Pdf.JupyterPdfConverterExtensions.ToPdf(notebook, new OfficeIMO.Jupyter.Pdf.JupyterPdfExportOptions { Culture = culture });
            return OfficeIMO.Pdf.PdfDocument.Load(pdf.ToBytes()).Read().Text;
        }
        string WordPictures(CultureInfo? culture) {
            using var word = OfficeIMO.Jupyter.Word.JupyterWordConverterExtensions.ToWord(notebook, new OfficeIMO.Jupyter.Word.JupyterWordExportOptions { Culture = culture });
            using var package = new System.IO.Compression.ZipArchive(new MemoryStream(word.ToBytes()));
            return string.Join("|", package.Entries.Where(entry => entry.FullName.Contains("media/", StringComparison.Ordinal))
                .OrderBy(entry => entry.FullName, StringComparer.Ordinal).Select(entry => {
                    using var data = new MemoryStream();
                    using (Stream part = entry.Open()) part.CopyTo(data);
                    return Convert.ToBase64String(data.ToArray());
                }));
        }

        string Html(CultureInfo? culture) => notebook.ToHtml(new JupyterHtmlExportOptions { Culture = culture });
        async Task<string> MarkdownAsync(CultureInfo culture) {
            using var output = new MemoryStream();
            await OfficeIMO.Jupyter.Markdown.JupyterMarkdownConverterExtensions.SaveAsMarkdownAsync(notebook, output, new() { Culture = culture });
            return Encoding.UTF8.GetString(output.ToArray());
        }
        static string[] Figures(string text) => Regex.Matches(text, "data:image/svg\\+xml;base64,([A-Za-z0-9+/=]+)").Cast<Match>()
            .Select(match => string.Join(" ", XDocument.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(match.Groups[1].Value)))
                .Descendants().Where(element => element.Name.LocalName == "text").Select(element => element.Value))).ToArray();
    }

    [Fact]
    public void HeatmapCellGapDoesNotEraseTheVisiblePartOfACroppedCell() {
        double visibleWidth = ReadHeatmapMark("""
            {"data":[{"type":"heatmap","z":[[5]],"x":[0,10],"xgap":4,"showscale":false}],
             "layout":{"width":700,"xaxis":{"range":[9.85,40]}}}
            """, attribute: 2);

        Assert.InRange(visibleWidth, 0.1, 1.5);
    }

    private static double ReadHeatmapMark(string specification, int attribute) {
        using var notebook = JupyterDocument.Create();
        using var spec = JsonDocument.Parse(specification);
        notebook.AddCodeCell(string.Empty).AddOutput(JupyterOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["application/vnd.plotly.v1+json"] = spec.RootElement
        }));
        string html = notebook.ToHtml(new JupyterHtmlExportOptions { IncludeInteractiveCharts = true });
        Match metadata = Regex.Match(html, "<template data-officeimo-chart-marks>([^<]+)</template>");
        Assert.True(metadata.Success);
        using var marks = JsonDocument.Parse(metadata.Groups[1].Value);
        return Assert.Single(marks.RootElement.EnumerateArray())[attribute].GetDouble();
    }

    private static double Number(XElement element, string attribute) =>
        double.TryParse((string?)element.Attribute(attribute), NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            ? number : double.NaN;
}
