using System.Globalization;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using OfficeIMO.Jupyter.Html;

namespace OfficeIMO.Jupyter.Tests;

public sealed class JupyterMeshAndMapExportTests {
    [Theory]
    [InlineData(2)]
    [InlineData(20)]
    public void GeographicScatterDefaultsToUnconnectedMarkers(int pointCount) {
        string coordinates = JsonSerializer.Serialize(Enumerable.Range(0, pointCount));
        using var notebook = CreatePlotlyNotebook($$"""
            {"data":[{"type":"scattergeo","lon":{{coordinates}},"lat":{{coordinates}} }],
             "layout":{"geo":{"showland":false,"showcoastlines":false,"showframe":false} } }
            """);

        XDocument map = ExtractSvg(notebook.ToHtml());

        XNamespace svg = "http://www.w3.org/2000/svg";
        Assert.Equal(pointCount, map.Descendants().Count(shape => shape.Name == svg + "ellipse" || shape.Name == svg + "circle"));
        Assert.Empty(map.Descendants(svg + "line"));
    }

    [Fact]
    public void AntimeridianRouteClosesAtBothMapEdgesWithoutCrossingTheWorld() {
        using var notebook = CreatePlotlyNotebook("""
            {"data":[{"type":"scattergeo","lon":[170,-170],"lat":[11,13],"mode":"lines"}],
             "layout":{"geo":{"showland":false,"showcoastlines":false,"showframe":false}}}
            """);

        XDocument map = ExtractSvg(notebook.ToHtml());
        XNamespace svg = "http://www.w3.org/2000/svg";
        (double low, double high)[] spans = map.Descendants(svg + "line").Select(line => {
            double from = double.Parse(line.Attribute("x1")!.Value, CultureInfo.InvariantCulture);
            double to = double.Parse(line.Attribute("x2")!.Value, CultureInfo.InvariantCulture);
            return (Math.Min(from, to), Math.Max(from, to));
        }).OrderBy(line => line.Item1).ToArray();

        Assert.Equal(2, spans.Length);
        Assert.All(spans, span => Assert.InRange(span.high - span.low, 12d, 15d));
        Assert.True(spans[1].low - spans[0].high > 450, "The pieces should land at opposite sides of the map.");
    }

    [Fact]
    public void CountryChoroplethUsesEmbeddedShapesAndKeepsRegionValuesInspectable() {
        using var notebook = CreatePlotlyNotebook("""
            {"data":[{"type":"choropleth","locations":["POL","FRA"],"locationmode":"ISO-3","z":[12,28],
              "colorscale":[[0,"#0a3351"],[1,"#e6b63d"]]}],
             "layout":{"geo":{"fitbounds":"locations","showland":false,"showcoastlines":false}}}
            """);

        OfficeConversionReport report = null!;
        string html = notebook.ToHtml(new JupyterHtmlExportOptions { IncludeInteractiveCharts = true, OnReport = r => report = r });
        Match metadata = Regex.Match(html, "<template data-officeimo-chart-marks>([^<]+)</template>");
        Assert.True(metadata.Success);
        using var marks = JsonDocument.Parse(metadata.Groups[1].Value);
        Assert.Collection(marks.RootElement.EnumerateArray(),
            mark => Assert.Equal("Poland • Value: 12", mark[4].GetString()),
            mark => Assert.Equal("France • Value: 28", mark[4].GetString()));
        XNamespace svg = "http://www.w3.org/2000/svg";
        Assert.True(ExtractSvg(html).Descendants(svg + "path").Count() >= 2);
        Assert.Contains(report.Diagnostics, item => item.Code == "notebook-output-chart-interactive-preview");
    }

    [Fact]
    public void MeshWithAnOutOfBoundsTriangleUsesItsStoredTextAlternative() {
        using var notebook = CreatePlotlyNotebook("""
            {"data":[{"type":"mesh3d","x":[0,1,0],"y":[0,0,1],"z":[0,1,1],"i":[0],"j":[1],"k":[3]}]}
            """);

        OfficeConversionReport report = null!;
        string html = notebook.ToHtml(new() { OnReport = r => report = r });

        Assert.Contains("Stored chart description", html, StringComparison.Ordinal);
        Assert.DoesNotContain("data:image/svg+xml", html, StringComparison.Ordinal);
        Assert.Contains(report.Diagnostics, item => item.Code == "notebook-output-static-fallback");
    }

    [Fact]
    public void ScalarMeshShowsItsSavedColorbarTitleByDefault() {
        using var notebook = CreatePlotlyNotebook("""
            {"data":[{"type":"mesh3d","x":[0,1,0],"y":[0,0,1],"z":[0,1,1],"i":[0],"j":[1],"k":[2],
              "intensity":[2,4,6],"facecolor":["red"],"colorbar":{"title":{"text":"Signal intensity"}}}]}
            """);

        XDocument mesh = ExtractSvg(notebook.ToHtml());

        Assert.Contains("Signal intensity", mesh.Root!.Value, StringComparison.Ordinal);
    }

    [Fact]
    public void DenseThreeDimensionalScatterDefaultsToLinesAndMarkers() {
        const string values = "[0,1,2,3,4,5,6,7,8,9,10,11,12,13,14,15,16,17,18,19]";
        using var notebook = CreatePlotlyNotebook($$"""
            {"data":[{"type":"scatter3d","x":{{values}},"y":{{values}},"z":{{values}},"marker":{"size":6} }]}
            """);

        XDocument scatter = ExtractSvg(notebook.ToHtml());

        XNamespace svg = "http://www.w3.org/2000/svg";
        Assert.Equal(20, scatter.Descendants().Count(shape => shape.Name == svg + "ellipse" || shape.Name == svg + "circle"));
        Assert.True(scatter.Descendants(svg + "line").Count() >= 19);
    }

    [Theory]
    [InlineData("""{"data":[{"type":"choropleth","locations":["POL"],"locationmode":"ISO-3","z":[12.5]}]}""", "Value: 12,5")]
    [InlineData("""{"data":[{"type":"scatter3d","x":[0.25,1.5],"y":[0.5,2.5],"z":[0.75,3.5]}]}""", "x 0,25, y 0,5, z 0,75")]
    public void MapAndSceneValuesFollowTheCulture(string specification, string expected) {
        using var notebook = CreatePlotlyNotebook(specification);

        string html = notebook.ToHtml(new JupyterHtmlExportOptions {
            IncludeInteractiveCharts = true, Culture = System.Globalization.CultureInfo.GetCultureInfo("de-DE")
        });

        using var marks = JsonDocument.Parse(Regex.Match(html, "<template data-officeimo-chart-marks>([^<]+)</template>").Groups[1].Value);
        Assert.Contains(marks.RootElement.EnumerateArray(), mark => mark[4].GetString()!.EndsWith(expected, StringComparison.Ordinal));
        Assert.DoesNotMatch(@"\d\.\d", string.Concat(ExtractSvg(html).Descendants().Where(element => element.Name.LocalName == "text").Select(element => element.Value)));
    }

    private static XDocument ExtractSvg(string html) {
        Match svg = Regex.Match(html, "data:image/svg\\+xml;base64,([^\"]+)\"");
        Assert.True(svg.Success);
        return XDocument.Parse(Encoding.UTF8.GetString(Convert.FromBase64String(svg.Groups[1].Value)));
    }

    private static JupyterDocument CreatePlotlyNotebook(string specification) {
        using var spec = JsonDocument.Parse(specification);
        var notebook = JupyterDocument.Create();
        notebook.AddCodeCell(string.Empty).AddOutput(JupyterOutput.CreateDisplayData(new Dictionary<string, JsonElement> {
            ["application/vnd.plotly.v1+json"] = spec.RootElement,
            ["text/plain"] = JsonSerializer.SerializeToElement("Stored chart description")
        }));
        return notebook;
    }
}
