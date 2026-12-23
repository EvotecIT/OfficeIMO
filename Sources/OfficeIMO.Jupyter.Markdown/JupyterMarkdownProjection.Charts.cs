using System.Globalization;
using System.Text.Json;
using OfficeIMO.Drawing;
using OfficeIMO.Markdown;

namespace OfficeIMO.Jupyter.Markdown;

internal sealed partial class JupyterMarkdownProjection {
    private const string PlotlyMime = "application/vnd.plotly.v1+json";
    private static readonly string[] VegaLiteMimes = {
        "application/vnd.vegalite.v6+json", "application/vnd.vegalite.v6.json",
        "application/vnd.vegalite.v5+json", "application/vnd.vegalite.v5.json",
        "application/vnd.vegalite.v4+json", "application/vnd.vegalite.v4.json"
    };

    private JupyterChartPreview? CreateChartPreview(IReadOnlyDictionary<string, JsonElement> data, bool interactive) {
        _cancellationToken.ThrowIfCancellationRequested();
        if (data.TryGetValue(PlotlyMime, out JsonElement plotly)) {
            var marks = interactive ? new List<JupyterChartMark>() : null;
            if (JupyterPlotlyChart.TryRead(plotly, _cancellationToken) is OfficeChartSnapshot snapshot) {
                if (CreateChartPreview(RenderChartSnapshot(snapshot, marks, _options.Culture), snapshot.Title, "Plotly", marks) is { } preview)
                    return preview;
            } else if (RenderPlotlyDrawing(plotly, marks, out string? title, out string producer) is { } drawing
                && CreateChartPreview(drawing, title, producer, marks) is { } preview) {
                return preview;
            }
        }
        foreach (string mime in VegaLiteMimes) {
            if (data.TryGetValue(mime, out JsonElement vegaLite)
                && JupyterVegaLiteChart.TryRead(vegaLite, _cancellationToken) is OfficeChartSnapshot snapshot) {
                var marks = interactive ? new List<JupyterChartMark>() : null;
                if (CreateChartPreview(RenderChartSnapshot(snapshot, marks, _options.Culture), snapshot.Title, "Vega-Lite", marks) is { } preview)
                    return preview;
            }
        }
        return null;
    }

    private OfficeDrawing? RenderPlotlyDrawing(JsonElement spec, List<JupyterChartMark>? marks, out string? title,
        out string producer) {
        producer = "Plotly";
        using var labels = JupyterPlotlyChart.UseLabelCulture(_options.Culture);
        if (JupyterPlotlyChart.TryRenderCartesianPanels(spec, _cancellationToken, out title, marks) is { } panels) return panels;
        marks?.Clear();
        if (JupyterPlotlyChart.TryRenderThreeDimensional(spec, _cancellationToken, out title, marks) is { } scene) {
            producer = "Plotly 3D";
            return scene;
        }
        marks?.Clear();
        return JupyterPlotlyChart.TryRenderGeographic(spec, _cancellationToken, out title, marks);
    }

    /// <summary>Captures matching point placements in the notebook canvas when rendering chart panels.</summary>
    internal static OfficeDrawing RenderChartSnapshot(OfficeChartSnapshot snapshot, List<JupyterChartMark>? marks,
        CultureInfo? culture, bool useMinimumCanvas = true, double offsetX = 0, double offsetY = 0) {
        var options = new OfficeChartRenderOptions { ExpandToMinimumCanvas = useMinimumCanvas, Culture = culture };
        if (marks == null) return OfficeChartDrawingRenderer.Render(snapshot, options);
        CultureInfo labels = culture ?? CultureInfo.InvariantCulture;
        return OfficeChartDrawingRenderer.Render(snapshot, options: options, diagnostics: null, pointRendered: point => {
            string value = point.Value.ToString("G", labels);
            string label = point.NumericX is double x
                ? point.Series + " • x: " + x.ToString("G", labels) + " • y: " + value
                : point.Series + " • " + point.Category + ": " + value;
            marks.Add(new JupyterChartMark(offsetX + point.X, offsetY + point.Y, point.Width, point.Height, label));
        });
    }

    private JupyterChartPreview? CreateChartPreview(OfficeDrawing drawing, string? title, string producer,
        List<JupyterChartMark>? marks) {
        _cancellationToken.ThrowIfCancellationRequested();
        byte[] svgBytes;
        try {
            svgBytes = OfficeDrawingSvgExporter.ToSvgBytes(drawing, 1D, OfficeSvgSizeUnit.Point,
                imageCodec: null, resourceIdPrefix: null, maximumUtf8Bytes: _options.MaxImageBytes, _cancellationToken);
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.ImageExportBatch) {
            return null;
        }
        string imageUri = "data:image/svg+xml;base64," + Convert.ToBase64String(svgBytes);
        return new JupyterChartPreview(imageUri, drawing.Width, drawing.Height, title, producer, marks);
    }

    private void ReportChartPreview(JupyterChartPreview chart, string location, bool interactive) {
        string kind = interactive ? "An interactive approximation" : "A static preview";
        AddUnsupported(interactive ? "notebook-output-chart-interactive-preview" : "notebook-output-chart-static-preview",
            location, kind + " was drawn from the saved " + chart.Producer + " chart specification.",
            OfficeConversionLossKind.Approximation);
    }
}
