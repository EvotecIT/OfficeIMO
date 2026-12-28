using System.Globalization;
using System.Text.Json;
using OfficeIMO.Markdown;

namespace OfficeIMO.Jupyter.Markdown;

internal sealed partial class JupyterMarkdownProjection {
    private const int MaxHtmlOutputCharacters = 2 * 1024 * 1024;
    private static readonly string[] PreferredOutputTypes = { "text/html", "text/latex", "text/markdown", "text/plain" };

    private void AddOutput(JupyterOutput output, string location) {
        switch (output.Kind) {
            case JupyterOutputKind.Error:
                string error = output.GetErrorText(MaxCellTextCharacters, out bool errorTruncated, _cancellationToken);
                if (errorTruncated) AddUnsupported("notebook-output-text-limit", location, "Error output text was truncated to the conversion limit.");
                AddLiteralOutput(error, "Error");
                break;
            case JupyterOutputKind.ExecuteResult:
            case JupyterOutputKind.DisplayData:
                if (_options.IncludeExecutionCounts && output.ExecutionCount is int executionCount) {
                    AddParagraph("Out [" + executionCount.ToString(CultureInfo.InvariantCulture) + "]");
                }
                if (_options.OutputRenderer?.Invoke(output, location) is IMarkdownBlock rendered) {
                    _blocks.Add(rendered);
                    break;
                }
                AddDisplay(output.Data, location);
                break;
            default:
                AddUnsupported("notebook-output-type", location, "The saved output type cannot be projected.");
                AddParagraph("[Unsupported notebook output]");
                break;
        }
    }

    private void AddLiteralOutput(string value, string label) => AddOutputText(JupyterTerminalText.Render(value), label);

    // The line break that ends the last line isn't an empty line of its own.
    private void AddOutputText(string text, string label) =>
        _blocks.Add(new CodeBlock(label, text.EndsWith("\n", StringComparison.Ordinal) ? text.Substring(0, text.Length - 1) : text));

    private void AddDisplay(IReadOnlyDictionary<string, JsonElement> data, string location) {
        if (data.Count == 0) return;
        var chartRenderer = _options.ChartRenderer;
        JupyterChartPreview? preview = chartRenderer == null ? null : CreateChartPreview(data, interactive: true);
        if (preview != null && chartRenderer?.Invoke(preview, location) is IMarkdownBlock interactive) {
            _blocks.Add(interactive);
            ReportChartPreview(preview, location, interactive: true);
            return;
        }
        bool usedImage = TryAddSavedDisplay(data, PreferredImageTypes, location);
        if (!usedImage && (preview ?? (chartRenderer == null ? CreateChartPreview(data, interactive: false) : null)) is JupyterChartPreview chart) {
            _blocks.Add(new ImageBlock(chart.ImageUri, chart.Label, null));
            ReportChartPreview(chart, location, interactive: false);
            return;
        }
        if (usedImage || TryAddSavedDisplay(data, PreferredOutputTypes, location)) {
            if (data.Keys.Any(IsInteractive)) {
                AddUnsupported("notebook-output-static-fallback", location, "A stored static representation was used for interactive output.", OfficeConversionLossKind.Approximation);
            }
            return;
        }
        AddUnsupported("notebook-output-unsupported", location, "The saved output has no supported static representation.");
        AddParagraph("[Saved notebook output unavailable]");
    }

    private bool TryAddSavedDisplay(IReadOnlyDictionary<string, JsonElement> data, string[] preferredTypes, string location) {
        foreach (string mime in preferredTypes) {
            if (!data.TryGetValue(mime, out JsonElement item)) continue;
            _cancellationToken.ThrowIfCancellationRequested();
            if (TryAddDisplay(mime, item, data, location)) return true;
            AddUnsupported("notebook-output-representation", location, "The saved " + mime + " representation is unsupported, invalid, or exceeds the conversion limit.");
        }
        return false;
    }

    private bool TryAddDisplay(string mime, JsonElement item, IReadOnlyDictionary<string, JsonElement> data, string location) {
        if (mime.StartsWith("image/", StringComparison.Ordinal)) {
            if (!TryGetImageUri(mime, item, location, out string imageUri)) return false;
            _blocks.Add(new ImageBlock(imageUri, "Notebook output image", null));
            return true;
        }
        int limit = mime == "text/html" ? MaxHtmlOutputCharacters : MaxCellTextCharacters;
        if (!TryReadMultiline(item, limit, out string value)) return false;
        switch (mime) {
            case "text/html":
                return !NeedsScript(value, data) && TryAddHtml(value, new CellImages(this, null, location), location, authored: false);
            case "text/latex":
                _blocks.Add(new MathBlock(TrimMathDelimiters(value)));
                break;
            case "text/markdown":
                AddMarkdown(value, new CellImages(this, null, location), location);
                break;
            case "text/plain":
                AddLiteralOutput(value, string.Empty);
                break;
        }
        return true;
    }

    private static bool IsInteractive(string mime) => mime is "application/javascript" or "text/javascript"
        || Array.IndexOf(VegaLiteMimes, mime) >= 0
        || mime != "application/vnd.dataresource+json" && mime.StartsWith("application/vnd.", StringComparison.Ordinal)
            && mime.EndsWith("+json", StringComparison.Ordinal);

    private static string TrimMathDelimiters(string value) {
        string trimmed = value.Trim();
        if (trimmed.Length >= 4 && (trimmed.StartsWith("$$", StringComparison.Ordinal) && trimmed.EndsWith("$$", StringComparison.Ordinal)
            || trimmed.StartsWith("\\[", StringComparison.Ordinal) && trimmed.EndsWith("\\]", StringComparison.Ordinal)
            || trimmed.StartsWith("\\(", StringComparison.Ordinal) && trimmed.EndsWith("\\)", StringComparison.Ordinal))) {
            return trimmed.Substring(2, trimmed.Length - 4);
        }
        if (trimmed.Length >= 2 && trimmed[0] == '$' && trimmed[trimmed.Length - 1] == '$') return trimmed.Substring(1, trimmed.Length - 2);
        return trimmed;
    }

    private static bool TryReadMultiline(JsonElement value, int maxCharacters, out string text) {
        text = string.Empty;
        if (value.ValueKind != JsonValueKind.String && (value.ValueKind != JsonValueKind.Array
            || value.EnumerateArray().Any(static fragment => fragment.ValueKind != JsonValueKind.String))) return false;
        text = JupyterJson.ReadText(value, maxCharacters, out bool truncated);
        return !truncated;
    }
}
