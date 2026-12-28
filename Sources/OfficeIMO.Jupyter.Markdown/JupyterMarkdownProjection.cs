using System.Globalization;
using System.Text.Json;
using OfficeIMO.Html;
using OfficeIMO.Markdown;

namespace OfficeIMO.Jupyter.Markdown;

internal sealed partial class JupyterMarkdownProjection {
    private const int MaxCellTextCharacters = 8 * 1024 * 1024;
    private readonly JupyterDocument _notebook;
    private readonly JupyterMarkdownExportOptions _options;
    private readonly CancellationToken _cancellationToken;
    private readonly List<IMarkdownBlock> _blocks = new();
    private readonly List<OfficeDiagnostic> _diagnostics;
    private int _hiddenCellCount;

    internal JupyterMarkdownProjection(JupyterDocument notebook, JupyterMarkdownExportOptions options, CancellationToken cancellationToken) {
        _notebook = notebook;
        _options = options;
        _cancellationToken = cancellationToken;
        _diagnostics = new List<OfficeDiagnostic>(notebook.Diagnostics);
    }

    internal IReadOnlyList<OfficeDiagnostic> Diagnostics => _diagnostics;

    internal MarkdownDocument Project(bool preserveMarkdownSource = false) {
        if (!string.IsNullOrWhiteSpace(_options.Title)) {
            _blocks.Add(new HeadingBlock(1, new InlineSequence().Text(_options.Title!)));
        }
        if (!string.IsNullOrWhiteSpace(_options.Author)) {
            AddParagraph(_options.Author!);
        }

        for (int cellIndex = 0; cellIndex < _notebook.Cells.Count; cellIndex++) {
            _cancellationToken.ThrowIfCancellationRequested();
            JupyterCell cell = _notebook.Cells[cellIndex];
            string location = $"cells[{cellIndex.ToString(CultureInfo.InvariantCulture)}]";
            JupyterCellParts hidden = _options.IncludeHidden ? JupyterCellParts.None : JupyterHiddenParts.Find(cell, _options.HiddenTags);
            if (cell.Kind != JupyterCellKind.Code) hidden &= JupyterCellParts.Input;
            if (hidden != JupyterCellParts.None) {
                _hiddenCellCount++;
                if (cell.Kind != JupyterCellKind.Code) continue;
            }
            switch (cell.Kind) {
                case JupyterCellKind.Markdown:
                    if (preserveMarkdownSource) {
                        AddSourceMarkdown(cell, location);
                    } else {
                        AddMarkdown(ReadSource(cell, location), new CellImages(this, cell, location), location);
                    }
                    break;
                case JupyterCellKind.Code:
                    AddCodeCell(cell, hidden, location);
                    break;
                case JupyterCellKind.Raw:
                    AddRawCell(cell, location);
                    break;
                default:
                    AddUnsupported("notebook-cell-type", location, "The cell type cannot be projected.");
                    AddParagraph("[Unsupported notebook cell]");
                    break;
            }
        }
        if (_hiddenCellCount != 0) {
            _diagnostics.Add(new OfficeDiagnostic("notebook-hidden-content", OfficeDiagnosticSeverity.Information,
                "Content of " + _hiddenCellCount.ToString(CultureInfo.InvariantCulture)
                + " cells that is hidden in Jupyter or by a cell tag was left out.", null, "Jupyter"));
        }
        _cancellationToken.ThrowIfCancellationRequested();
        MarkdownDocument document = MarkdownDocument.Create();
        document.AddRange(_blocks);
        return document;
    }

    // A raw cell is written for one target. Without a type, or as plain text, its source is shown as it is.
    private void AddRawCell(JupyterCell cell, string location) {
        string? type = null;
        foreach (string name in new[] { "raw_mimetype", "format" }) {
            if (type == null && cell.Metadata.TryGetValue(name, out JsonElement value) && value.ValueKind == JsonValueKind.String) type = value.GetString();
        }

        bool markup = _options.WebTarget && (type is "text/html" or "text/markdown");
        if (!string.IsNullOrEmpty(type) && type != "text/plain" && !markup) {
            _diagnostics.Add(new OfficeDiagnostic("notebook-raw-cell-omitted", OfficeDiagnosticSeverity.Information,
                "A raw cell written for another format was left out.", location, "Jupyter"));
            return;
        }

        string raw = ReadSource(cell, location);
        if (raw.Length == 0) return;
        if (markup) {
            var images = new CellImages(this, cell, location);
            if (type == "text/markdown") AddMarkdown(raw, images, location);
            else if (!TryAddHtml(raw, images, location, authored: true)) _blocks.Add(new CodeBlock("html", raw));
            return;
        }
        _blocks.Add(new CodeBlock(string.Empty, raw));
    }

    private void AddCodeCell(JupyterCell cell, JupyterCellParts hidden, string location) {
        if (_options.IncludeCode && (hidden & JupyterCellParts.Input) == 0) {
            if (_options.IncludeExecutionCounts && cell.ExecutionCount is int executionCount) {
                AddParagraph("In [" + executionCount.ToString(CultureInfo.InvariantCulture) + "]");
            }
            string source = ReadSource(cell, location);
            if (source.Length > 0) _blocks.Add(new CodeBlock(LanguageLabel(cell.Language ?? _notebook.Language), source));
        }
        if (!_options.IncludeOutputs || (hidden & JupyterCellParts.Outputs) != 0) return;

        for (int outputIndex = 0; outputIndex < cell.Outputs.Count; outputIndex++) {
            _cancellationToken.ThrowIfCancellationRequested();
            JupyterOutput output = cell.Outputs[outputIndex];
            string outputLocation = location + ".outputs[" + outputIndex.ToString(CultureInfo.InvariantCulture) + "]";
            if (output.Kind == JupyterOutputKind.Stream) {
                string text = JupyterTerminalText.ReadStream(cell.Outputs, ref outputIndex, MaxCellTextCharacters, out bool truncated);
                if (truncated) AddUnsupported("notebook-output-text-limit", outputLocation, "Stream output text was truncated to the conversion limit.");
                if (text.Length > 0) AddOutputText(text, output.Name == "stderr" ? "stderr" : "stdout");
                continue;
            }
            AddOutput(output, outputLocation);
        }
    }

    private string ReadSource(JupyterCell cell, string location) {
        string text = cell.GetSource(MaxCellTextCharacters, out bool truncated);
        if (truncated) AddUnsupported("notebook-cell-text-limit", location, "Cell text was truncated to the conversion limit.");
        return text;
    }

    private static string LanguageLabel(string? language) {
        if (string.IsNullOrWhiteSpace(language) || language!.Length > 64) return string.Empty;
        foreach (char character in language) {
            if (!char.IsLetterOrDigit(character) && character is not ('-' or '_' or '+' or '#' or '.')) return string.Empty;
        }
        return language;
    }

    private void AddParagraph(string text) => _blocks.Add(new ParagraphBlock(new InlineSequence().Text(text)));

    private void AddSourceMarkdown(JupyterCell cell, string location) {
        string source = ReadSource(cell, location);
        if (source.Length != 0) _blocks.Add(new SourceMarkdownBlock(source));
        if (cell.Attachments.Count != 0) {
            AddUnsupported("notebook-source-attachments-omitted", location,
                "Cell-local attachment data was omitted to keep Markdown source intact.");
        }
    }

    private sealed class SourceMarkdownBlock(string source) : IMarkdownBlock {
        public string RenderMarkdown() => source;
        public string RenderHtml() => System.Net.WebUtility.HtmlEncode(source);
    }

    private void AddMarkdown(string text, CellImages images, string location) {
        if (text.Length == 0) return;
        MarkdownLoadOptions settings = MarkdownLoadOptions.UntrustedDefaults;
        settings.CaptureSyntaxTree = false;
        settings.FrontMatter = false;
        settings.PreserveHtmlBlockBlankLineContent = false;
        settings.GenericAttributes = false;
        settings.AllowDataUrls = false;
        settings.DisallowFileUrls = true;
        settings.Math = true;
        // Preserve attachment and data reference definitions long enough for the image-specific resolver.
        settings.AllowedUrlSchemes = new[] { "http", "https", "mailto", "attachment" };
        settings.ImageSourceResolver = images.Resolve;
        if (settings.MaxInputCharacters is int maximum && text.Length > maximum) {
            AddUnsupported("notebook-markdown-limit", location, "The Markdown cell exceeds the safe parsing limit.");
            AddParagraph("[Markdown cell exceeds the parsing limit]");
            return;
        }
        using MarkdownDocument parsed = MarkdownDocument.Parse(text, settings);
        if (!ContainsHtml(parsed)) {
            _blocks.AddRange(parsed.Blocks);
            return;
        }

        // The cell mixes Markdown with HTML, which may even wrap Markdown blocks. Both become one HTML text, and the inert
        // HTML importer reads that back without scripts, styles, event handlers and external content.
        string html = parsed.ToHtml(new MarkdownHtmlExportOptions {
            DocumentOutput = { Shell = OfficeHtmlShell.Fragment },
            Style = OfficeHtmlStyle.Plain,
            RawHtmlHandling = MarkdownRawHtmlHandling.Allow,
            AllowTrustedSvgDataImages = true
        });
        if (TryAddHtml(html, images, location, authored: true)) return;
        settings.HtmlBlocks = false;
        settings.InlineHtml = false;
        AddUnsupported("notebook-markdown-html", location, "The HTML in the Markdown cell exceeds the conversion limit and is shown as text.", OfficeConversionLossKind.Approximation);
        using MarkdownDocument literal = MarkdownDocument.Parse(text, settings);
        _blocks.AddRange(literal.Blocks);
    }

    private void AddUnsupported(string code, string location, string message, OfficeConversionLossKind kind = OfficeConversionLossKind.Omission) =>
        _diagnostics.Add(new OfficeDiagnostic(code, OfficeDiagnosticSeverity.Warning, message, location, "Jupyter", kind));
}
