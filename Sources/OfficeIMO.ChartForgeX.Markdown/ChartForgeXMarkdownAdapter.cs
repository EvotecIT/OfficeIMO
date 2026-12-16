using global::ChartForgeX.Markup;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.ChartForgeX.Markdown;

/// <summary>Renders native chartforgex fences with the ChartForgeX markup parser.</summary>
public static class ChartForgeXMarkdownAdapter {
    private static readonly StaticDiagramMarkdownAdapter Adapter = new("chartforgex", Render);

    /// <summary>Replaces supported fences in place with SVG or PNG images. Invalid fences retain their source.</summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="format"/> is not SVG or PNG.</exception>
    public static MarkdownDocument Materialize(MarkdownDocument document,
        OfficeImageExportFormat format = OfficeImageExportFormat.Svg,
        Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.Materialize(document, StaticDiagramMarkdownAdapter.UsePng(format), diagnostic);

    /// <summary>Creates a reader transform for native ChartForgeX fences, including nested blocks.</summary>
    public static IMarkdownDocumentTransform CreateTransform(
        OfficeImageExportFormat format = OfficeImageExportFormat.Svg,
        Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.CreateTransform(StaticDiagramMarkdownAdapter.UsePng(format), diagnostic);

    /// <summary>Registers static SVG image rendering for native ChartForgeX fences.</summary>
    public static void ConfigureHtml(MarkdownRendererOptions options, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.ConfigureHtml(options, "ChartForgeX static visuals", diagnostic);

    private static VisualArtifact? Render(string info, string source, MarkdownSourceSpan? span,
        MarkdownSourceSpan? contentSpan, Action<MarkupDiagnostic>? diagnostic) {
        int fenceLine = span?.StartLine ?? 1;
        int first = contentSpan?.StartLine ?? fenceLine + 1;
        int last = contentSpan?.EndLine ?? first + source.Count(ch => ch == '\n');
        VisualMarkupParseResult result;
        try {
            var scan = VisualMarkupScanner.ParseFenceBlock(info, source, fenceLine, first, last);
            result = new VisualMarkupParser().Parse(scan);
        } catch (Exception exception) when (exception is ArgumentException or FormatException or InvalidOperationException or OverflowException
            or global::ChartForgeX.Topology.TopologyValidationException) {
            diagnostic?.Invoke(new MarkupDiagnostic {
                Code = "CHARTFORGEX_PARSE_FAILED",
                Line = first,
                Severity = global::ChartForgeX.Diagnostics.VisualDiagnosticSeverity.Error,
                Message = exception.Message
            });
            return null;
        }
        foreach (var item in result.Diagnostics) {
            if (item.Line < 1) item.Line = fenceLine;
            diagnostic?.Invoke(item);
        }
        return result.HasErrors || result.Artifacts.Count != 1 ? null : result.Artifacts[0];
    }
}
