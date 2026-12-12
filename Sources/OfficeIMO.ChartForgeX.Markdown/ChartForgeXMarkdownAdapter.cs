using global::ChartForgeX.Markup;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.ChartForgeX.Markdown;

/// <summary>Image format for native ChartForgeX Markdown fences.</summary>
public enum ChartForgeXMarkdownImageFormat {
    /// <summary>Embed a static SVG document.</summary>
    Svg,
    /// <summary>Embed a PNG bitmap for raster-only readers.</summary>
    Png
}

/// <summary>Renders native chartforgex fences with the ChartForgeX markup parser.</summary>
public static class ChartForgeXMarkdownAdapter {
    private static readonly StaticDiagramMarkdownAdapter Adapter = new("chartforgex", Render);

    /// <summary>Replaces supported fences in place. Invalid fences retain their source.</summary>
    public static MarkdownDocument Materialize(MarkdownDocument document,
        ChartForgeXMarkdownImageFormat format = ChartForgeXMarkdownImageFormat.Svg,
        Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.Materialize(document, UsePng(format), diagnostic);

    /// <summary>Creates a reader transform for native ChartForgeX fences, including nested blocks.</summary>
    public static IMarkdownDocumentTransform CreateTransform(
        ChartForgeXMarkdownImageFormat format = ChartForgeXMarkdownImageFormat.Svg,
        Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.CreateTransform(UsePng(format), diagnostic);

    /// <summary>Registers static SVG image rendering for native ChartForgeX fences.</summary>
    public static void ConfigureHtml(MarkdownRendererOptions options, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.ConfigureHtml(options, "ChartForgeX static visuals", diagnostic);

    private static bool UsePng(ChartForgeXMarkdownImageFormat format) => format switch {
        ChartForgeXMarkdownImageFormat.Svg => false,
        ChartForgeXMarkdownImageFormat.Png => true,
        _ => throw new ArgumentOutOfRangeException(nameof(format))
    };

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
