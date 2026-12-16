using global::ChartForgeX.Markup;
using global::ChartForgeX.Markup.Mermaid;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.ChartForgeX.Markdown;

/// <summary>Connects ChartForgeX static Mermaid rendering to OfficeIMO Markdown pipelines.</summary>
public static class MermaidMarkdownAdapter {
    private static readonly StaticDiagramMarkdownAdapter Adapter = new("mermaid", Render);

    /// <summary>Replaces successfully rendered Mermaid fences in place with embedded images, SVG by default.</summary>
    /// <remarks>
    /// SVG keeps vector content: PDF draws it as vectors and Word stores it with a PNG fallback picture. PNG suits consumers that
    /// handle SVG poorly, such as HTML email or document import services. Nested fences and captions are preserved. Unsupported
    /// or invalid fences remain source blocks and report diagnostics.
    /// </remarks>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="format"/> is not SVG or PNG.</exception>
    public static MarkdownDocument Materialize(MarkdownDocument document,
        OfficeImageExportFormat format = OfficeImageExportFormat.Svg, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.Materialize(document, StaticDiagramMarkdownAdapter.UsePng(format), diagnostic);

    /// <summary>Creates a reusable reader transform that embeds images, SVG by default, for converters that accept MarkdownLoadOptions.</summary>
    /// <exception cref="ArgumentOutOfRangeException"><paramref name="format"/> is not SVG or PNG.</exception>
    public static IMarkdownDocumentTransform CreateTransform(
        OfficeImageExportFormat format = OfficeImageExportFormat.Svg, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.CreateTransform(StaticDiagramMarkdownAdapter.UsePng(format), diagnostic);

    /// <summary>Registers static SVG image rendering and disables the Mermaid browser runtime.</summary>
    /// <remarks>Each SVG is an embedded image document, isolating its IDs from other diagrams. Failed renders retain the ordinary source fence.</remarks>
    public static void ConfigureHtml(MarkdownRendererOptions options, Action<MarkupDiagnostic>? diagnostic = null) {
        ArgumentNullException.ThrowIfNull(options);
        options.Mermaid.Enabled = false;
        Adapter.ConfigureHtml(options, "ChartForgeX static Mermaid", diagnostic);
    }

    private static VisualArtifact? Render(string info, string source, MarkdownSourceSpan? span,
        MarkdownSourceSpan? contentSpan, Action<MarkupDiagnostic>? diagnostic) {
        var fence = MarkdownCodeFenceInfo.Parse(info);
        var attributes = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var pair in fence.Attributes) if (pair.Value != null) attributes[pair.Key] = pair.Value;
        if (fence.ElementId != null) attributes["id"] = fence.ElementId;
        int fenceLine = span?.StartLine ?? 1;
        int firstContentLine = contentSpan?.StartLine ?? fenceLine + 1;
        var block = new VisualMarkupBlock(VisualMarkupKind.Mermaid, "mermaid", info, 0, source,
            fenceLine, firstContentLine, contentSpan?.EndLine ?? firstContentLine + source.Split('\n').Length - 1, attributes);
        var result = new VisualMarkupParseResult();
        try {
            new MermaidVisualMarkupBlockParser().Parse(block, result);
        } catch (global::ChartForgeX.Topology.TopologyValidationException exception) {
            diagnostic?.Invoke(new MarkupDiagnostic {
                Code = "MERMAID_RENDER_FAILED",
                Line = firstContentLine,
                Severity = global::ChartForgeX.Diagnostics.VisualDiagnosticSeverity.Error,
                Message = exception.Message
            });
            return null;
        }
        foreach (var item in result.Diagnostics) diagnostic?.Invoke(item);
        return result.HasErrors || result.Artifacts.Count != 1 ? null : result.Artifacts[0];
    }
}
