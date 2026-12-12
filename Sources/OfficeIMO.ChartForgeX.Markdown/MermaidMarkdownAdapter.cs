using global::ChartForgeX.Markup;
using global::ChartForgeX.Markup.Mermaid;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.ChartForgeX.Markdown;

/// <summary>Image payload used when Mermaid fences are replaced by rendered diagrams.</summary>
public enum MermaidMarkdownImageFormat {
    /// <summary>Embedded SVG, the default. PDF draws it as vector content, and Word stores the SVG with a PNG fallback picture.</summary>
    Svg,
    /// <summary>Embedded PNG, for consumers that handle SVG poorly, such as HTML email or document import services.</summary>
    Png
}

/// <summary>Connects ChartForgeX static Mermaid rendering to OfficeIMO Markdown pipelines.</summary>
public static class MermaidMarkdownAdapter {
    private static readonly StaticDiagramMarkdownAdapter Adapter = new("mermaid", Render);

    /// <summary>Replaces successfully rendered Mermaid fences in place with embedded SVG images.</summary>
    /// <remarks>Nested fences and captions are preserved. Unsupported or invalid fences remain source blocks and report diagnostics.</remarks>
    public static MarkdownDocument Materialize(MarkdownDocument document, Action<MarkupDiagnostic>? diagnostic = null) =>
        Materialize(document, MermaidMarkdownImageFormat.Svg, diagnostic);

    /// <summary>Replaces successfully rendered Mermaid fences in place with embedded images of the requested format.</summary>
    /// <remarks>Nested fences and captions are preserved. Unsupported or invalid fences remain source blocks and report diagnostics.</remarks>
    public static MarkdownDocument Materialize(MarkdownDocument document, MermaidMarkdownImageFormat format, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.Materialize(document, format != MermaidMarkdownImageFormat.Svg, diagnostic);

    /// <summary>Creates a reusable reader transform that embeds SVG images, for converters that accept MarkdownLoadOptions.</summary>
    public static IMarkdownDocumentTransform CreateTransform(Action<MarkupDiagnostic>? diagnostic = null) =>
        CreateTransform(MermaidMarkdownImageFormat.Svg, diagnostic);

    /// <summary>Creates a reusable reader transform that embeds images of the requested format.</summary>
    public static IMarkdownDocumentTransform CreateTransform(MermaidMarkdownImageFormat format, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.CreateTransform(format != MermaidMarkdownImageFormat.Svg, diagnostic);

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
