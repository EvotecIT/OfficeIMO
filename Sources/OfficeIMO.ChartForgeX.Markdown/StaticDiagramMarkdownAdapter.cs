using System.Net;
using System.Text;
using global::ChartForgeX.Diagnostics;
using global::ChartForgeX.Markup;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.ChartForgeX.Markdown;

internal delegate VisualArtifact? DiagramFenceRenderer(
    string info, string source, MarkdownSourceSpan? span,
    MarkdownSourceSpan? contentSpan, Action<MarkupDiagnostic>? diagnostic);

internal sealed class StaticDiagramMarkdownAdapter(string language, DiagramFenceRenderer render) {
    /// <summary>Whether a requested image format is embedded as PNG. Only SVG and PNG are supported.</summary>
    internal static bool UsePng(OfficeImageExportFormat format) => format switch {
        OfficeImageExportFormat.Svg => false,
        OfficeImageExportFormat.Png => true,
        _ => throw new ArgumentOutOfRangeException(nameof(format), format, "Diagram fences are embedded as SVG or PNG.")
    };

    internal MarkdownDocument Materialize(MarkdownDocument document, bool usePng, Action<MarkupDiagnostic>? diagnostic) {
        ArgumentNullException.ThrowIfNull(document);
        return document.Rewrite(new ImageRewriter(this, usePng, diagnostic));
    }

    internal IMarkdownDocumentTransform CreateTransform(bool usePng, Action<MarkupDiagnostic>? diagnostic) =>
        new ImageTransform(this, usePng, diagnostic);

    internal void ConfigureHtml(MarkdownRendererOptions options, string name, Action<MarkupDiagnostic>? diagnostic) {
        ArgumentNullException.ThrowIfNull(options);
        for (int index = options.FencedCodeBlockRenderers.Count - 1; index >= 0; index--) {
            if (options.FencedCodeBlockRenderers[index].Name == name) options.FencedCodeBlockRenderers.RemoveAt(index);
        }

        options.FencedCodeBlockRenderers.Add(new MarkdownFencedCodeBlockRenderer(name, new[] { language }, (match, _) => {
            var artifact = render(match.InfoString, match.RawContent, match.SourceSpan, match.ContentSourceSpan, diagnostic);
            if (artifact == null) return match.OriginalHtml;
            try {
                string source = ImageSource(artifact, usePng: false);
                string alt = WebUtility.HtmlEncode(AlternativeText(artifact));
                return "<img class=\"officeimo-" + language + "\" style=\"max-width:100%;height:auto\" src=\"" + source + "\" alt=\"" + alt + "\" />";
            } catch (Exception exception) when (IsOutputFailure(exception)) {
                ReportFailure(match.SourceSpan, exception, diagnostic);
                return match.OriginalHtml;
            }
        }));
    }

    private static string ImageSource(VisualArtifact artifact, bool usePng) =>
        usePng
            ? "data:image/png;base64," + Convert.ToBase64String(artifact.ToPng())
            : "data:image/svg+xml;base64," + Convert.ToBase64String(Encoding.UTF8.GetBytes(artifact.ToSvg()));

    private static string AlternativeText(VisualArtifact artifact) =>
        artifact.Accessibility.Description ?? artifact.Accessibility.Name ?? artifact.Title;

    private static bool IsOutputFailure(Exception exception) =>
        exception is ArgumentException || exception is InvalidOperationException || exception is OverflowException;

    private static void ReportFailure(MarkdownSourceSpan? span, Exception exception, Action<MarkupDiagnostic>? diagnostic) =>
        diagnostic?.Invoke(new MarkupDiagnostic {
            Line = span?.StartLine ?? 1,
            Severity = VisualDiagnosticSeverity.Error,
            Message = exception.Message
        });

    private sealed class ImageTransform(StaticDiagramMarkdownAdapter adapter, bool usePng, Action<MarkupDiagnostic>? diagnostic)
        : IMarkdownDocumentTransform {
        public MarkdownDocument Transform(MarkdownDocument document, MarkdownDocumentTransformContext context) =>
            adapter.Materialize(document, usePng, diagnostic);
    }

    private sealed class ImageRewriter(StaticDiagramMarkdownAdapter adapter, bool usePng, Action<MarkupDiagnostic>? diagnostic)
        : MarkdownRewriter {
        protected override IMarkdownBlock RewriteCurrentBlock(IMarkdownBlock block) {
            if (block is CodeBlock code)
                return RewriteFence(block, code.Language, code.InfoString, code.Content, code.Caption, code.SourceSpan, code.ContentSourceSpan);
            if (block is SemanticFencedBlock semantic)
                return RewriteFence(block, semantic.Language, semantic.InfoString, semantic.Content, semantic.Caption, semantic.SourceSpan, semantic.ContentSourceSpan);
            return block;
        }

        private IMarkdownBlock RewriteFence(IMarkdownBlock block, string language, string info, string source,
            string? caption, MarkdownSourceSpan? span, MarkdownSourceSpan? contentSpan) {
            if (!string.Equals(language, adapter.Language, StringComparison.OrdinalIgnoreCase)) return block;
            var artifact = adapter.Render(info, source, span, contentSpan, diagnostic);
            if (artifact == null) return block;
            try {
                return new ImageBlock(ImageSource(artifact, usePng), AlternativeText(artifact), artifact.Title) { Caption = caption };
            } catch (Exception exception) when (IsOutputFailure(exception)) {
                ReportFailure(span, exception, diagnostic);
                return block;
            }
        }
    }

    private string Language => language;
    private DiagramFenceRenderer Render => render;
}
