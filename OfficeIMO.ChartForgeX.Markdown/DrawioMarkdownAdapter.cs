using global::ChartForgeX.Diagnostics;
using global::ChartForgeX.Drawio;
using global::ChartForgeX.Markup;
using global::ChartForgeX.VisualArtifacts;
using OfficeIMO.Markdown;
using OfficeIMO.MarkdownRenderer;

namespace OfficeIMO.ChartForgeX.Markdown;

/// <summary>Image payload used when draw.io fences are replaced by rendered diagrams.</summary>
public enum DrawioMarkdownImageFormat {
    /// <summary>Embedded SVG, suitable for vector-capable Word, PDF, and HTML pipelines.</summary>
    Svg,
    /// <summary>Embedded PNG, for destinations that need raster images.</summary>
    Png
}

/// <summary>Connects ChartForgeX static draw.io rendering to OfficeIMO Markdown pipelines.</summary>
public static class DrawioMarkdownAdapter {
    private static readonly StaticDiagramMarkdownAdapter Adapter = new("drawio", Render);

    /// <summary>Replaces supported draw.io fences in place with embedded images.</summary>
    /// <remarks>A multi-page source requires a page attribute naming an ID or a unique page name. Invalid fences retain their source.</remarks>
    public static MarkdownDocument Materialize(MarkdownDocument document,
        DrawioMarkdownImageFormat format = DrawioMarkdownImageFormat.Svg, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.Materialize(document, format == DrawioMarkdownImageFormat.Png, diagnostic);

    /// <summary>Creates an opt-in reader transform that replaces draw.io fences with images.</summary>
    public static IMarkdownDocumentTransform CreateTransform(
        DrawioMarkdownImageFormat format = DrawioMarkdownImageFormat.Svg, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.CreateTransform(format == DrawioMarkdownImageFormat.Png, diagnostic);

    /// <summary>Registers static SVG image rendering for draw.io fences.</summary>
    public static void ConfigureHtml(MarkdownRendererOptions options, Action<MarkupDiagnostic>? diagnostic = null) =>
        Adapter.ConfigureHtml(options, "ChartForgeX static draw.io", diagnostic);

    private static VisualArtifact? Render(string info, string source, MarkdownSourceSpan? span,
        MarkdownSourceSpan? contentSpan, Action<MarkupDiagnostic>? diagnostic) {
        int fenceLine = span?.StartLine ?? 1;
        int contentLine = contentSpan?.StartLine ?? fenceLine + 1;
        DrawioDocument document;
        try {
            document = DrawioDocument.Parse(source);
        } catch (DrawioImportException exception) {
            Report(exception.Diagnostic, contentLine, diagnostic);
            return null;
        }

        MarkdownCodeFenceInfo.Parse(info).TryGetAttribute("page", out string? pageSelector);
        DrawioPage? page = SelectPage(document, pageSelector, fenceLine, diagnostic);
        if (page == null) return null;

        DrawioPageRenderResult rendered;
        try {
            rendered = page.Render();
        } catch (DrawioImportException exception) {
            Report(exception.Diagnostic, contentLine, diagnostic);
            return null;
        } catch (Exception exception) when (exception is ArgumentException or InvalidOperationException or OverflowException) {
            ReportError("DRAWIO_RENDER_FAILED", exception.Message, contentLine, diagnostic);
            return null;
        }

        foreach (DrawioDiagnostic item in rendered.Diagnostics) Report(item, contentLine, diagnostic);
        return rendered.Diagnostics.Any(item => item.Severity == DrawioDiagnosticSeverity.Error) ? null : rendered.Artifact;
    }

    private static DrawioPage? SelectPage(DrawioDocument document, string? selector, int line, Action<MarkupDiagnostic>? diagnostic) {
        if (string.IsNullOrWhiteSpace(selector)) {
            if (document.Pages.Count == 1) return document.Pages[0];
            ReportError("DRAWIO_PAGE_REQUIRED", "Select a page with the page attribute when a draw.io fence contains multiple pages.", line, diagnostic);
            return null;
        }

        DrawioPage? byId = document.Pages.FirstOrDefault(page => string.Equals(page.Id, selector, StringComparison.Ordinal));
        if (byId != null) return byId;

        var byName = document.Pages.Where(page => string.Equals(page.Name, selector, StringComparison.Ordinal)).Take(2).ToArray();
        if (byName.Length == 1) return byName[0];
        if (byName.Length == 0) {
            ReportError("DRAWIO_PAGE_NOT_FOUND", "The requested draw.io page ID or name could not be found.", line, diagnostic);
        } else {
            ReportError("DRAWIO_PAGE_AMBIGUOUS", "Multiple draw.io pages share the requested name. Select a page by ID.", line, diagnostic);
        }
        return null;
    }

    private static void Report(DrawioDiagnostic item, int line, Action<MarkupDiagnostic>? diagnostic) =>
        diagnostic?.Invoke(new MarkupDiagnostic {
            Code = item.Code,
            Message = item.Message,
            Line = line,
            Severity = item.Severity switch {
                DrawioDiagnosticSeverity.Information => VisualDiagnosticSeverity.Information,
                DrawioDiagnosticSeverity.Warning => VisualDiagnosticSeverity.Warning,
                _ => VisualDiagnosticSeverity.Error
            }
        });

    private static void ReportError(string code, string message, int line, Action<MarkupDiagnostic>? diagnostic) =>
        diagnostic?.Invoke(new MarkupDiagnostic {
            Code = code,
            Message = message,
            Line = line,
            Severity = VisualDiagnosticSeverity.Error
        });
}
