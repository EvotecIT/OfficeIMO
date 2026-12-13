using OfficeIMO.Drawing;
using OfficeIMO.Html;
using OfficeIMO.OneNote.Markdown;
using System.Net;

namespace OfficeIMO.OneNote.Html;

internal static class OneNoteVisualHtmlRenderer {
    private const string DefaultStyles = ".officeimo-onenote-visual{margin:0 auto;max-width:max-content}.officeimo-onenote-page{margin:0 0 1.5rem;box-shadow:0 .2rem .8rem rgba(0,0,0,.14);background:#fff}.officeimo-onenote-page svg{display:block;max-width:100%;height:auto}.officeimo-onenote-assistive{position:absolute!important;width:1px!important;height:1px!important;padding:0!important;margin:-1px!important;overflow:hidden!important;clip:rect(0,0,0,0)!important;white-space:pre-wrap!important;border:0!important}";

    internal static string Render(string name, IEnumerable<OneNotePageReference> pages, OneNoteHtmlExportOptions options,
        out OfficeConversionReport report) {
        var diagnostics = new List<OfficeImageExportDiagnostic>();
        IReadOnlyList<OneNotePageReference> list = pages.ToList();
        string html = Render(name, list, options, diagnostics);
        report = new OfficeConversionReport("OneNote", "Html", itemsWritten: list.Count,
            diagnostics: diagnostics.Select(item => new OfficeDiagnostic(item.Code,
                item.Severity == OfficeImageExportDiagnosticSeverity.Error ? OfficeDiagnosticSeverity.Error
                : item.Severity == OfficeImageExportDiagnosticSeverity.Warning ? OfficeDiagnosticSeverity.Warning
                : OfficeDiagnosticSeverity.Information, item.Message, item.Source, "OfficeIMO.OneNote.Html", item.LossKind)));
        return html;
    }

    private static string Render(string name, IReadOnlyList<OneNotePageReference> pages, OneNoteHtmlExportOptions options,
        List<OfficeImageExportDiagnostic> diagnostics) {
        OfficeHtmlDocumentOptions output = options.HtmlOptions.DocumentOutput;
        string body = RenderPages(pages, options, diagnostics);
        if (output.Shell == OfficeHtmlShell.Fragment) return body;
        string nl = output.NewLine;
        string title = !string.IsNullOrWhiteSpace(output.Title) ? output.Title!
            : !string.IsNullOrWhiteSpace(name) ? name
            : output.TitleFallback ?? "OneNote";
        var html = new StringBuilder(body.Length + 2048);
        html.Append("<!DOCTYPE html>").Append(nl)
            .Append("<html lang=\"").Append(Attribute(output.Language ?? "en")).Append("\">").Append(nl)
            .Append("<head>").Append(nl)
            .Append("<meta charset=\"utf-8\">").Append(nl)
            .Append("<meta name=\"viewport\" content=\"width=device-width,initial-scale=1\">").Append(nl)
            .Append("<title>").Append(Text(title)).Append("</title>").Append(nl);
        string styles = OfficeHtmlDocumentShell.GetStylesheetMarkup(output, () => DefaultStyles);
        if (styles.Length > 0) html.Append(styles).Append(nl);
        html.Append("</head>").Append(nl).Append("<body");
        if (output.BodyClass.Length > 0) html.Append(" class=\"").Append(Attribute(output.BodyClass)).Append('"');
        return html.Append('>').Append(nl).Append(body).Append(nl).Append("</body>").Append(nl).Append("</html>").Append(nl).ToString();
    }

    private static string RenderPages(IReadOnlyList<OneNotePageReference> pages, OneNoteHtmlExportOptions options,
        List<OfficeImageExportDiagnostic> diagnostics) {
        var html = new StringBuilder(4096);
        html.Append("<main class=\"officeimo-onenote-visual\">");
        foreach (OneNotePageReference reference in pages) {
            string id = "officeimo-onenote-page-" + reference.Index.ToString(System.Globalization.CultureInfo.InvariantCulture);
            string title = string.IsNullOrWhiteSpace(reference.Page.Title) ? "Untitled page" : reference.Page.Title;
            OneNotePageVisualSnapshot snapshot = OneNotePageRenderer.CreateSnapshot(reference.Page, options.PageRendering);
            diagnostics.AddRange(snapshot.Diagnostics);
            var fallbackCodec = new OfficeRasterImageFallbackCodec(
                options.PageRendering.ImageCodec,
                diagnostics,
                reference.SectionPath + "/" + title);
            string svg = OfficeDrawingSvgExporter.ToSvg(
                snapshot.Drawing,
                options.PageRendering.UnitScale,
                OfficeSvgSizeUnit.Pixel,
                fallbackCodec,
                id + "-");
            html.Append("<figure class=\"officeimo-onenote-page\" data-page-index=\"")
                .Append(reference.Index.ToString(System.Globalization.CultureInfo.InvariantCulture))
                .Append("\" data-section-path=\"").Append(Attribute(reference.SectionPath))
                .Append("\" aria-labelledby=\"").Append(id).Append("\">")
                .Append(svg)
                .Append("<figcaption id=\"").Append(id).Append("\" class=\"officeimo-onenote-assistive\">")
                .Append(Text(title));
            if (options.IncludeAccessibleText) {
                string semanticText = OneNoteMarkdownProjection.ToText(reference.Page);
                if (!string.IsNullOrWhiteSpace(semanticText)) html.Append("\n").Append(Text(semanticText));
            }
            html.Append("</figcaption></figure>");
        }
        html.Append("</main>");
        return html.ToString();
    }

    private static string Text(string? value) => WebUtility.HtmlEncode(value ?? string.Empty);
    private static string Attribute(string? value) => WebUtility.HtmlEncode(value ?? string.Empty);
}
