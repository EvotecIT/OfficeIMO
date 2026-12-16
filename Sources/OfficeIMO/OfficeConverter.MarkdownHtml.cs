using OfficeIMO.Html;
using OfficeIMO.Markdown;
using OfficeIMO.Markdown.Html;
using OfficeIMO.Word.Html;
using OfficeIMO.Word.Markdown;

namespace OfficeIMO;

public static partial class OfficeConverter {
    internal static MarkdownWordExportOptions ConfigureMarkdownHtml(MarkdownWordExportOptions? options, CancellationToken token) {
        MarkdownWordExportOptions configured = options?.Clone() ?? new();
        configured.RawHtmlRenderer = (text, destination, sink) => {
            token.ThrowIfCancellationRequested();
            var html = HtmlConversionDocument.Parse(text, null, token);
            var import = new HtmlWordExportOptions();
            destination.AddHtml(html, import);
            if (import.ConversionReport is { } report) {
                foreach (HtmlDiagnostic finding in report.Diagnostics)
                    sink?.Invoke(new WordMarkdownConversionDiagnostic(finding.Code, finding.Message, finding.LossKind,
                        finding.Severity switch {
                            OfficeDiagnosticSeverity.Information => OfficeDiagnosticSeverity.Information,
                            OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
                            _ => OfficeDiagnosticSeverity.Warning
                        }, finding.Source ?? finding.Provenance.SourceAddress, finding.Component));
            }
            return true;
        };
        configured.RawHtmlParser = (text, sink) => {
            token.ThrowIfCancellationRequested();
            var html = HtmlConversionDocument.Parse(text, null, token);
            OfficeConversionReport report = null!;
            MarkdownDocument markdown = html.ToMarkdown(new() { OnReport = delivered => report = delivered }, token);
            foreach (OfficeDiagnostic finding in report.Diagnostics)
                sink?.Invoke(new WordMarkdownConversionDiagnostic(finding.Code, finding.Message, finding.LossKind,
                    finding.Severity, finding.Location, finding.Format));
            return markdown;
        };
        return configured;
    }
}
