using OfficeIMO.AsciiDoc;
using OfficeIMO.AsciiDoc.Markdown;
using OfficeIMO.Markdown.Pdf;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.AsciiDoc.Pdf;

internal static class AsciiDocPdfConversionEngine {
    internal static PdfCore.PdfDocumentConversionResult Convert(AsciiDocDocument document, AsciiDocPdfExportOptions effective, System.Threading.CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);

        OfficeConversionReport projectionReport = null!;
        effective.ProjectionOptions.OnReport = report => projectionReport = report;
        var projection = document.ToMarkdown(effective.ProjectionOptions, cancellationToken);
        PdfCore.PdfDocumentConversionResult result = MarkdownPdfConverterExtensions.ConvertSnapshot(projection, effective.MarkdownOptions, cancellationToken);
        return result
            .WithSourceConversionReport(projectionReport)
            .WithAdditionalWarnings(ToPdfWarnings(document));
    }

    private static IEnumerable<PdfCore.PdfConversionWarning> ToPdfWarnings(AsciiDocDocument document) {
        foreach (AsciiDocDiagnostic diagnostic in document.Diagnostics) {
            yield return new PdfCore.PdfConversionWarning(
                "OfficeIMO.AsciiDoc.Pdf",
                diagnostic.Code,
                "parser @ " + diagnostic.Span,
                diagnostic.Message,
                ToPdfSeverity(diagnostic.Severity),
                details: new Dictionary<string, string> {
                    ["stage"] = "parse",
                    ["sourceSpan"] = diagnostic.Span.ToString()
                });
        }

    }

    private static PdfCore.PdfConversionWarningSeverity ToPdfSeverity(AsciiDocDiagnosticSeverity severity) => severity switch {
        AsciiDocDiagnosticSeverity.Error => PdfCore.PdfConversionWarningSeverity.Error,
        AsciiDocDiagnosticSeverity.Warning => PdfCore.PdfConversionWarningSeverity.Warning,
        _ => PdfCore.PdfConversionWarningSeverity.Information
    };
}
