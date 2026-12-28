using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>Converts a parsed OfficeIMO HTML source document through the shared HTML render scene.</summary>
public static partial class HtmlPdfConverterExtensions {
    /// <summary>Converts a parsed HTML document to PDF plus an immutable diagnostics snapshot.</summary>
    internal static PdfCore.PdfDocumentConversionResult ConvertToPdfWithEvidence(this HtmlConversionDocument document, HtmlPdfExportOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        ArgumentNullException.ThrowIfNull(document);
        HtmlPdfRenderResult rendered = HtmlPdfRenderedConverter.Convert(
            document,
            Normalize(options), cancellationToken);
        return CreateResult(rendered);
    }

    /// <summary>Asynchronously converts a parsed HTML document to PDF plus an immutable diagnostics snapshot.</summary>
    internal static async Task<PdfCore.PdfDocumentConversionResult> ConvertToPdfWithEvidenceAsync(
        this HtmlConversionDocument document,
        HtmlPdfExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        cancellationToken.ThrowIfCancellationRequested();
        HtmlPdfRenderResult rendered = await HtmlPdfRenderedConverter.ConvertAsync(
            document,
            Normalize(options),
            cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return CreateResult(rendered);
    }

    private static HtmlPdfExportOptions Normalize(HtmlPdfExportOptions? options) {
        // Copying the options is the first work of a conversion, so a first one prepares the style engine from here on.
        HtmlComputedStyleEngine.BeginInitialization();
        return HtmlPdfExportOptions.CreateEffective(options);
    }

    /// <summary>Serializes a completed conversion while honoring the supplied cancellation token.</summary>
    internal static byte[] SerializeToBytes(PdfCore.PdfDocumentConversionResult result, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = result.ToBytes(cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    internal static PdfCore.PdfDocumentConversionResult CreateResult(HtmlPdfRenderResult rendered) {
        return new PdfCore.PdfDocumentConversionResult(rendered.Document, CollectRenderDiagnostics(rendered));
    }

    internal static PdfCore.PdfConversionReport CollectRenderDiagnostics(HtmlPdfRenderResult rendered) =>
        CollectRenderDiagnostics(rendered.Diagnostics, rendered.ConversionReport);

    internal static PdfCore.PdfConversionReport CollectRenderDiagnostics(IEnumerable<HtmlDiagnostic> diagnostics, PdfCore.PdfConversionReport report) {
        foreach (HtmlDiagnostic diagnostic in diagnostics) {
            var details = string.IsNullOrWhiteSpace(diagnostic.Detail)
                ? null
                : new Dictionary<string, string> { ["Detail"] = diagnostic.Detail! };
            report.Add(new PdfCore.PdfConversionWarning(
                diagnostic.Component,
                diagnostic.Code,
                diagnostic.Source ?? "html-render",
                diagnostic.Message,
                MapSeverity(diagnostic.Severity),
                diagnostic.LossKind,
                details: details));
        }

        return report;
    }

    private static OfficeDiagnosticSeverity MapSeverity(OfficeDiagnosticSeverity severity) => severity switch {
        OfficeDiagnosticSeverity.Information => OfficeDiagnosticSeverity.Information,
        OfficeDiagnosticSeverity.Error => OfficeDiagnosticSeverity.Error,
        _ => OfficeDiagnosticSeverity.Warning
    };
}
