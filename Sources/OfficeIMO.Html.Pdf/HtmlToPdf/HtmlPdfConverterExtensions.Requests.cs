namespace OfficeIMO.Html.Pdf;

//Explicit render-request HTML-to-PDF entry points.
public static partial class HtmlPdfConverterExtensions {
    /// <summary>Executes an explicit PDF render request and returns its retained surfaces together with the PDF output.</summary>
    public static HtmlPdfRenderRequestResult RenderPdf(
        this HtmlConversionDocument document,
        HtmlRenderRequest request,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(request);
        return HtmlPdfRenderedConverter.Complete(document, ResolvePdfOptions(request), cancellationToken,
            CompleteRequestResult, request);
    }

    /// <summary>Asynchronously executes an explicit PDF render request and returns its retained surfaces with the PDF output.</summary>
    public static async Task<HtmlPdfRenderRequestResult> RenderPdfAsync(
        this HtmlConversionDocument document,
        HtmlRenderRequest request,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(request);
        return await HtmlPdfRenderedConverter.CompleteAsync(document, ResolvePdfOptions(request), cancellationToken,
            (rendered, token) => Task.FromResult(CompleteRequestResult(rendered, token)), request).ConfigureAwait(false);
    }

    private static HtmlPdfExportOptions ResolvePdfOptions(HtmlRenderRequest request) {
        HtmlRenderOptions settings = request.Options;
        return settings is HtmlPdfExportOptions pdf ? pdf.Clone() : new HtmlPdfExportOptions(settings);
    }

    // Serialize inside the render deadline, as ToPdf(options) does, so the returned bytes are already complete.
    private static HtmlPdfRenderRequestResult CompleteRequestResult(HtmlPdfRenderResult rendered, CancellationToken cancellationToken) {
        if (rendered.RenderResult == null) {
            throw new InvalidOperationException("The explicit PDF render did not retain its resolved request result.");
        }
        OfficeIMO.Pdf.PdfDocumentConversionResult output = CreateResult(rendered);
        OfficeIMO.Pdf.PdfConversionEvidence.CompleteModel(output, "Html", failOnLoss: false,
            System.Diagnostics.Stopwatch.StartNew(), cancellationToken, out OfficeConversionReport report);
        return new HtmlPdfRenderRequestResult(rendered.RenderResult, output, report);
    }
}
