using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

/// <summary>The PDF document and report of an explicit render request, with the retained surfaces that produced them.</summary>
public sealed class HtmlPdfRenderRequestResult : OfficeConversionResult<PdfCore.PdfDocument> {
    internal HtmlPdfRenderRequestResult(HtmlRenderResult renderResult, PdfCore.PdfDocumentConversionResult output,
        OfficeConversionReport report) : base(output.Value, report) {
        RenderResult = renderResult ?? throw new ArgumentNullException(nameof(renderResult));
        Output = output;
    }

    /// <summary>Resolved request, selected surfaces, source offsets, clipping, and HTML diagnostics.</summary>
    public HtmlRenderResult RenderResult { get; }

    /// <summary>Typed stage evidence behind <see cref="OfficeConversionResult{T}.Report"/>.</summary>
    internal PdfCore.PdfDocumentConversionResult Output { get; }

    /// <summary>Serializes the completed PDF document.</summary>
    public byte[] ToBytes(CancellationToken cancellationToken = default) => Output.ToBytes(cancellationToken);
}
