namespace OfficeIMO.Pdf;

/// <summary>Size optimization operations for one PDF document.</summary>
public sealed class PdfDocumentOptimization {
    private readonly PdfDocument _document;

    internal PdfDocumentOptimization(PdfDocument document) => _document = document;

    /// <summary>Builds an optimization opportunity report without modifying the PDF.</summary>
    public PdfOptimizationReport Analyze() => _document.AnalyzeOptimization(null);

    /// <summary>
    /// Estimates the size <see cref="Apply(PdfOptimizationOptions, System.Threading.CancellationToken)"/> would return, without changing
    /// the document. Documents with few images are compressed in full and give the exact size. For the others a sample of the images is
    /// compressed, and the result carries the expected range; such an estimate does not check <see cref="PdfOptimizationOptions.MaxOutputBytes"/>.
    /// </summary>
    public PdfOptimizationEstimate Estimate(PdfOptimizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        return _document.EstimateOptimization(PdfOperationCancellation.Bind(options ?? new PdfOptimizationOptions(), cancellationToken)!);
    }

    /// <summary>
    /// Makes the PDF smaller. The result is lossless unless the options set an image quality or a target size.
    /// </summary>
    public PdfOptimizationActionResult Apply(PdfOptimizationOptions? options = null, System.Threading.CancellationToken cancellationToken = default) {
        options = PdfOperationCancellation.Bind(options, createWhenNull: true, cancellationToken);
        return _document.ApplyEdit(_document.Optimize(options), nameof(Apply), cancellationToken);
    }

    /// <summary>Applies a named deterministic lossless optimization profile.</summary>
    public PdfOptimizationActionResult Apply(PdfOptimizationProfile profile) => _document.ApplyEdit(_document.Optimize(profile), nameof(Apply));
}
