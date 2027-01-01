using OfficeIMO.Ocr;
using OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>Optional OCR operations for loaded PDF documents.</summary>
public static partial class PdfOcrExtensions {
    /// <summary>Previews one page using the same region, perspective, and scan preparation as OCR, without invoking a provider.
    /// Provider orientation detection and the straightening of <see cref="PdfOcrMergeOptions.StraightenScans"/> are not performed. Source bytes remain unchanged.</summary>
    public static Task<PdfScanPreview> PreviewScanAsync(this PdfDocument document, int pageNumber,
        PdfOcrMergeOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return PdfOcr.PreviewScanAsync(document.GetBytesForOperation(cancellationToken), pageNumber,
            options?.Clone() ?? new PdfOcrMergeOptions(), document.ReadOptions, cancellationToken);
    }

    /// <summary>
    /// Renders selected pages, invokes an engine-neutral OCR provider, and merges accepted spans into the
    /// same logical result contract returned by <see cref="PdfDocument.Read"/>.
    /// </summary>
    /// <exception cref="PdfOcrIncompleteException">Some pages could not be recognized. The exception holds the others.</exception>
    public static Task<PdfOcrMergeResult> ReadWithOcrAsync(
        this PdfDocument document,
        IOcrEngine engine,
        PdfOcrMergeOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        return PdfOcr.RecognizeAndMergeAsync(
            document.GetBytesForOperation(cancellationToken),
            engine,
            options,
            document.ReadOptions,
            cancellationToken);
    }

    /// <summary>
    /// Returns a PDF with geometry-aligned invisible text for accepted OCR spans. Pages without accepted OCR
    /// content remain unchanged. Existing digital signatures may block the required full rewrite.
    /// </summary>
    /// <exception cref="PdfOcrIncompleteException">Some pages could not be recognized. Its searchable review writes the others.</exception>
    public static async Task<PdfSearchableOcrResult> MakeSearchableAsync(
        this PdfDocument document,
        IOcrEngine engine,
        PdfOcrMergeOptions? options = null,
        CancellationToken cancellationToken = default) {
        var review = await document.PrepareSearchableOcrAsync(engine, options, cancellationToken).ConfigureAwait(false);
        var result = review.ApplyAll(cancellationToken);
        return result.WasModified ? result : new PdfSearchableOcrResult(document, result.Ocr, result.ModifiedPages, result.WrittenWords);
    }

    /// <summary>Recognizes a private source snapshot and returns review evidence without modifying or publishing a PDF.</summary>
    public static async Task<PdfSearchableOcrReview> PrepareSearchableOcrAsync(
        this PdfDocument document,
        IOcrEngine engine,
        PdfOcrMergeOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        ArgumentNullException.ThrowIfNull(engine);
        cancellationToken.ThrowIfCancellationRequested();
        PdfDocument snapshot = PdfDocument.LoadOwned(document.GetReportBytes(cancellationToken), document.ReadOptions, cancellationToken);
        PdfOcrMergeOptions effectiveOptions = options?.Clone() ?? new PdfOcrMergeOptions();
        effectiveOptions.Validate();
        if (effectiveOptions.ReadOptions.PageSelector != null)
            NormalizeReviewPageSelection(effectiveOptions, snapshot.Inspect(snapshot.ReadOptions, cancellationToken).PageCount);

        PdfOcrMergeResult ocr;
        try {
            ocr = await snapshot.ReadWithOcrAsync(engine, effectiveOptions, cancellationToken).ConfigureAwait(false);
        } catch (PdfOcrIncompleteException incomplete) {
            throw new PdfOcrIncompleteException(incomplete, new PdfSearchableOcrReview(snapshot, effectiveOptions, incomplete.Result));
        }
        return new PdfSearchableOcrReview(snapshot, effectiveOptions, ocr);
    }

    // Mutation-oriented reviews recognize each physical page once, in its first selected order.
    internal static void NormalizeReviewPageSelection(PdfOcrMergeOptions capturedOptions, int pageCount) {
        if (capturedOptions.ReadOptions.PageSelector is not { } selection) return;
        int[] uniquePages = selection.Resolve(pageCount).Distinct().ToArray();
        capturedOptions.ReadOptions = PdfLoadOptions.WithPageSelector(capturedOptions.ReadOptions, OfficePageSelector.From(uniquePages));
    }
}
