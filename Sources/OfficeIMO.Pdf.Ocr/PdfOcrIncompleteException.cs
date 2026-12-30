using System.Collections.ObjectModel;

namespace OfficeIMO.Pdf.Ocr;

/// <summary>
/// Some pages of a document could not be recognized. The pages that were recognized are kept in <see cref="Result"/>, so
/// long and paid recognition is not lost, and the caller decides whether an incomplete document is good enough.
/// </summary>
/// <remarks>When no page at all is recognized, the first page's own exception is thrown instead.</remarks>
public sealed class PdfOcrIncompleteException : Exception {
    internal PdfOcrIncompleteException(PdfOcrMergeResult result, IDictionary<int, Exception> failedPages, Exception first)
        : base(BuildMessage(result, failedPages, first), first) {
        Result = result;
        FailedPages = new ReadOnlyDictionary<int, Exception>(failedPages);
    }

    internal PdfOcrIncompleteException(PdfOcrIncompleteException source, PdfSearchableOcrReview review)
        : base(source.Message, source.InnerException) {
        Result = source.Result;
        FailedPages = source.FailedPages;
        SearchableReview = review;
    }

    /// <summary>Text and evidence of the recognized pages, together with the document's own text.</summary>
    public PdfOcrMergeResult Result { get; }

    /// <summary>Why each missing page has no recognized text, by one-based page number.</summary>
    public IReadOnlyDictionary<int, Exception> FailedPages { get; }

    /// <summary>Review of the recognized pages that can still write a searchable PDF. Present when a searchable PDF was requested.</summary>
    public PdfSearchableOcrReview? SearchableReview { get; }

    private static string BuildMessage(PdfOcrMergeResult result, IDictionary<int, Exception> failedPages, Exception first) {
        int[] pages = failedPages.Keys.OrderBy(static page => page).ToArray();
        return $"{pages.Length} page(s) could not be recognized: {string.Join(", ", pages.Take(10))}{(pages.Length > 10 ? ", ..." : string.Empty)}. " +
            $"The {result.Pages.Count} recognized page(s) are kept in Result. First failure: {first.Message}";
    }
}
