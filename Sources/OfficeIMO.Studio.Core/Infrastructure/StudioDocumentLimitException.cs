using System.Globalization;

namespace OfficeIMO.Studio.Infrastructure;

/// <summary>The document is larger, has more pages, or needs more work to read than OfficeIMO Studio opens.</summary>
internal sealed class StudioDocumentLimitException : IOException {
    private StudioDocumentLimitException(StudioDocumentLimit limit, long maximum, string message, Exception? innerException)
        : base(message, innerException) {
        Limit = limit;
        Maximum = maximum;
    }

    internal StudioDocumentLimit Limit { get; }

    /// <summary>The largest accepted value: bytes for <see cref="StudioDocumentLimit.Size"/>, pages for <see cref="StudioDocumentLimit.Pages"/>, otherwise 0.</summary>
    internal long Maximum { get; }

    /// <summary>The maximum in whole megabytes (MiB), as the interface states it.</summary>
    internal long MaximumMegabytes => Maximum / (1024L * 1024L);

    internal static StudioDocumentLimitException TooLarge(long maximumBytes, Exception? innerException = null) =>
        new(StudioDocumentLimit.Size, maximumBytes,
            "This document is larger than " + (maximumBytes / (1024L * 1024L)).ToString("N0", CultureInfo.InvariantCulture) +
            " MB, the largest file OfficeIMO Studio opens.", innerException);

    internal static StudioDocumentLimitException TooManyPages(long maximumPages, Exception? innerException = null) =>
        new(StudioDocumentLimit.Pages, maximumPages,
            "This PDF has more than " + maximumPages.ToString("N0", CultureInfo.InvariantCulture) +
            " pages, the most OfficeIMO Studio opens.", innerException);

    internal static StudioDocumentLimitException TooComplex(Exception? innerException = null) =>
        new(StudioDocumentLimit.Complexity, 0L,
            "This PDF is too complex for OfficeIMO Studio to open safely. It may be damaged.", innerException);
}

internal enum StudioDocumentLimit {
    Size,
    Pages,
    /// <summary>Reading the document takes more objects, decoded data or time than its size justifies.</summary>
    Complexity
}
