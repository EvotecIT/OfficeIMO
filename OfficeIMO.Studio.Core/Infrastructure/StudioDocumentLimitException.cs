using System.Globalization;

namespace OfficeIMO.Studio.Infrastructure;

/// <summary>The document is larger, or has more pages, than OfficeIMO Studio opens.</summary>
internal sealed class StudioDocumentLimitException : IOException {
    private StudioDocumentLimitException(StudioDocumentLimit limit, long maximum, string message, Exception? innerException)
        : base(message, innerException) {
        Limit = limit;
        Maximum = maximum;
    }

    internal StudioDocumentLimit Limit { get; }

    /// <summary>The largest accepted value: bytes for <see cref="StudioDocumentLimit.Size"/>, pages for <see cref="StudioDocumentLimit.Pages"/>.</summary>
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
}

internal enum StudioDocumentLimit {
    Size,
    Pages
}
