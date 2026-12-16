using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>
/// Creates the failure of a PDF read that reaches one of its limits. <see cref="OfficeLimitExceededException.LimitName"/>
/// is the <see cref="PdfReadLimitKind"/> name.
/// </summary>
internal static class PdfReadLimit {
    private const string CallStackMarker = "OfficeIMO.Pdf.CallStackExhausted";

    internal static OfficeLimitExceededException Exceeded(PdfReadLimitKind kind, long? limit, long? actual, string message) =>
        new(OfficeLimitOwners.Pdf, kind.ToString(), limit, actual, message);

    internal static OfficeLimitExceededException Exceeded(PdfReadLimitKind kind, long? limit, long? actual) =>
        Exceeded(kind, limit, actual, "PDF read limit exceeded for " + kind + ": observed " + actual + ", maximum " + limit + ".");

    /// <summary>Content nested deeper than the remaining call stack can follow.</summary>
    internal static OfficeLimitExceededException CallStackExhausted(long limit, long depth) {
        OfficeLimitExceededException exception = Exceeded(PdfReadLimitKind.ContentNestingDepth, limit, depth,
            "PDF content nesting exceeded the available call stack at depth " + depth.ToString(CultureInfo.InvariantCulture) + ".");
        exception.Data[CallStackMarker] = true;
        return exception;
    }

    internal static bool IsCallStackExhaustion(OfficeLimitExceededException exception) =>
        exception.Owner == OfficeLimitOwners.Pdf && exception.Data.Contains(CallStackMarker);

    /// <summary>An input over the byte limit. The probe stops one byte past the limit, so an exact size is only known for larger values.</summary>
    internal static OfficeLimitExceededException InputTooLarge(long limit, long actual) =>
        Exceeded(PdfReadLimitKind.InputBytes, limit, actual,
            (actual > limit + 1L
                ? "The PDF is " + FormatCount(actual) + " bytes, above the " + FormatCount(limit) + "-byte input limit."
                : "The PDF is larger than the " + FormatCount(limit) + "-byte input limit.") +
            " Raise PdfLoadOptions.MaxInputBytes to read larger files.");

    internal static OfficeLimitExceededException TooManyPages(long limit, long actual) =>
        Exceeded(PdfReadLimitKind.Pages, limit, actual,
            "The PDF has more than " + FormatCount(limit) + " pages, the page limit. Raise PdfReadLimits.MaxPages to read longer documents.");

    private static string FormatCount(long value) => value.ToString("N0", CultureInfo.InvariantCulture);
}
