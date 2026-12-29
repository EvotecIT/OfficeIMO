using System.Globalization;

namespace OfficeIMO.Pdf;

/// <summary>
/// Creates the failure of a PDF read that reaches one of its limits. <see cref="OfficeLimitExceededException.LimitName"/>
/// is the option or parameter the caller sets, or a stable name for a fixed limit that no option changes.
/// </summary>
internal static class PdfReadLimit {
    private const string CallStackMarker = "OfficeIMO.Pdf.CallStackExhausted";
    private const string InputSizeMarker = "OfficeIMO.Pdf.InputTooLarge";
    private const string RenderOutputMarker = "OfficeIMO.Pdf.RenderOutput";

    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, long? actual, string message) =>
        new(OfficeLimitOwners.Pdf, limitName, limit, actual, message);

    internal static OfficeLimitExceededException Exceeded(string limitName, long? limit, long? actual) =>
        Exceeded(limitName, limit, actual, "PDF read limit exceeded for " + limitName + ": observed " + actual + ", maximum " + limit + "." +
            // Limits of other options, such as rendering ones, have other names; a shared name goes through ExceededOption.
            (typeof(PdfReadLimits).GetProperty(limitName) is null ? string.Empty
                : " Raise PdfLoadOptions.Limits." + limitName + " to read this file."));

    /// <summary>A limit of one operation's own options, which may share its name with a read limit.</summary>
    internal static OfficeLimitExceededException ExceededOption(string optionsType, string limitName, long? limit, long? actual) =>
        Exceeded(limitName, limit, actual, "PDF limit exceeded for " + limitName + ": observed " + actual + ", maximum " + limit +
            ". Raise " + optionsType + "." + limitName + " to allow more.");

    /// <summary>Content nested deeper than the remaining call stack can follow.</summary>
    internal static OfficeLimitExceededException CallStackExhausted(long limit, long depth) {
        OfficeLimitExceededException exception = Exceeded(nameof(PdfReadLimits.MaxContentNestingDepth), limit, depth,
            "PDF content nesting exceeded the available call stack at depth " + depth.ToString(CultureInfo.InvariantCulture) + ".");
        exception.Data[CallStackMarker] = true;
        return exception;
    }

    internal static bool IsCallStackExhaustion(OfficeLimitExceededException exception) =>
        exception.Owner == OfficeLimitOwners.Pdf && exception.Data.Contains(CallStackMarker);

    /// <summary>An input over the byte limit. The probe stops one byte past the limit, so an exact size is only known for larger values.</summary>
    internal static OfficeLimitExceededException InputTooLarge(long limit, long actual) {
        OfficeLimitExceededException exception = Exceeded(nameof(PdfLoadOptions.MaxInputBytes), limit, actual,
            (actual > limit + 1L
                ? "The PDF is " + FormatCount(actual) + " bytes, above the " + FormatCount(limit) + "-byte input limit."
                : "The PDF is larger than the " + FormatCount(limit) + "-byte input limit.") +
            " Raise PdfLoadOptions.MaxInputBytes to read larger files.");
        exception.Data[InputSizeMarker] = true;
        return exception;
    }

    /// <summary>The PDF itself is larger than the byte limit. Other work bounded by the same option is not a file size.</summary>
    internal static bool IsInputTooLarge(OfficeLimitExceededException exception) =>
        exception.Owner == OfficeLimitOwners.Pdf && exception.Data.Contains(InputSizeMarker);

    /// <summary>Encoded page output over a byte limit.</summary>
    internal static OfficeLimitExceededException RenderOutputExceeded(string limitName, long? limit, long? actual) {
        OfficeLimitExceededException exception = Exceeded(limitName, limit, actual);
        exception.Data[RenderOutputMarker] = true;
        return exception;
    }

    /// <summary>Whether encoded page output reached its limit, also when a folder save restated the failure with the files it wrote.</summary>
    internal static bool IsRenderOutput(Exception? exception) =>
        exception is OfficeLimitExceededException { Owner: OfficeLimitOwners.Pdf } limit &&
        (limit.Data.Contains(RenderOutputMarker) ||
            limit.InnerException is OfficeLimitExceededException inner && inner.LimitName == limit.LimitName && IsRenderOutput(inner));

    internal static OfficeLimitExceededException TooManyPages(long limit, long actual) =>
        Exceeded(nameof(PdfReadLimits.MaxPages), limit, actual,
            "The PDF has more than " + FormatCount(limit) + " pages, the page limit. Raise PdfReadLimits.MaxPages to read longer documents.");

    private static string FormatCount(long value) => value.ToString("N0", CultureInfo.InvariantCulture);
}
