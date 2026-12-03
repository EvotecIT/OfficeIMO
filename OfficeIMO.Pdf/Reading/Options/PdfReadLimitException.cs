namespace OfficeIMO.Pdf;

/// <summary>Thrown when a PDF exceeds an explicit bounded-read resource limit.</summary>
public sealed class PdfReadLimitException : IOException {
    internal PdfReadLimitException(PdfReadLimitKind kind, long limit, long actual, string message)
        : base(message) {
        Kind = kind;
        Limit = limit;
        Actual = actual;
    }

    /// <summary>Resource budget that was exceeded.</summary>
    public PdfReadLimitKind Kind { get; }

    /// <summary>Configured maximum value.</summary>
    public long Limit { get; }

    /// <summary>Observed value when the parser stopped.</summary>
    public long Actual { get; }

    /// <summary>Content nesting stopped because the thread's call stack ran low, before the configured depth.</summary>
    internal bool IsCallStackExhaustion { get; private init; }

    internal static PdfReadLimitException CallStackExhausted(long limit, long depth) =>
        new(PdfReadLimitKind.ContentNestingDepth, limit, depth,
            "PDF content nesting exceeded the available call stack at depth " +
            depth.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".") { IsCallStackExhaustion = true };

    /// <summary>The input is larger than <see cref="PdfReadLimits.MaxInputBytes"/>; the message names the setting that raises it.</summary>
    internal static PdfReadLimitException InputTooLarge(long limit, long actual) =>
        new(
            PdfReadLimitKind.InputBytes,
            limit,
            actual,
            (actual > limit + 1L
                ? "The PDF is " + FormatCount(actual) + " bytes, above the " + FormatCount(limit) + "-byte input limit."
                : "The PDF is larger than the " + FormatCount(limit) + "-byte input limit.") +
            " Raise PdfReadLimits.MaxInputBytes to read larger files.");

    /// <summary>The page tree holds more pages than <see cref="PdfReadLimits.MaxPages"/>; the message names the setting that raises it.</summary>
    internal static PdfReadLimitException TooManyPages(long limit, long actual) =>
        new(
            PdfReadLimitKind.Pages,
            limit,
            actual,
            "The PDF has more than " + FormatCount(limit) + " pages, the page limit. Raise PdfReadLimits.MaxPages to read longer documents.");

    private static string FormatCount(long value) => value.ToString("N0", System.Globalization.CultureInfo.InvariantCulture);

    internal static PdfReadLimitException Create(PdfReadLimitKind kind, long limit, long actual) =>
        new(
            kind,
            limit,
            actual,
            "PDF read limit exceeded for " + kind + ": observed " + actual.ToString(System.Globalization.CultureInfo.InvariantCulture) +
            ", maximum " + limit.ToString(System.Globalization.CultureInfo.InvariantCulture) + ".");
}
