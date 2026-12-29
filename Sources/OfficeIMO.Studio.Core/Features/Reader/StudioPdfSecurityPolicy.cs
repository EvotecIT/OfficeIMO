using OfficeIMO.Pdf;
using OfficeIMO.Studio.Infrastructure;

namespace OfficeIMO.Studio.Features.Reader;

internal static class StudioPdfSecurityPolicy {
    // Studio opens documents people choose on their own device. The whole file is held in memory, so the input limit
    // is the document storage limit; the stream, page-content, parsing-time and rendering budgets below bound the work
    // each operation does. A 110 MB, 7,000-page PDF opens and renders a page in about 230 MB.
    internal const long MaxInputBytes = StudioDocumentStorage.MaximumDocumentBytes;
    internal const int MaxPages = 100_000;
    // The largest page image: letter and A4 pages fit at 4x, so 2x-3x displays keep device resolution through normal
    // zoom levels.
    internal const long MaxRasterPixels = 8_400_000;
    // The renderer's working budget for one page: the page image, intermediate surfaces and decoded source images.
    // An interpolated 300 dpi colour A3 scan, as Quartz writes it, needs 60.4 million at a 13-inch iPad's width.
    internal const long MaximumRenderWorkingPixels = 64_000_000;
    // Uncompressed RGBA plus PNG framing, so the pixel budget rather than encoding governs a photographic page.
    internal const long MaximumRasterOutputBytes = MaxRasterPixels * 4L + 1024L * 1024L;
    internal static readonly TimeSpan RenderTimeout = TimeSpan.FromSeconds(30);
    // Display rendering keeps the drawings of the pages last shown and their decoded images: a 300 dpi scanned page
    // and its display-size copy take about 56 MB, so the tiles and zoom levels of the page in view reuse them. Larger
    // caches raised the peak footprint on scanned documents from 0.9 to 1.8 GB.
    internal const int DisplayCachedPages = 2;
    internal const long DisplayImageCacheBytes = 64L * 1024L * 1024L;

    // Content and object streams decode to several times their size, so what they may take grows with the file, up to
    // the library's own limits: a small file stays at 64 MB however much it claims.
    private const long MinimumDecodedBytes = 64L * 1024L * 1024L;
    private const int DecodedBytesPerInputByte = 16;

    private static long DecodedBytes(long inputBytes, long maximum) =>
        Math.Clamp(inputBytes * DecodedBytesPerInputByte, MinimumDecodedBytes, maximum);

    private static readonly TimeSpan MinimumParsingTime = TimeSpan.FromSeconds(10);
    private static readonly TimeSpan MaximumParsingTime = TimeSpan.FromSeconds(60);
    private const int ParsedBytesPerExtraSecond = 4 * 1024 * 1024;

    // A 37 MB file with 1.75 million objects parses in under 2 seconds on a desktop; a slow or busy device gets longer.
    private static TimeSpan ParsingTime(long inputBytes) {
        TimeSpan time = MinimumParsingTime + TimeSpan.FromSeconds(inputBytes / ParsedBytesPerExtraSecond);
        return time < MaximumParsingTime ? time : MaximumParsingTime;
    }

    internal static PdfLoadOptions CreateLoadOptions(long inputBytes, string? password = null) => new() {
        Password = password,
        Limits = new PdfReadLimits {
            MaxInputBytes = MaxInputBytes,
            // A 300 dpi colour A3 scan's page image decodes to 52 MB.
            MaxDecodedStreamBytes = (int)DecodedBytes(inputBytes, PdfReadLimits.DefaultMaxDecodedStreamBytes),
            MaxTotalDecodedStreamBytes = DecodedBytes(inputBytes, PdfReadLimits.DefaultMaxTotalDecodedStreamBytes),
            // Drawings and maps can hold tens of megabytes of vector content on one page.
            MaxPageContentBytes = (int)DecodedBytes(inputBytes, PdfReadLimits.DefaultMaxPageContentBytes),
            MaxRetainedContentBytes = DecodedBytes(inputBytes, PdfReadLimits.DefaultMaxRetainedContentBytes),
            MaxPages = MaxPages,
            MaxTextSearchMatches = 1_000_000,
            MaxObjectParsingTime = ParsingTime(inputBytes)
        }
    };

    /// <summary>
    /// Restates a read limit in the interface's terms; the engine's message names the API
    /// setting, which Studio users can't change.
    /// </summary>
    internal static StudioDocumentLimitException DescribeOpenLimit(OfficeLimitExceededException exception) =>
        PdfReadLimit.IsInputTooLarge(exception) ? StudioDocumentLimitException.TooLarge(exception.Limit ?? 0L, exception)
        : IsPageLimit(exception) ? StudioDocumentLimitException.TooManyPages(exception.Limit ?? 0L, exception)
        : StudioDocumentLimitException.TooComplex(exception);

    private static bool IsPageLimit(OfficeLimitExceededException exception) =>
        exception.Owner == OfficeLimitOwners.Pdf && exception.LimitName == nameof(PdfReadLimits.MaxPages);
}
