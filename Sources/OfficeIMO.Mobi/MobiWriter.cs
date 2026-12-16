using OfficeIMO.Epub;

namespace OfficeIMO.Mobi;

/// <summary>Writes reflowable, unencrypted standalone Kindle Format 8 (AZW3) ebooks.</summary>
internal static class MobiWriter {
    private const int MaximumChapters = 1000;
    /// <summary>Loads an EPUB with its spine markup and resources and writes a standalone AZW3 to a caller-owned stream.</summary>
    /// <exception cref="NotSupportedException">The EPUB requires decryption.</exception>
    /// <exception cref="OfficeConversionException"><see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the report contains loss.</exception>
    internal static OfficeConversionReport WriteAzw3(Stream source, Stream destination, long maxInputBytes, EpubAzw3ExportOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        if (maxInputBytes < 1L) throw new ArgumentOutOfRangeException(nameof(maxInputBytes), "The input byte limit must be positive.");
        EpubAzw3ExportOptions effective = EpubAzw3ExportOptions.Snapshot(options);
        EpubDocument book = EpubDocument.Load(source, new EpubLoadOptions {
            MaxInputBytes = maxInputBytes, IncludeRawHtml = true, IncludeResourceData = true,
            MaxTotalRawHtmlBytes = MobiHeader.MaximumExpandedText, MaxChapters = MaximumChapters, FallbackToHtmlScan = false
        }, cancellationToken);
        return Write(book, destination, effective, cancellationToken);
    }

    /// <summary>Writes a standalone AZW3 from an EPUB document loaded with raw HTML and resource data.</summary>
    /// <remarks>The report counts chapters written and records limitations. Loss rejection occurs before writing any bytes.</remarks>
    internal static OfficeConversionReport WriteAzw3(EpubDocument book, Stream destination, EpubAzw3ExportOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Write(book, destination, EpubAzw3ExportOptions.Snapshot(options), cancellationToken);

    private static OfficeConversionReport Write(EpubDocument book, Stream destination, EpubAzw3ExportOptions options,
        CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(book);
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("The destination stream must be writable.", nameof(destination));
        cancellationToken.ThrowIfCancellationRequested();
        if (book.Encryption.Any(item => item.RequiresDecryption))
            throw new NotSupportedException("EPUB resources that require decryption cannot be written as AZW3.");
        if (book.Diagnostics.Any(finding => finding.Code is "epub.chapter.count-limit" or "epub.chapter.size-limit" or
            "epub.chapter.text-total-limit" or "epub.chapter.raw-html-total-limit"))
            throw new InvalidDataException("The EPUB chapter extraction exceeded its limits. AZW3 output was not written.");
        if (book.Chapters.Count is < 1 or > MaximumChapters || book.Chapters.Any(chapter => chapter.Html == null))
            throw new InvalidDataException("AZW3 needs one to 1,000 EPUB chapters with retained source markup.");
        if (book.Chapters.Sum(chapter => (long)Kf8Binary.Utf8.GetByteCount(chapter.Html!)) > MobiHeader.MaximumExpandedText)
            throw new InvalidDataException("The EPUB chapter markup exceeds the AZW3 writer's 16 MiB text budget.");
        long outputLimit = Math.Min(options.MaxOutputBytes, MobiDocument.MaxInputBytes);
        var projection = new Kf8Publication(book, outputLimit, cancellationToken);
        return projection.Write(destination, outputLimit, options.LossPolicy);
    }
}
