namespace OfficeIMO.Archives;

public sealed partial class ArchiveReader {
    /// <summary>Verifies and extracts the selected files of an archive into a new or empty directory without executing anything.
    /// ZIP, 7z, RAR5, legacy RAR, CAB, ordinary MSI, ar, ASCII cpio, ISO 9660, WIM and TAR archives are supported, as are gzip,
    /// Zstandard, xz, lzip, LZ4, bzip2, LZMA-alone, Unix compress and Brotli streams, which extract to one file under their
    /// stored name or the archive name without its compression suffix. TAR and cpio links and device records are never
    /// created; selecting one fails the extraction. Files are staged beside the destination and published together.
    /// A <c>.001</c> path also opens the numbered parts that follow it in the same folder.</summary>
    /// <exception cref="OfficeLimitExceededException">A configured or fixed managed admission ceiling is exhausted.</exception>
    /// <exception cref="OfficeInvalidFileException">The input is corrupt, unsafe or conflicting.</exception>
    /// <exception cref="NotSupportedException">The input uses an unsupported format or extraction feature.</exception>
    /// <exception cref="IOException">The destination is occupied, contains links, or cannot be published.</exception>
    public static ArchiveExtractionResult Extract(string path, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        path != null && ArchiveVolumeStream.IsNumberedStart(path)
            ? ArchiveExtractor.Extract(new[] { path }, destinationDirectory, options, cancellationToken)
            : ArchiveExtractor.Extract(path!, destinationDirectory, options, cancellationToken);

    /// <summary>Extracts an archive read from a stream, from its current position through EOF, under the input limit.
    /// The stream stays open. <see cref="ArchiveReaderOptions.SourceName"/> names a stream whose format or extracted file
    /// name depends on its file name.</summary>
    /// <inheritdoc cref="Extract(string, string, ArchiveExtractionOptions?, CancellationToken)"/>
    public static ArchiveExtractionResult Extract(Stream source, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) =>
        ArchiveExtractor.Extract(source, destinationDirectory, options, cancellationToken);

    /// <summary>Extracts one ordered volume set. ZIP (split or spanned), 7z, CAB, legacy RAR and RAR5 sets are detected from
    /// the first volume, or from a signature within the configured 7z or ZIP prefix allowance; any other set is read as byte
    /// slices of one archive of any supported format. Only the supplied paths are opened, except that a single <c>.001</c>
    /// path also opens its consecutively numbered siblings. A single other path is extracted as one archive.</summary>
    /// <inheritdoc cref="Extract(string, string, ArchiveExtractionOptions?, CancellationToken)"/>
    public static ArchiveExtractionResult Extract(IReadOnlyList<string> volumePaths, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumePaths);
        return volumePaths.Count == 1 && !ArchiveVolumeStream.IsNumberedStart(volumePaths[0])
            ? ArchiveExtractor.ExtractSingleVolume(volumePaths[0], destinationDirectory, options, cancellationToken)
            : ArchiveExtractor.Extract(volumePaths, destinationDirectory, options, cancellationToken);
    }

    /// <summary>Extracts one ordered volume set from caller-owned streams. Seekable streams are read from their beginning and
    /// their positions restored; nonseekable streams are consumed from their current positions. A single stream is extracted
    /// as one archive of any supported format. All streams remain open.</summary>
    /// <inheritdoc cref="Extract(string, string, ArchiveExtractionOptions?, CancellationToken)"/>
    public static ArchiveExtractionResult Extract(IReadOnlyList<Stream> volumes, string destinationDirectory,
        ArchiveExtractionOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(volumes);
        if (volumes.Count != 1) return ArchiveExtractor.Extract(volumes, destinationDirectory, options, cancellationToken);
        // A single stream keeps the volume contract: seekable from its beginning, with its position restored.
        long[] positions = ArchiveVolumes.Rewind(volumes);
        try {
            return ArchiveExtractor.Extract(volumes[0], destinationDirectory, options, cancellationToken);
        } finally { ArchiveVolumes.Restore(volumes, positions); }
    }
}
