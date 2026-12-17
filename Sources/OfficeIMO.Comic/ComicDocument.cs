using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Comic;

/// <summary>A CBZ, CBT, CB7 or CBR comic read as ordered raster pages with optional ComicInfo metadata, ready to convert to EPUB.</summary>
/// <remarks>Archives are read up to 128 MiB of compressed input or a lower <see cref="ComicLoadOptions.MaxInputBytes"/> limit.</remarks>
public sealed class ComicDocument : IDisposable {
    internal const long MaxInputBytes = 128L * 1024 * 1024;

    private readonly ComicReader.Book _book;

    private ComicDocument(ComicReader.Book book) => _book = book;

    /// <summary>The original file name, used for the title when ComicInfo declares none.</summary>
    public string SourceName => _book.SourceName;

    /// <summary>The container that was read: <c>CBZ</c>, <c>CBT</c>, <c>CB7</c> or <c>CBR</c>.</summary>
    public string Format => _book.Format;

    /// <summary>The number of page images in reading order.</summary>
    public int PageCount => _book.Pages.Length;

    /// <summary>Reads a comic archive from a file.</summary>
    /// <exception cref="OfficePasswordException">The comic is encrypted and the password is missing or wrong.</exception>
    /// <exception cref="OfficeInvalidFileException">The file is not a supported comic archive or exceeds a reader limit.</exception>
    public static ComicDocument Load(string path, ComicLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using FileStream stream = File.OpenRead(path);
        return Read(stream, options?.SourceName ?? Path.GetFileName(path), options, cancellationToken);
    }

    /// <summary>Reads a comic archive from the current position of a stream. The stream stays open.</summary>
    /// <exception cref="OfficePasswordException">The comic is encrypted and the password is missing or wrong.</exception>
    /// <exception cref="OfficeInvalidFileException">The stream is not a supported comic archive or exceeds a reader limit.</exception>
    public static ComicDocument Load(Stream stream, ComicLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Read(stream, options?.SourceName ?? "comic.cbz", options, cancellationToken);

    /// <summary>Reads a complete, explicitly ordered RAR5 comic volume set. The streams stay open and seekable volume positions
    /// are restored.</summary>
    /// <exception cref="OfficeInvalidFileException">The volumes are not a complete supported RAR5 comic or exceed a reader limit.</exception>
    public static ComicDocument LoadRar5Volumes(IReadOnlyList<Stream> volumes, ComicLoadOptions? options = null,
        CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Comic, options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(volumes);
            return new ComicDocument(ComicReader.ReadRar5Volumes(volumes, options?.SourceName ?? "comic.cbr",
                options?.MaxInputBytes ?? MaxInputBytes, cancellationToken));
        });

    /// <summary>Converts the comic into a writable fixed-layout EPUB publication, one page per image.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the pages and metadata the publication could not keep.</remarks>
    public EpubPublication ToEpub(EpubConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        EpubConversionOptions.Run(options, () => ComicReader.Project(_book, cancellationToken));

    /// <summary>Writes the comic as a stored CBZ with its page paths, original page bytes and ComicInfo metadata.</summary>
    /// <returns>The report, which lists files that were not carried over.</returns>
    /// <exception cref="OfficeConversionException">A reported omission is refused by <see cref="OfficeOutputOptions.LossPolicy"/>.</exception>
    public OfficeConversionReport SaveAsCbz(string path, ComicCbzExportOptions? options = null, CancellationToken cancellationToken = default) {
        ComicCbzExportOptions effective = ComicCbzExportOptions.Snapshot(options);
        byte[] bytes = ComicWriter.WriteCbz(_book, effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, path, bytes, effective, cancellationToken);
    }

    /// <summary>Writes the comic as a stored CBZ to a caller-owned stream, which stays open.</summary>
    /// <inheritdoc cref="SaveAsCbz(string, ComicCbzExportOptions?, CancellationToken)"/>
    public OfficeConversionReport SaveAsCbz(Stream stream, ComicCbzExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ComicCbzExportOptions effective = ComicCbzExportOptions.Snapshot(options);
        byte[] bytes = ComicWriter.WriteCbz(_book, effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.Save(report, stream, bytes, effective, cancellationToken);
    }

    /// <inheritdoc cref="SaveAsCbz(string, ComicCbzExportOptions?, CancellationToken)"/>
    public Task<OfficeConversionReport> SaveAsCbzAsync(string path, ComicCbzExportOptions? options = null, CancellationToken cancellationToken = default) {
        ComicCbzExportOptions effective = ComicCbzExportOptions.Snapshot(options);
        byte[] bytes = ComicWriter.WriteCbz(_book, effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveAsync(report, path, bytes, effective, cancellationToken);
    }

    /// <inheritdoc cref="SaveAsCbz(Stream, ComicCbzExportOptions?, CancellationToken)"/>
    public Task<OfficeConversionReport> SaveAsCbzAsync(Stream stream, ComicCbzExportOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        ComicCbzExportOptions effective = ComicCbzExportOptions.Snapshot(options);
        byte[] bytes = ComicWriter.WriteCbz(_book, effective, out OfficeConversionReport report, cancellationToken);
        return OfficeConversionOutput.SaveAsync(report, stream, bytes, effective, cancellationToken);
    }

    /// <summary>Releases the document. A loaded comic holds no external resources, so this does nothing.</summary>
    public void Dispose() {
    }

    /// <summary>Asynchronously reads a file and closes it before returning the document.</summary>
    public static async Task<ComicDocument> LoadAsync(string path, ComicLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await ReadAsync(stream, options?.SourceName ?? Path.GetFileName(path), options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads from the current position and leaves the caller's stream open.</summary>
    public static Task<ComicDocument> LoadAsync(Stream stream, ComicLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        ReadAsync(stream, options?.SourceName ?? "comic.cbz", options, cancellationToken);

    private static Task<ComicDocument> ReadAsync(Stream stream, string sourceName, ComicLoadOptions? options, CancellationToken cancellationToken) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Comic, options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
            long limit = Math.Min(MaxInputBytes, options?.MaxInputBytes ?? MaxInputBytes);
            string? password = options?.Password;
            byte[] bytes = await OfficeStreamReader.ReadForwardBytesAsync(stream, cancellationToken, limit).ConfigureAwait(false);
            using var input = new MemoryStream(bytes, writable: false);
            return new ComicDocument(ComicReader.Read(input, sourceName, limit, password, cancellationToken));
        });

    private static ComicDocument Read(Stream stream, string sourceName, ComicLoadOptions? options, CancellationToken cancellationToken) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Comic, options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            return new ComicDocument(ComicReader.Read(stream, sourceName, options?.MaxInputBytes ?? MaxInputBytes, options?.Password,
                cancellationToken));
        });
}
