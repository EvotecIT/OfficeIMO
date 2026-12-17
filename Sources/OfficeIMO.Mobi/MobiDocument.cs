using OfficeIMO.Core.Internal;
using OfficeIMO.Epub;

namespace OfficeIMO.Mobi;

/// <summary>An unencrypted PalmDOC, Mobipocket or Kindle Format 8 ebook, read and ready to convert to EPUB.</summary>
public sealed class MobiDocument : IDisposable {
    /// <summary>Completes the document lifetime. The in-memory model holds no open input stream.</summary>
    public void Dispose() { }

    internal const long MaxInputBytes = 64L * 1024 * 1024;

    private readonly MobiReader.Book _book;

    private MobiDocument(MobiReader.Book book) => _book = book;

    /// <summary>The original file name, used for the title when the book declares none.</summary>
    public string SourceName => _book.SourceName;

    /// <summary>Reads a book from a file.</summary>
    /// <exception cref="NotSupportedException">The book is encrypted or uses a profile outside the supported reader.</exception>
    /// <exception cref="OfficeInvalidFileException">The file is not a supported Palm database or exceeds a reader limit.</exception>
    public static MobiDocument Load(string path, MobiLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using FileStream stream = File.OpenRead(path);
        return Read(stream, options?.SourceName ?? Path.GetFileName(path), options, cancellationToken);
    }

    /// <summary>Reads a book from the current position of a stream. The stream stays open.</summary>
    /// <exception cref="NotSupportedException">The book is encrypted or uses a profile outside the supported reader.</exception>
    /// <exception cref="OfficeInvalidFileException">The stream is not a supported Palm database or exceeds a reader limit.</exception>
    public static MobiDocument Load(Stream stream, MobiLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Read(stream, options?.SourceName ?? "book.mobi", options, cancellationToken);

    /// <summary>Converts the book into a writable EPUB publication.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the source content the publication could not keep.</remarks>
    public EpubPublication ToEpub(EpubConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        EpubConversionOptions.Run(options, () => MobiReader.Project(_book, cancellationToken));

    /// <summary>Asynchronously reads a file and closes it before returning the document.</summary>
    public static async Task<MobiDocument> LoadAsync(string path, MobiLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await ReadAsync(stream, options?.SourceName ?? Path.GetFileName(path), options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads from the current position and leaves the caller's stream open.</summary>
    public static Task<MobiDocument> LoadAsync(Stream stream, MobiLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        ReadAsync(stream, options?.SourceName ?? "book.mobi", options, cancellationToken);

    private static Task<MobiDocument> ReadAsync(Stream stream, string sourceName, MobiLoadOptions? options, CancellationToken cancellationToken) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Mobi, options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
            long limit = Math.Min(MaxInputBytes, options?.MaxInputBytes ?? MaxInputBytes);
            byte[] bytes = await OfficeStreamReader.ReadForwardBytesAsync(stream, cancellationToken, limit).ConfigureAwait(false);
            return new MobiDocument(MobiReader.Parse(bytes, sourceName, cancellationToken));
        });

    private static MobiDocument Read(Stream stream, string sourceName, MobiLoadOptions? options, CancellationToken cancellationToken) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Mobi, options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            return new MobiDocument(MobiReader.Read(stream, sourceName, options?.MaxInputBytes ?? MaxInputBytes, cancellationToken));
        });
}
