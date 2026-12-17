using OfficeIMO.Core.Internal;
using System.Xml.Linq;
using OfficeIMO.Epub;

namespace OfficeIMO.Fb2;

/// <summary>A FictionBook 2 document or single-book FB2.ZIP archive, read and ready to convert to EPUB.</summary>
public sealed class Fb2Document : IDisposable {
    /// <summary>Completes the document lifetime. The in-memory model holds no open input stream.</summary>
    public void Dispose() { }

    internal const long MaxInputBytes = 32L * 1024 * 1024;

    private readonly XElement _root;

    private Fb2Document(XElement root, string sourceName) {
        _root = root;
        SourceName = sourceName;
    }

    /// <summary>The original file name, used for the title when the book declares none.</summary>
    public string SourceName { get; }

    /// <summary>Reads a book from a file.</summary>
    /// <exception cref="OfficeInvalidFileException">The file is not a FictionBook 2 document or exceeds a reader limit.</exception>
    public static Fb2Document Load(string path, Fb2LoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using FileStream stream = File.OpenRead(path);
        return Read(stream, options?.SourceName ?? Path.GetFileName(path), options, cancellationToken);
    }

    /// <summary>Reads a book from the current position of a stream. The stream stays open.</summary>
    /// <exception cref="OfficeInvalidFileException">The stream is not a FictionBook 2 document or exceeds a reader limit.</exception>
    public static Fb2Document Load(Stream stream, Fb2LoadOptions? options = null, CancellationToken cancellationToken = default) =>
        Read(stream, options?.SourceName ?? "book.fb2", options, cancellationToken);

    /// <summary>Converts the book into a writable EPUB publication.</summary>
    /// <remarks><see cref="OfficeOutputOptions.OnReport"/> receives the source content the publication could not keep.</remarks>
    public EpubPublication ToEpub(EpubConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        EpubConversionOptions.Run(options, () => Fb2Reader.Project(_root, SourceName, cancellationToken));

    /// <summary>Asynchronously reads a file and closes it before returning the document.</summary>
    public static async Task<Fb2Document> LoadAsync(string path, Fb2LoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
        return await ReadAsync(stream, options?.SourceName ?? Path.GetFileName(path), options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously reads from the current position and leaves the caller's stream open.</summary>
    public static Task<Fb2Document> LoadAsync(Stream stream, Fb2LoadOptions? options = null, CancellationToken cancellationToken = default) =>
        ReadAsync(stream, options?.SourceName ?? "book.fb2", options, cancellationToken);

    private static Task<Fb2Document> ReadAsync(Stream stream, string sourceName, Fb2LoadOptions? options, CancellationToken cancellationToken) =>
        OfficeReportDelivery.LoadDocumentAsync(OfficeLimitOwners.Fb2, options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(sourceName);
            long limit = Math.Min(MaxInputBytes, options?.MaxInputBytes ?? MaxInputBytes);
            byte[] bytes = await OfficeStreamReader.ReadForwardBytesAsync(stream, cancellationToken, limit).ConfigureAwait(false);
            if (!sourceName.EndsWith(".fb2.zip", StringComparison.OrdinalIgnoreCase))
                return new Fb2Document(Fb2Reader.Parse(bytes, cancellationToken), sourceName);
            using var input = new MemoryStream(bytes, writable: false);
            return new Fb2Document(Fb2Reader.ReadRoot(input, sourceName, limit, cancellationToken), sourceName);
        });

    private static Fb2Document Read(Stream stream, string sourceName, Fb2LoadOptions? options, CancellationToken cancellationToken) =>
        OfficeReportDelivery.LoadDocument(OfficeLimitOwners.Fb2, options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            long maxInputBytes = options?.MaxInputBytes ?? MaxInputBytes;
            return new Fb2Document(Fb2Reader.ReadRoot(stream, sourceName, maxInputBytes, cancellationToken), sourceName);
        });
}
