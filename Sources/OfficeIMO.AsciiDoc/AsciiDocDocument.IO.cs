using OfficeIMO.Core.Internal;

namespace OfficeIMO.AsciiDoc;

public sealed partial class AsciiDocDocument {
    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);

    /// <summary>Loads bounded text and returns recovery diagnostics with cooperative cancellation.</summary>
    public static AsciiDocParseResult Load(Stream stream, AsciiDocParseOptions? options = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        options ??= new AsciiDocParseOptions();
        AsciiDocParser.ValidateOptions(string.Empty, options);
        return Parse(OfficeTextReader.ReadAllText(stream, options.MaxInputLength, encoding, cancellationToken), options, cancellationToken);
    }

    /// <summary>Asynchronously loads an AsciiDoc file with syntax and recovery diagnostics.</summary>
    public static async Task<AsciiDocParseResult> LoadAsync(
        string path,
        AsciiDocParseOptions? options = null,
        Encoding? encoding = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true);
        return await LoadAsync(stream, options, encoding, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously loads an AsciiDoc stream with syntax and recovery diagnostics.</summary>
    public static async Task<AsciiDocParseResult> LoadAsync(
        Stream stream,
        AsciiDocParseOptions? options = null,
        Encoding? encoding = null,
        CancellationToken cancellationToken = default) {
        options ??= new AsciiDocParseOptions();
        AsciiDocParser.ValidateOptions(string.Empty, options);
        string text = await OfficeTextReader.ReadAllTextAsync(stream, options.MaxInputLength, encoding, cancellationToken).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        return Parse(text, options, cancellationToken);
    }

    /// <summary>Encodes the current document text.</summary>
    public byte[] ToBytes(AsciiDocWriterOptions? options = null, Encoding? encoding = null) =>
        (encoding ?? Utf8WithoutBom).GetBytes(ToAsciiDoc(options));

    /// <summary>Saves the current document text to a file.</summary>
    public void Save(string path, AsciiDocWriterOptions? options = null, Encoding? encoding = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        byte[] bytes = ToBytes(options, encoding);
        OfficeFileCommit.WriteAtomically(path, stream => stream.Write(bytes, 0, bytes.Length));
    }

    /// <summary>Writes the current document text to a caller-owned stream.</summary>
    public void Save(Stream stream, AsciiDocWriterOptions? options = null, Encoding? encoding = null) {
        OfficeStreamWriter.WriteAllBytes(stream, ToBytes(options, encoding));
    }

    /// <summary>Asynchronously saves the current document text to a file.</summary>
    public async Task SaveAsync(
        string path,
        AsciiDocWriterOptions? options = null,
        Encoding? encoding = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        byte[] bytes = ToBytes(options, encoding);
        await OfficeFileCommit.WriteAtomicallyAsync(path,
            (stream, token) => stream.WriteAsync(bytes, 0, bytes.Length, token),
            cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the current document text to a caller-owned stream.</summary>
    public Task SaveAsync(
        Stream stream,
        AsciiDocWriterOptions? options = null,
        Encoding? encoding = null,
        CancellationToken cancellationToken = default) =>
        OfficeStreamWriter.WriteAllBytesAsync(stream, ToBytes(options, encoding), cancellationToken);
}
