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
    public byte[] ToBytes(AsciiDocWriterOptions? options = null) {
        options = AsciiDocWriterOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options), options);
    }

    /// <summary>Saves the current document text to a file.</summary>
    public void Save(string path, AsciiDocWriterOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options = AsciiDocWriterOptions.Snapshot(options);
        OfficeOutputBytes.ToPath(path, Encode(options), options, requireAtomicReplacement: true);
    }

    /// <summary>Writes the current document text to a caller-owned stream.</summary>
    public void Save(Stream stream, AsciiDocWriterOptions? options = null) {
        options = AsciiDocWriterOptions.Snapshot(options);
        OfficeOutputBytes.ToStream(stream, Encode(options), options);
    }

    /// <summary>Asynchronously saves the current document text to a file.</summary>
    public async Task SaveAsync(string path, AsciiDocWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        options = AsciiDocWriterOptions.Snapshot(options);
        await OfficeOutputBytes.ToPathAsync(path, Encode(options), options, cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the current document text to a caller-owned stream.</summary>
    public Task SaveAsync(Stream stream, AsciiDocWriterOptions? options = null, CancellationToken cancellationToken = default) {
        options = AsciiDocWriterOptions.Snapshot(options);
        return OfficeOutputBytes.ToStreamAsync(stream, Encode(options), options, cancellationToken);
    }

    private byte[] Encode(AsciiDocWriterOptions options) => OfficeOutputBytes.Encode(ToAsciiDoc(options), options.EffectiveEncoding, options, "AsciiDoc");

    /// <summary>Encodes the document and reports what the writer dropped, for a conversion that returns one report.</summary>
    internal (byte[] Bytes, OfficeConversionReport Written) ToBytesWithReport(AsciiDocWriterOptions? options) {
        options = AsciiDocWriterOptions.Snapshot(options);
        byte[] bytes = OfficeOutputBytes.Encode(ToAsciiDoc(options), options.EffectiveEncoding, options, "AsciiDoc", out OfficeDiagnostic? loss);
        return (OfficeOutputBytes.Check(bytes, options), new OfficeConversionReport("AsciiDoc", "AsciiDoc", diagnostics: loss == null ? null : new[] { loss }));
    }
}
