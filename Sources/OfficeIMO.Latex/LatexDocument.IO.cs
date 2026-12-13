using OfficeIMO.Core.Internal;

namespace OfficeIMO.Latex;

public sealed partial class LatexDocument {
    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);

    /// <summary>Loads a caller-owned stream with byte and character limits and cooperative cancellation.</summary>
    public static LatexParseResult Load(Stream stream, LatexParseOptions? options = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        options = (options ?? new LatexParseOptions()).Clone();
        cancellationToken.ThrowIfCancellationRequested();
        LatexTokenizer.Validate(string.Empty, options);
        byte[] bytes = OfficeStreamReader.ReadAllBytes(stream, cancellationToken, options.MaxInputBytes);
        cancellationToken.ThrowIfCancellationRequested();
        return Parse(Decode(bytes, encoding, options), options, cancellationToken);
    }

    /// <summary>Asynchronously loads a LaTeX file with syntax and recovery diagnostics.</summary>
    public static async Task<LatexParseResult> LoadAsync(
        string path,
        LatexParseOptions? options = null,
        Encoding? encoding = null,
        CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true);
        return await LoadAsync(stream, options, encoding, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously loads a LaTeX stream with syntax and recovery diagnostics.</summary>
    public static async Task<LatexParseResult> LoadAsync(
        Stream stream,
        LatexParseOptions? options = null,
        Encoding? encoding = null,
        CancellationToken cancellationToken = default) {
        options = (options ?? new LatexParseOptions()).Clone();
        cancellationToken.ThrowIfCancellationRequested();
        LatexTokenizer.Validate(string.Empty, options);
        byte[] bytes = await OfficeStreamReader.ReadAllBytesAsync(
            stream,
            cancellationToken,
            options.MaxInputBytes).ConfigureAwait(false);
        cancellationToken.ThrowIfCancellationRequested();
        string source = Decode(bytes, encoding, options);
        return Parse(source, options, cancellationToken);
    }

    private static string Decode(byte[] bytes, Encoding? requestedEncoding, LatexParseOptions options) {
        int offset;
        Encoding encoding;
        if (requestedEncoding == null) {
            encoding = DetectBomEncoding(bytes, out offset) ?? Utf8WithoutBom;
        } else {
            encoding = requestedEncoding;
            byte[] preamble = encoding.GetPreamble();
            offset = StartsWith(bytes, preamble)
                ? preamble.Length
                : encoding.CodePage == Encoding.UTF8.CodePage && StartsWith(bytes, new byte[] { 0xEF, 0xBB, 0xBF })
                    ? 3
                    : 0;
        }
        int count = bytes.Length - offset;
        int characterCount = encoding.GetCharCount(bytes, offset, count);
        if (options.MaxInputLength.HasValue && characterCount > options.MaxInputLength.Value) {
            throw new InvalidDataException(
                $"Decoded LaTeX source exceeds MaxInputLength ({options.MaxInputLength.Value} characters).");
        }
        return encoding.GetString(bytes, offset, count);
    }

    private static Encoding? DetectBomEncoding(byte[] bytes, out int offset) {
        if (StartsWith(bytes, new byte[] { 0x00, 0x00, 0xFE, 0xFF })) {
            offset = 4;
            return new UTF32Encoding(bigEndian: true, byteOrderMark: true);
        }
        if (StartsWith(bytes, new byte[] { 0xFF, 0xFE, 0x00, 0x00 })) {
            offset = 4;
            return new UTF32Encoding(bigEndian: false, byteOrderMark: true);
        }
        if (StartsWith(bytes, new byte[] { 0xEF, 0xBB, 0xBF })) {
            offset = 3;
            return Utf8WithoutBom;
        }
        if (StartsWith(bytes, new byte[] { 0xFE, 0xFF })) {
            offset = 2;
            return Encoding.BigEndianUnicode;
        }
        if (StartsWith(bytes, new byte[] { 0xFF, 0xFE })) {
            offset = 2;
            return Encoding.Unicode;
        }
        offset = 0;
        return null;
    }

    private static bool StartsWith(byte[] source, byte[] prefix) {
        if (prefix.Length == 0 || prefix.Length > source.Length) return false;
        for (int index = 0; index < prefix.Length; index++) {
            if (source[index] != prefix[index]) return false;
        }
        return true;
    }

    /// <summary>Encodes the current document text.</summary>
    public byte[] ToBytes(LatexWriterOptions? options = null) {
        options = LatexWriterOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options), options);
    }

    /// <summary>Saves the current document text to a file.</summary>
    public void Save(string path, LatexWriterOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options = LatexWriterOptions.Snapshot(options);
        OfficeOutputBytes.ToPath(path, Encode(options), options);
    }

    /// <summary>Writes the current document text to a caller-owned stream.</summary>
    public void Save(Stream stream, LatexWriterOptions? options = null) {
        options = LatexWriterOptions.Snapshot(options);
        OfficeOutputBytes.ToStream(stream, Encode(options), options);
    }

    /// <summary>Asynchronously saves the current document text to a file.</summary>
    public async Task SaveAsync(string path, LatexWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        options = LatexWriterOptions.Snapshot(options);
        await OfficeOutputBytes.ToPathAsync(path, Encode(options), options, cancellationToken).ConfigureAwait(false);
    }

    /// <summary>Asynchronously writes the current document text to a caller-owned stream.</summary>
    public Task SaveAsync(Stream stream, LatexWriterOptions? options = null, CancellationToken cancellationToken = default) {
        options = LatexWriterOptions.Snapshot(options);
        return OfficeOutputBytes.ToStreamAsync(stream, Encode(options), options, cancellationToken);
    }

    private byte[] Encode(LatexWriterOptions options) => OfficeOutputBytes.Encode(ToLatex(options), options.EffectiveEncoding, options, "LaTeX");

    /// <summary>Encodes the document and reports what the writer dropped, for a conversion that returns one report.</summary>
    internal (byte[] Bytes, OfficeConversionReport Written) ToBytesWithReport(LatexWriterOptions? options) {
        options = LatexWriterOptions.Snapshot(options);
        byte[] bytes = OfficeOutputBytes.Encode(ToLatex(options), options.EffectiveEncoding, options, "LaTeX", out OfficeDiagnostic? loss);
        return (OfficeOutputBytes.Check(bytes, options), new OfficeConversionReport("LaTeX", "LaTeX", diagnostics: loss == null ? null : new[] { loss }));
    }
}
