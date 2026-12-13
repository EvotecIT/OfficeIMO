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
        LatexParseResult result = await LoadAsync(stream, options, encoding, cancellationToken).ConfigureAwait(false);
        result.Document.FilePath = Path.GetFullPath(path);
        return result;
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

    /// <summary>Gets the file this document was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(LatexSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, LatexSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = LatexSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("LaTeX", path, options, 1, saved => Encode(options, saved), cancellationToken);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, LatexSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = LatexSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("LaTeX", stream, options, 1, saved => Encode(options, saved), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(LatexSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, LatexSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = LatexSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("LaTeX", path, options, 1, saved => Encode(options, saved), cancellationToken).ConfigureAwait(false);
        FilePath = report.OutputPath;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, LatexSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = LatexSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("LaTeX", stream, options, 1, saved => Encode(options, saved), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(LatexSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = LatexSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options, new OfficeSaveReport("LaTeX")), options);
    }

    private byte[] Encode(LatexSaveOptions options, OfficeSaveReport saved) =>
        OfficeOutputBytes.Encode(WriteText(options), options.EffectiveEncoding, options, "LaTeX", saved);

    /// <summary>Encodes the document and reports what the writer dropped, for a conversion that returns one report.</summary>
    internal (byte[] Bytes, OfficeConversionReport Written) ToBytesWithReport(LatexSaveOptions? options) {
        options = LatexSaveOptions.Snapshot(options);
        byte[] bytes = OfficeOutputBytes.Encode(WriteText(options), options.EffectiveEncoding, options, "LaTeX", out OfficeDiagnostic? loss);
        return (OfficeOutputBytes.Check(bytes, options), new OfficeConversionReport("LaTeX", "LaTeX", diagnostics: loss == null ? null : new[] { loss }));
    }
}
