using OfficeIMO.Core.Internal;

namespace OfficeIMO.AsciiDoc;

public sealed partial class AsciiDocDocument {
    private System.IO.Stream? _destinationStream;

    private static readonly Encoding Utf8WithoutBom = new UTF8Encoding(false);

    /// <summary>Loads AsciiDoc from a caller-owned stream with bounded text and cooperative cancellation. Recovery diagnostics are on <see cref="Diagnostics"/>.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Parser settings, limits and encoding, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static AsciiDocDocument Load(Stream stream, AsciiDocLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => LoadCore(stream, options, cancellationToken),
            (document, elapsed) => CreateReadReport(document, "AsciiDoc", elapsed), static _ => { });

    // Text that fits MaxInputCharacters never needs more than four bytes per character plus a byte order mark, so the
    // character limit also stops reading an oversized stream early.
    private static long CharacterByteBound(AsciiDocLoadOptions options) =>
        options.MaxInputCharacters is int characters ? 4L * characters + 4L : long.MaxValue;

    private static bool CharacterLimitIsTighter(AsciiDocLoadOptions options) => CharacterByteBound(options) < options.MaxInputBytes;

    private static long ReadLimit(AsciiDocLoadOptions options) => Math.Min(options.MaxInputBytes, CharacterByteBound(options));

    private const string LimitOwner = "asciidoc";

    /// <summary>Reports an input, parsing or processing limit of this format.</summary>
    internal static OfficeLimitExceededException Limit(string name, long? value, string? message = null) =>
        new(LimitOwner, name, value, message: message ?? "AsciiDoc source exceeds " + name + ".");

    private static OfficeLimitExceededException CharacterLimitExceeded(AsciiDocLoadOptions options) =>
        Limit(nameof(AsciiDocLoadOptions.MaxInputCharacters), options.MaxInputCharacters,
            "Text input exceeds the configured " + options.MaxInputCharacters + " character limit.");

    // The byte limit already holds here, so only the character limit can fail.
    private static string DecodeText(Stream source, AsciiDocLoadOptions options, CancellationToken cancellationToken) {
        try {
            return OfficeTextReader.ReadAllText(source, options.MaxInputCharacters, options.Encoding, cancellationToken);
        } catch (OfficeLimitExceededException) {
            throw CharacterLimitExceeded(options);
        }
    }

    private static AsciiDocDocument LoadCore(Stream stream, AsciiDocLoadOptions? options, CancellationToken cancellationToken) {
        options = (options ?? new AsciiDocLoadOptions()).Copy();
        options.OnReport = null;
        AsciiDocParser.ValidateOptions(string.Empty, options);
        byte[] bytes;
        try {
            bytes = OfficeInvalidFile.ReadLimited(LimitOwner, () => OfficeStreamReader.ReadAllBytes(stream, cancellationToken, ReadLimit(options)));
        } catch (OfficeLimitExceededException) when (CharacterLimitIsTighter(options)) {
            throw CharacterLimitExceeded(options);
        }
        using var source = new MemoryStream(bytes, writable: false);
        return AsciiDocParser.Parse(DecodeText(source, options, cancellationToken), options, cancellationToken);
    }

    /// <summary>Asynchronously loads an AsciiDoc file with syntax and recovery diagnostics.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Parser settings, limits and encoding, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<AsciiDocDocument> LoadAsync(string path, AsciiDocLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            cancellationToken.ThrowIfCancellationRequested();
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, true);
            AsciiDocDocument document = await LoadCoreAsync(stream, options, cancellationToken).ConfigureAwait(false);
            document.FilePath = Path.GetFullPath(path);
            return document;
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    /// <summary>Asynchronously loads an AsciiDoc stream with syntax and recovery diagnostics.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Parser settings, limits and encoding, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<AsciiDocDocument> LoadAsync(Stream stream, AsciiDocLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, () => LoadCoreAsync(stream, options, cancellationToken),
            (document, elapsed) => CreateReadReport(document, "AsciiDoc", elapsed), static _ => { });

    private static async Task<AsciiDocDocument> LoadCoreAsync(Stream stream, AsciiDocLoadOptions? options, CancellationToken cancellationToken) {
        options = (options ?? new AsciiDocLoadOptions()).Copy();
        options.OnReport = null;
        AsciiDocParser.ValidateOptions(string.Empty, options);
        byte[] bytes;
        try {
            bytes = await OfficeInvalidFile.ReadLimitedAsync(LimitOwner, () => OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, ReadLimit(options))).ConfigureAwait(false);
        } catch (OfficeLimitExceededException) when (CharacterLimitIsTighter(options)) {
            throw CharacterLimitExceeded(options);
        }
        using var source = new MemoryStream(bytes, writable: false);
        string text = DecodeText(source, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        return AsciiDocParser.Parse(text, options, cancellationToken);
    }

    /// <summary>Gets the file this document was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; internal set; }

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(string path, AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = AsciiDocSaveOptions.Snapshot(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath("AsciiDoc", path, options, Blocks.Count, saved => Encode(options, saved), cancellationToken, requireAtomicReplacement: true);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public OfficeConversionReport Save(Stream stream, AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = AsciiDocSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStream("AsciiDoc", stream, options, Blocks.Count, saved => Encode(options, saved), cancellationToken);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(FilePath ?? throw new InvalidOperationException("The document has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = AsciiDocSaveOptions.Snapshot(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync("AsciiDoc", path, options, Blocks.Count, saved => Encode(options, saved), cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = report.OutputPath;
        _destinationStream = null;
        return report;
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what could not be kept.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = AsciiDocSaveOptions.Snapshot(options);
        return OfficeOutputBytes.SaveToStreamAsync("AsciiDoc", stream, options, Blocks.Count, saved => Encode(options, saved), cancellationToken);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(AsciiDocSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        options = AsciiDocSaveOptions.Snapshot(options);
        return OfficeOutputBytes.Check(Encode(options, new OfficeSaveReport("AsciiDoc")), options);
    }

    private byte[] Encode(AsciiDocSaveOptions options, OfficeSaveReport saved) =>
        OfficeOutputBytes.Encode(WriteText(options), options.EffectiveEncoding, options, "AsciiDoc", saved);

    /// <summary>Encodes the document and reports what the writer dropped, for a conversion that returns one report.</summary>
    internal (byte[] Bytes, OfficeConversionReport Written) ToBytesWithReport(AsciiDocSaveOptions? options) {
        options = AsciiDocSaveOptions.Snapshot(options);
        byte[] bytes = OfficeOutputBytes.Encode(WriteText(options), options.EffectiveEncoding, options, "AsciiDoc", out OfficeDiagnostic? loss);
        return (OfficeOutputBytes.Check(bytes, options), new OfficeConversionReport("AsciiDoc", "AsciiDoc", diagnostics: loss == null ? null : new[] { loss }));
    }
}
