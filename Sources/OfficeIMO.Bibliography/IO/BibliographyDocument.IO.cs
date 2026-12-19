using OfficeIMO.Core.Internal;

namespace OfficeIMO.Bibliography;

public sealed partial class BibliographyDocument {
    /// <summary>Loads bibliography data from a path in <see cref="BibliographyLoadOptions.Format"/>, or the format detected from the extension and content.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Format, encoding, parser limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static BibliographyDocument Load(string path, BibliographyLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            byte[] bytes = ReadAllBytes(stream, Validated(options).MaxInputBytes, cancellationToken);
            return At(path, Decode(bytes, PathFormat(path, options), options, cancellationToken));
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    /// <summary>Loads bibliography data from a stream in <see cref="BibliographyLoadOptions.Format"/>, or the format detected from the content.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Format, encoding, parser limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static BibliographyDocument Load(Stream stream, BibliographyLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Load(options?.OnReport, () => {
            ArgumentNullException.ThrowIfNull(stream);
            byte[] bytes = ReadAllBytes(stream, Validated(options).MaxInputBytes, cancellationToken);
            return Decode(bytes, options?.Format, options, cancellationToken);
        }, (document, elapsed) => CreateReadReport(document, "Bibliography", elapsed), static _ => { });

    /// <summary>Asynchronously loads bibliography data from a path in <see cref="BibliographyLoadOptions.Format"/>, or the format detected from the extension and content.</summary>
    /// <param name="path">Source path.</param>
    /// <param name="options">Format, encoding, parser limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<BibliographyDocument> LoadAsync(string path, BibliographyLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, async () => {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, true);
            byte[] bytes = await ReadAllBytesAsync(stream, Validated(options).MaxInputBytes, cancellationToken).ConfigureAwait(false);
            return At(path, Decode(bytes, PathFormat(path, options), options, cancellationToken));
        }, (document, elapsed) => CreateReadReport(document, document.FilePath!, elapsed), static _ => { });

    /// <summary>Asynchronously loads bibliography data from a stream in <see cref="BibliographyLoadOptions.Format"/>, or the format detected from the content.</summary>
    /// <param name="stream">Readable source stream.</param>
    /// <param name="options">Format, encoding, parser limits and report callback, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static Task<BibliographyDocument> LoadAsync(Stream stream, BibliographyLoadOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.LoadAsync(options?.OnReport, async () => {
            ArgumentNullException.ThrowIfNull(stream);
            byte[] bytes = await ReadAllBytesAsync(stream, Validated(options).MaxInputBytes, cancellationToken).ConfigureAwait(false);
            return Decode(bytes, options?.Format, options, cancellationToken);
        }, (document, elapsed) => CreateReadReport(document, "Bibliography", elapsed), static _ => { });

    private static BibliographyLoadOptions Validated(BibliographyLoadOptions? options) {
        options ??= new BibliographyLoadOptions();
        options.Validate();
        return options;
    }

    private static BibliographyFormat? PathFormat(string path, BibliographyLoadOptions? options) =>
        options?.Format ?? (BibliographyFormatDetector.TryDetectPath(path, out BibliographyFormat detected) ? detected : null);

    private static BibliographyDocument Decode(byte[] bytes, BibliographyFormat? format, BibliographyLoadOptions? options, CancellationToken cancellationToken) {
        options = Validated(options);
        Encoding actualEncoding = options.Encoding ?? BibliographyEncoding.Detect(bytes, cancellationToken);
        string text = BibliographyEncoding.DecodeBounded(bytes, actualEncoding, options.MaxInputCharacters, cancellationToken);
        return BibliographyReader.Parse(text, format ?? BibliographyFormatDetector.Detect(text, options, cancellationToken), options, bytes, cancellationToken);
    }

    /// <summary>Gets the file this bibliography was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; private set; }
    private BibliographyFormat? _savedFormat;

    private BibliographySaveOptions OptionsForPath(string path, BibliographySaveOptions? options) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeDestinationFormat.RequireExtension(path, "bibliography", new[] { ".bib", ".ris", ".nbib", ".medline", ".json", ".xml", ".txt" }, FilePath);
        var settings = BibliographySaveOptions.Snapshot(options);
        bool associated = FilePath != null && OfficeIMO.Internal.OfficePathIdentity.AreEquivalent(path, FilePath);
        var current = associated ? _savedFormat ?? SourceFormat : SourceFormat;
        if (BibliographyFormatDetector.TryDetectPath(path, out var detected)) {
            bool Matches(BibliographyFormat format) =>
                detected == format || (detected == BibliographyFormat.BibLatex && format == BibliographyFormat.BibTex);
            if (settings.Format is { } requested && !Matches(requested) && !(associated && requested == current))
                throw new NotSupportedException($"Cannot save {requested} to a '{Path.GetExtension(path)}' destination.");
            if (!associated && !Matches(current)) current = detected;
        }
        settings.Format ??= current;
        return settings;
    }

    /// <summary>Saves the bibliography back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>Values that were approximated or omitted.</returns>
    public BibliographyConversionReport Save(BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        Save(FilePath ?? throw new InvalidOperationException("The bibliography has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Saves the bibliography to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>Values that were approximated or omitted.</returns>
    public BibliographyConversionReport Save(string path, BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = OptionsForPath(path, options);
        BibliographyWriteResult written = Write(options, cancellationToken);
        byte[] bytes = written.Bytes;
        BibliographyConversionReport report = written.Report;
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken, requireAtomicReplacement: true);
        FilePath = Path.GetFullPath(path);
        _savedFormat = written.Format;
        return (BibliographyConversionReport)report.WithOutputPath(FilePath);
    }

    /// <summary>Saves the bibliography to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>Values that were approximated or omitted.</returns>
    public BibliographyConversionReport Save(Stream stream, BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = BibliographySaveOptions.Snapshot(options);
        BibliographyWriteResult written = Write(options, cancellationToken);
        byte[] bytes = written.Bytes;
        BibliographyConversionReport report = written.Report;
        OfficeOutputBytes.ToStream(stream, bytes, options, cancellationToken);
        return report;
    }

    /// <summary>Asynchronously saves the bibliography back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>Values that were approximated or omitted.</returns>
    public Task<BibliographyConversionReport> SaveAsync(BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) =>
        SaveAsync(FilePath ?? throw new InvalidOperationException("The bibliography has no associated file. Pass a path or a stream."), options, cancellationToken);

    /// <summary>Asynchronously saves the bibliography to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>Values that were approximated or omitted.</returns>
    public async Task<BibliographyConversionReport> SaveAsync(string path, BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        options = OptionsForPath(path, options);
        BibliographyWriteResult written = Write(options, cancellationToken);
        byte[] bytes = written.Bytes;
        BibliographyConversionReport report = written.Report;
        await OfficeOutputBytes.ToPathAsync(path, bytes, options, cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
        _savedFormat = written.Format;
        return (BibliographyConversionReport)report.WithOutputPath(FilePath);
    }

    /// <summary>Asynchronously saves the bibliography to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>Values that were approximated or omitted.</returns>
    public async Task<BibliographyConversionReport> SaveAsync(Stream stream, BibliographySaveOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = BibliographySaveOptions.Snapshot(options);
        BibliographyWriteResult written = Write(options, cancellationToken);
        byte[] bytes = written.Bytes;
        BibliographyConversionReport report = written.Report;
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeOutputBytes.ToStreamAsync(stream, bytes, options, cancellationToken).ConfigureAwait(false);
        return report;
    }

    private static BibliographyDocument At(string path, BibliographyDocument document) {
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    internal const string LimitOwner = "bibliography";

    private static byte[] ReadAllBytes(Stream stream, long maximum, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            return OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, maximum);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw new OfficeLimitExceededException(LimitOwner, nameof(BibliographyLoadOptions.MaxInputBytes), maximum,
                message: $"Bibliography input exceeds the configured {maximum} byte limit.", innerException: exception);
        }
    }

    private static async Task<byte[]> ReadAllBytesAsync(Stream stream, long maximum, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            return await OfficeStreamReader.ReadRemainingBytesAsync(stream, cancellationToken, maximum).ConfigureAwait(false);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw new OfficeLimitExceededException(LimitOwner, nameof(BibliographyLoadOptions.MaxInputBytes), maximum,
                message: $"Bibliography input exceeds the configured {maximum} byte limit.", innerException: exception);
        }
    }

}
