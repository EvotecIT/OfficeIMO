using OfficeIMO.Core.Internal;

namespace OfficeIMO.Bibliography;

public sealed partial class BibliographyDocument {
    /// <summary>Loads bibliography data from a path, detecting format by extension and content when needed.</summary>
    public static BibliographyReadResult Load(string path, BibliographyFormat? format = null, BibliographyLoadOptions? options = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
        if (format.HasValue) return At(path, Load(stream, format.Value, options, encoding, cancellationToken));
        if (BibliographyFormatDetector.TryDetectPath(path, out BibliographyFormat detected)) return At(path, Load(stream, detected, options, encoding, cancellationToken));
        return At(path, LoadDetected(stream, options, encoding, cancellationToken));
    }

    /// <summary>Loads bibliography data from a stream.</summary>
    public static BibliographyReadResult Load(Stream stream, BibliographyFormat format, BibliographyLoadOptions? options = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        options ??= new BibliographyLoadOptions();
        options.Validate();
        byte[] bytes = ReadAllBytes(stream, options.MaxInputBytes, cancellationToken);
        Encoding actualEncoding = encoding ?? BibliographyEncoding.Detect(bytes, cancellationToken);
        string text = BibliographyEncoding.DecodeBounded(bytes, actualEncoding, options.MaxInputCharacters, cancellationToken);
        return BibliographyReader.Parse(text, format, options, bytes, cancellationToken);
    }

    /// <summary>Loads bibliography data from a path asynchronously.</summary>
    public static async Task<BibliographyReadResult> LoadAsync(string path, BibliographyFormat? format = null, BibliographyLoadOptions? options = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, true);
        if (format.HasValue) return At(path, await LoadAsync(stream, format.Value, options, encoding, cancellationToken).ConfigureAwait(false));
        if (BibliographyFormatDetector.TryDetectPath(path, out BibliographyFormat detected)) return At(path, await LoadAsync(stream, detected, options, encoding, cancellationToken).ConfigureAwait(false));
        return At(path, await LoadDetectedAsync(stream, options, encoding, cancellationToken).ConfigureAwait(false));
    }

    /// <summary>Loads bibliography data from a stream asynchronously.</summary>
    public static async Task<BibliographyReadResult> LoadAsync(Stream stream, BibliographyFormat format, BibliographyLoadOptions? options = null, Encoding? encoding = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        options ??= new BibliographyLoadOptions();
        options.Validate();
        byte[] bytes = await ReadAllBytesAsync(stream, options.MaxInputBytes, cancellationToken).ConfigureAwait(false);
        Encoding actualEncoding = encoding ?? BibliographyEncoding.Detect(bytes, cancellationToken);
        string text = BibliographyEncoding.DecodeBounded(bytes, actualEncoding, options.MaxInputCharacters, cancellationToken);
        return BibliographyReader.Parse(text, format, options, bytes, cancellationToken);
    }

    /// <summary>Gets the file this bibliography was loaded from or last saved to, or null.</summary>
    public string? FilePath { get; private set; }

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
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "bibliography", new[] { ".bib", ".ris", ".nbib", ".medline", ".json", ".xml", ".txt" }, FilePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        options = BibliographySaveOptions.Snapshot(options);
        BibliographyWriteResult written = Write(options, cancellationToken);
        byte[] bytes = written.Bytes;
        BibliographyConversionReport report = written.Report;
        OfficeOutputBytes.ToPath(path, bytes, options, cancellationToken, requireAtomicReplacement: true);
        FilePath = Path.GetFullPath(path);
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
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(path, "bibliography", new[] { ".bib", ".ris", ".nbib", ".medline", ".json", ".xml", ".txt" }, FilePath);
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        cancellationToken.ThrowIfCancellationRequested();
        options = BibliographySaveOptions.Snapshot(options);
        BibliographyWriteResult written = Write(options, cancellationToken);
        byte[] bytes = written.Bytes;
        BibliographyConversionReport report = written.Report;
        await OfficeOutputBytes.ToPathAsync(path, bytes, options, cancellationToken, requireAtomicReplacement: true).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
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

    private static BibliographyReadResult At(string path, BibliographyReadResult result) {
        result.Document.FilePath = Path.GetFullPath(path);
        return result;
    }

    private static byte[] ReadAllBytes(Stream stream, long maximum, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            return OfficeStreamReader.ReadRemainingBytes(stream, cancellationToken, maximum);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw new InvalidDataException($"Bibliography input exceeds the configured {maximum} byte limit.", exception);
        }
    }

    private static BibliographyReadResult LoadDetected(Stream stream, BibliographyLoadOptions? options, Encoding? encoding, CancellationToken cancellationToken) {
        options ??= new BibliographyLoadOptions(); options.Validate();
        byte[] bytes = ReadAllBytes(stream, options.MaxInputBytes, cancellationToken); Encoding actualEncoding = encoding ?? BibliographyEncoding.Detect(bytes, cancellationToken);
        string text = BibliographyEncoding.DecodeBounded(bytes, actualEncoding, options.MaxInputCharacters, cancellationToken);
        return BibliographyReader.Parse(text, BibliographyFormatDetector.Detect(text, options, cancellationToken), options, bytes, cancellationToken);
    }

    private static async Task<BibliographyReadResult> LoadDetectedAsync(Stream stream, BibliographyLoadOptions? options, Encoding? encoding, CancellationToken cancellationToken) {
        options ??= new BibliographyLoadOptions(); options.Validate();
        byte[] bytes = await ReadAllBytesAsync(stream, options.MaxInputBytes, cancellationToken).ConfigureAwait(false); Encoding actualEncoding = encoding ?? BibliographyEncoding.Detect(bytes, cancellationToken);
        string text = BibliographyEncoding.DecodeBounded(bytes, actualEncoding, options.MaxInputCharacters, cancellationToken);
        return BibliographyReader.Parse(text, BibliographyFormatDetector.Detect(text, options, cancellationToken), options, bytes, cancellationToken);
    }

    private static async Task<byte[]> ReadAllBytesAsync(Stream stream, long maximum, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        try {
            return await OfficeStreamReader.ReadRemainingBytesAsync(stream, cancellationToken, maximum).ConfigureAwait(false);
        } catch (InvalidDataException exception) when (OfficeStreamReader.IsSizeLimitException(exception)) {
            throw new InvalidDataException($"Bibliography input exceeds the configured {maximum} byte limit.", exception);
        }
    }

}
