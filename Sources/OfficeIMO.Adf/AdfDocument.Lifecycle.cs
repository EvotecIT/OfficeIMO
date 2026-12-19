using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Adf;

public sealed partial class AdfDocument : IDisposable {
    private const string FormatName = "ADF";
    internal const string LimitOwner = "adf";
    private static readonly string[] Extensions = { ".json", ".adf" };
    private static readonly UTF8Encoding Utf8WithoutBom = new(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true);
    private Stream? _destinationStream;

    /// <summary>Gets the file the document was loaded from, created for or last saved to, or <see langword="null"/>.</summary>
    public string? FilePath { get; private set; }

    /// <summary>Creates an empty ADF document. Add top-level nodes to <see cref="Content"/>.</summary>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static AdfDocument Create(AdfCreateOptions? options = null) {
        var document = new AdfDocument();
        if (options is not null) {
            if (options.Version < 1) throw new ArgumentOutOfRangeException(nameof(options), "The ADF version must be positive.");
            document.Version = options.Version;
        }
        return document;
    }

    /// <summary>Creates an empty document associated with a path, without writing it.</summary>
    /// <param name="path">The file that <see cref="Save(AdfSaveOptions?, CancellationToken)"/> writes.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static AdfDocument Create(string path, AdfCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        AdfDocument document = Create(options);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">Creation settings, or <see langword="null"/> for the defaults.</param>
    public static AdfDocument Create(Stream stream, AdfCreateOptions? options = null) {
        OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        AdfDocument document = Create(options);
        document._destinationStream = stream;
        return document;
    }

#pragma warning disable RS0026, RS0027 // Each input type has one overload.
    /// <summary>Loads an ADF JSON file and associates it with the document for <see cref="Save(AdfSaveOptions?, CancellationToken)"/>.</summary>
    /// <param name="path">The ADF JSON file.</param>
    /// <param name="options">Input, graph and text limits, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static AdfDocument Load(string path, AdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read);
        AdfDocument document = Load(stream, options, cancellationToken);
        document.FilePath = fullPath;
        return document;
    }

    /// <summary>Loads ADF JSON from the current position of a readable stream, which stays open.</summary>
    /// <param name="stream">The source stream.</param>
    /// <param name="options">Input, graph and text limits, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static AdfDocument Load(Stream stream, AdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        long limit = (options ?? new AdfLoadOptions()).MaxInputBytes;
        return Parse(Decode(OfficeInvalidFile.ReadLimited(LimitOwner, () => OfficeStreamReader.ReadForwardBytes(stream, cancellationToken, limit))), options, cancellationToken);
    }

    /// <summary>Loads ADF JSON from UTF-8 bytes.</summary>
    /// <param name="bytes">The complete document; a byte array converts implicitly.</param>
    /// <param name="options">Input, graph and text limits, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static AdfDocument Load(ReadOnlyMemory<byte> bytes, AdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        long limit = (options ?? new AdfLoadOptions()).MaxInputBytes;
        if (bytes.Length > limit) throw AdfGraphGuard.Limit(nameof(AdfLoadOptions.MaxInputBytes), limit);
        return Parse(Decode(bytes.Span), options, cancellationToken);
    }
#pragma warning restore RS0026, RS0027

    /// <summary>Loads an ADF JSON file asynchronously and associates it with the document.</summary>
    /// <param name="path">The ADF JSON file.</param>
    /// <param name="options">Input, graph and text limits, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static async Task<AdfDocument> LoadAsync(string path, AdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        string fullPath = Path.GetFullPath(path);
        using var stream = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read, 4096, useAsync: true);
        AdfDocument document = await LoadAsync(stream, options, cancellationToken).ConfigureAwait(false);
        document.FilePath = fullPath;
        return document;
    }

    /// <summary>Loads ADF JSON asynchronously from the current position of a readable stream, which stays open.</summary>
    /// <param name="stream">The source stream.</param>
    /// <param name="options">Input, graph and text limits, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the load.</param>
    public static async Task<AdfDocument> LoadAsync(Stream stream, AdfLoadOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(stream);
        long limit = (options ?? new AdfLoadOptions()).MaxInputBytes;
        byte[] bytes = await OfficeInvalidFile.ReadLimitedAsync(LimitOwner, () => OfficeStreamReader.ReadForwardBytesAsync(stream, cancellationToken, limit)).ConfigureAwait(false);
        return Parse(Decode(bytes), options, cancellationToken);
    }

    /// <summary>Saves the document to the path or stream it was created or loaded with.</summary>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    public OfficeConversionReport Save(AdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream ? Save(stream, options, cancellationToken) : Save(RequirePath(), options, cancellationToken);

    /// <summary>Saves the document as ADF JSON to a file, replacing it only once the whole document is written.</summary>
    /// <param name="path">The destination file.</param>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    public OfficeConversionReport Save(string path, AdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeDestinationFormat.RequireExtension(path, FormatName, Extensions, FilePath);
        AdfSaveOptions effective = PrepareSave(options);
        OfficeConversionReport report = OfficeOutputBytes.SaveToPath(FormatName, path, effective, ContentItems.Count,
            _ => Encode(effective, cancellationToken), cancellationToken);
        FilePath = Path.GetFullPath(path);
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document as ADF JSON to a stream, which stays open.</summary>
    /// <param name="stream">The destination stream.</param>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    public OfficeConversionReport Save(Stream stream, AdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        AdfSaveOptions effective = PrepareSave(options);
        return OfficeOutputBytes.SaveToStream(FormatName, stream, effective, ContentItems.Count, _ => Encode(effective, cancellationToken), cancellationToken);
    }

    /// <summary>Saves the document asynchronously to the path or stream it was created or loaded with.</summary>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    public Task<OfficeConversionReport> SaveAsync(AdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream ? SaveAsync(stream, options, cancellationToken) : SaveAsync(RequirePath(), options, cancellationToken);

    /// <summary>Saves the document asynchronously as ADF JSON to a file.</summary>
    /// <param name="path">The destination file.</param>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    public async Task<OfficeConversionReport> SaveAsync(string path, AdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        OfficeDestinationFormat.RequireExtension(path, FormatName, Extensions, FilePath);
        AdfSaveOptions effective = PrepareSave(options);
        OfficeConversionReport report = await OfficeOutputBytes.SaveToPathAsync(FormatName, path, effective, ContentItems.Count,
            _ => Encode(effective, cancellationToken), cancellationToken).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document asynchronously as ADF JSON to a stream, which stays open.</summary>
    /// <param name="stream">The destination stream.</param>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, AdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        AdfSaveOptions effective = PrepareSave(options);
        return OfficeOutputBytes.SaveToStreamAsync(FormatName, stream, effective, ContentItems.Count, _ => Encode(effective, cancellationToken), cancellationToken);
    }

    /// <summary>Returns the document as UTF-8 ADF JSON bytes.</summary>
    /// <param name="options">Layout and output limits, or <see langword="null"/> for compact JSON.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(AdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        AdfSaveOptions effective = PrepareSave(options);
        return OfficeOutputBytes.Check(Encode(effective, cancellationToken), effective);
    }

    /// <summary>Completes the document's lifetime. The in-memory model holds no file or caller-owned stream open.</summary>
    public void Dispose() {
    }

    private static AdfSaveOptions PrepareSave(AdfSaveOptions? options) {
        AdfSaveOptions effective = options?.Clone() ?? new AdfSaveOptions();
        effective.Validate();
        return effective;
    }

    private byte[] Encode(AdfSaveOptions options, CancellationToken cancellationToken) =>
        Utf8WithoutBom.GetBytes(AdfJsonSerializer.Serialize(this, options.Indented, AdfProcessingOptions.Snapshot(options.Limits, cancellationToken)));

    private static string Decode(ReadOnlySpan<byte> bytes) {
        if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF) bytes = bytes.Slice(3);
        try {
            return Utf8WithoutBom.GetString(bytes.ToArray());
        } catch (DecoderFallbackException error) {
            throw new FormatException("ADF JSON must be UTF-8.", error);
        }
    }

    private string RequirePath() => FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first.");
}
