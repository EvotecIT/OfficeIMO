using OfficeIMO.Core.Internal;

using OfficeIMO.Drawing;

namespace OfficeIMO;

/// <summary>
/// Result returned by dependency-free image export operations.
/// </summary>
public sealed class OfficeImageExportResult {
    private readonly byte[] _bytes;

    /// <summary>
    /// Creates an image export result after validating the complete encoded payload, declared format, and dimensions.
    /// </summary>
    /// <remarks>
    /// Use <see cref="OfficeImageReader.TryValidateContent(byte[], string, out OfficeImageInfo, CancellationToken)"/> first when invalid
    /// output should be handled without an exception.
    /// </remarks>
    /// <exception cref="System.ArgumentException">
    /// The encoded bytes are incomplete or invalid, do not match <paramref name="format"/>, or do not have the
    /// declared <paramref name="width"/> and <paramref name="height"/>.
    /// </exception>
    public OfficeImageExportResult(
        OfficeImageExportFormat format,
        int width,
        int height,
        byte[] bytes,
        string? name = null,
        string? source = null,
        IReadOnlyList<OfficeImageExportDiagnostic>? diagnostics = null,
        string? savedPath = null)
        : this(format, width, height, bytes, name, source, diagnostics, savedPath, validateAndClone: true) {
    }

    private OfficeImageExportResult(
        OfficeImageExportFormat format,
        int width,
        int height,
        byte[] bytes,
        string? name,
        string? source,
        IReadOnlyList<OfficeImageExportDiagnostic>? diagnostics,
        string? savedPath,
        bool validateAndClone,
        double? dpiX = null,
        double? dpiY = null,
        int? sequenceIndex = null,
        int? sequenceCount = null) {
        if (!System.Enum.IsDefined(typeof(OfficeImageExportFormat), format)) {
            throw new System.ArgumentOutOfRangeException(nameof(format));
        }
        if (width < 1) throw new System.ArgumentOutOfRangeException(nameof(width), "Image width must be positive.");
        if (height < 1) throw new System.ArgumentOutOfRangeException(nameof(height), "Image height must be positive.");
        System.ArgumentNullException.ThrowIfNull(bytes);
        OfficeImageInfo identified;
        if (validateAndClone) {
            if (!OfficeImageReader.TryValidateContent(bytes, format.GetFileExtension(), out identified) ||
                identified.Format != format.GetContainerFormat()) {
                throw new System.ArgumentException(
                    "Encoded image bytes do not match the declared " + format + " export format.",
                    nameof(bytes));
            }
            if (identified.Width != width || identified.Height != height) {
                throw new System.ArgumentException(
                    "Encoded image dimensions " + identified.Width + "x" + identified.Height +
                    " do not match the declared " + width + "x" + height + " export dimensions.",
                    nameof(bytes));
            }
        } else {
            identified = new OfficeImageInfo(format.GetContainerFormat(), width, height);
        }
        Format = format;
        Width = width;
        Height = height;
        DpiX = dpiX ?? identified.DpiX;
        DpiY = dpiY ?? identified.DpiY;
        _bytes = validateAndClone ? (byte[])bytes.Clone() : bytes;
        Name = name;
        Source = source;
        SavedPath = string.IsNullOrWhiteSpace(savedPath) ? null : Path.GetFullPath(savedPath);
        SequenceIndex = sequenceIndex;
        SequenceCount = sequenceCount;
        Diagnostics = diagnostics == null
            ? System.Array.Empty<OfficeImageExportDiagnostic>()
            : new List<OfficeImageExportDiagnostic>(diagnostics).AsReadOnly();
    }

    /// <summary>
    /// Wraps bytes that one of our encoders just produced. They are kept without a copy, so the caller must not change them,
    /// and only the raster header is read back. The public constructor decodes the payload because its bytes can come from anywhere.
    /// </summary>
    internal static OfficeImageExportResult FromEncoder(OfficeImageExportFormat format, int width, int height, byte[] bytes,
        string? name, string? source, IReadOnlyList<OfficeImageExportDiagnostic>? diagnostics) {
        OfficeImageInfo? header = null;
        if (format.IsRaster()) {
            if (!OfficeImageReader.TryIdentifyByContent(bytes, format.GetFileExtension(), out header) ||
                header.Format != format.GetContainerFormat() || header.Width != width || header.Height != height) {
                throw new System.InvalidOperationException("The encoded " + format + " image does not match its declared format and dimensions.");
            }
        }
        return new OfficeImageExportResult(format, width, height, bytes, name, source, diagnostics, savedPath: null,
            validateAndClone: false, dpiX: header?.DpiX, dpiY: header?.DpiY);
    }

    /// <summary>Output image format.</summary>
    public OfficeImageExportFormat Format { get; }

    /// <summary>Output width in pixels for raster formats or CSS pixels for SVG.</summary>
    public int Width { get; }

    /// <summary>Output height in pixels for raster formats or CSS pixels for SVG.</summary>
    public int Height { get; }

    /// <summary>Horizontal encoded resolution in dots per inch, defaulting to 96 when absent.</summary>
    public double DpiX { get; }

    /// <summary>Vertical encoded resolution in dots per inch, defaulting to 96 when absent.</summary>
    public double DpiY { get; }

    /// <summary>Physical width in inches according to encoded dimensions and resolution.</summary>
    public double PhysicalWidthInches => Width / DpiX;

    /// <summary>Physical height in inches according to encoded dimensions and resolution.</summary>
    public double PhysicalHeightInches => Height / DpiY;

    /// <summary>Canonical MIME type for the encoded output.</summary>
    public string MimeType => Format.GetMimeType();

    /// <summary>Canonical file extension, including the leading period.</summary>
    public string FileExtension => Format.GetFileExtension();

    /// <summary>Encoded image bytes.</summary>
    public byte[] Bytes => (byte[])_bytes.Clone();

    /// <summary>Encoded byte count without copying the payload.</summary>
    public long EncodedLength => _bytes.LongLength;

    /// <summary>Optional result name, such as a sheet or page name.</summary>
    public string? Name { get; }

    /// <summary>Optional source reference, such as a sheet range.</summary>
    public string? Source { get; }

    /// <summary>Normalized file path when this result was committed by a save operation.</summary>
    public string? SavedPath { get; }

    /// <summary>Zero-based position in the batch that emitted this result, or null for a single export.</summary>
    public int? SequenceIndex { get; }

    /// <summary>Total number of results when known before emission, or null for open-ended streaming batches.</summary>
    public int? SequenceCount { get; }

    /// <summary>Diagnostics emitted while exporting.</summary>
    public IReadOnlyList<OfficeImageExportDiagnostic> Diagnostics { get; }

    /// <summary>Creates an aggregate report for this result.</summary>
    public OfficeImageExportReport CreateReport() => new OfficeImageExportReport(new[] { this });

    /// <summary>Throws when this result violates the supplied acceptance policy.</summary>
    public OfficeImageExportResult Require(OfficeImageExportPolicy policy) {
        System.ArgumentNullException.ThrowIfNull(policy);
        policy.EnsureAccepted(Diagnostics);
        return this;
    }

    /// <summary>
    /// Saves the encoded image to a file, appending the canonical extension when the path has none.
    /// </summary>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public OfficeImageExportResult Save(
#pragma warning restore RS0026
        string path,
        OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Fail,
        CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(path)) {
            throw new System.ArgumentException("Output path cannot be null or whitespace.", nameof(path));
        }

        string resolvedPath = OfficeImageExportPath.WriteAllBytes(path, Format, _bytes, fileConflict, cancellationToken);
        return WithSavedPath(resolvedPath);
    }

    /// <summary>Writes the encoded image to a caller-owned stream without closing it.</summary>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public OfficeImageExportResult Save(Stream stream, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeStreamWriter.WriteAllBytes(stream, _bytes, cancellationToken);
        return this;
    }

#pragma warning disable RS0026 // The required string or Stream first argument keeps the path and stream overloads unambiguous.
    /// <summary>
    /// Asynchronously saves the encoded image to a file, appending the canonical extension when the path has none.
    /// </summary>
    public async Task<OfficeImageExportResult> SaveAsync(
        string path,
        OfficeFileConflictPolicy fileConflict = OfficeFileConflictPolicy.Fail,
        CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(path)) {
            throw new System.ArgumentException("Output path cannot be null or whitespace.", nameof(path));
        }

        cancellationToken.ThrowIfCancellationRequested();
        string resolvedPath = await OfficeImageExportPath.WriteAllBytesAsync(
            path,
            Format,
            _bytes,
            fileConflict,
            cancellationToken).ConfigureAwait(false);
        return WithSavedPath(resolvedPath);
    }

#pragma warning restore RS0026

    /// <summary>Asynchronously writes the encoded image to a caller-owned stream without closing it.</summary>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public async Task<OfficeImageExportResult> SaveAsync(
#pragma warning restore RS0026
        Stream stream,
        CancellationToken cancellationToken = default) {
        await OfficeStreamWriter.WriteAllBytesAsync(stream, _bytes, cancellationToken).ConfigureAwait(false);
        return this;
    }

    internal string WriteToFile(
        string path,
        OfficeFileConflictPolicy conflictPolicy) =>
        OfficeImageExportPath.WriteAllBytes(path, Format, _bytes, conflictPolicy);

    internal Task<string> WriteToFileAsync(
        string path,
        OfficeFileConflictPolicy conflictPolicy,
        CancellationToken cancellationToken) =>
        OfficeImageExportPath.WriteAllBytesAsync(path, Format, _bytes, conflictPolicy, cancellationToken);

    internal OfficeImageExportResult WithSavedPath(string path) => new OfficeImageExportResult(
        Format,
        Width,
        Height,
        _bytes,
        Name,
        Source,
        Diagnostics,
        path,
        validateAndClone: false,
        dpiX: DpiX,
        dpiY: DpiY,
        sequenceIndex: SequenceIndex,
        sequenceCount: SequenceCount);

    internal OfficeImageExportResult WithSequence(int sequenceIndex, int? sequenceCount) {
        if (sequenceIndex < 0) throw new System.ArgumentOutOfRangeException(nameof(sequenceIndex));
        if (sequenceCount.HasValue && sequenceCount.Value < sequenceIndex + 1) {
            throw new System.ArgumentOutOfRangeException(nameof(sequenceCount));
        }
        return new OfficeImageExportResult(
            Format,
            Width,
            Height,
            _bytes,
            Name,
            Source,
            Diagnostics,
            SavedPath,
            validateAndClone: false,
            dpiX: DpiX,
            dpiY: DpiY,
            sequenceIndex: sequenceIndex,
            sequenceCount: sequenceCount);
    }

    /// <summary>Changes adapter labels without discarding the encoded payload or batch metadata.</summary>
    internal OfficeImageExportResult WithIdentity(string? name, string? source) => new OfficeImageExportResult(
        Format, Width, Height, _bytes, name, source, Diagnostics, SavedPath,
        validateAndClone: false, dpiX: DpiX, dpiY: DpiY,
        sequenceIndex: SequenceIndex, sequenceCount: SequenceCount);

    /// <summary>Creates an immutable result copy with replacement diagnostics while preserving payload and batch metadata.</summary>
    public OfficeImageExportResult WithDiagnostics(IReadOnlyList<OfficeImageExportDiagnostic> diagnostics) =>
        new OfficeImageExportResult(
            Format,
            Width,
            Height,
            _bytes,
            Name,
            Source,
            diagnostics ?? throw new System.ArgumentNullException(nameof(diagnostics)),
            SavedPath,
            validateAndClone: false,
            dpiX: DpiX,
            dpiY: DpiY,
            sequenceIndex: SequenceIndex,
            sequenceCount: SequenceCount);
}
