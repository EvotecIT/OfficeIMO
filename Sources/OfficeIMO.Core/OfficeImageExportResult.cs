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
        IReadOnlyList<OfficeDiagnostic>? diagnostics = null)
        : this(format, width, height, bytes, name, source, diagnostics, savedPath: null, validateAndClone: true) {
    }

    private OfficeImageExportResult(
        OfficeImageExportFormat format,
        int width,
        int height,
        byte[] bytes,
        string? name,
        string? source,
        IReadOnlyList<OfficeDiagnostic>? diagnostics,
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
        if (diagnostics == null) {
            Diagnostics = System.Array.Empty<OfficeDiagnostic>();
        } else {
            var snapshot = new List<OfficeDiagnostic>(diagnostics);
            if (snapshot.Any(diagnostic => diagnostic == null)) {
                throw new System.ArgumentException("Diagnostics cannot contain null entries.", nameof(diagnostics));
            }
            Diagnostics = snapshot.AsReadOnly();
        }
    }

    /// <summary>
    /// Wraps bytes that one of our encoders just produced. They are kept without a copy, so the caller must not change them,
    /// and only the raster header is read back. The public constructor decodes the payload because its bytes can come from anywhere.
    /// </summary>
    internal static OfficeImageExportResult FromEncoder(OfficeImageExportFormat format, int width, int height, byte[] bytes,
        string? name, string? source, IReadOnlyList<OfficeDiagnostic>? diagnostics) {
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

    /// <summary>Physical width according to the encoded dimensions and resolution.</summary>
    public OfficeLength PhysicalWidth => OfficeLength.Inches(Width / DpiX);

    /// <summary>Physical height according to the encoded dimensions and resolution.</summary>
    public OfficeLength PhysicalHeight => OfficeLength.Inches(Height / DpiY);

    /// <summary>Canonical content type (MIME type) of the encoded output.</summary>
    public string ContentType => Format.GetContentType();

    /// <summary>Canonical file extension, including the leading period.</summary>
    public string FileExtension => Format.GetFileExtension();

    /// <summary>Encoded image bytes. Each read returns a new copy.</summary>
    public byte[] Bytes => (byte[])_bytes.Clone();

    /// <summary>Encoded byte count without copying the payload.</summary>
    public long Length => _bytes.LongLength;

    /// <summary>Optional result name, such as a sheet or page name.</summary>
    public string? Name { get; }

    /// <summary>Optional source reference, such as a sheet range.</summary>
    public string? Source { get; }

    /// <summary>Normalized file path when an internal save operation committed this result.</summary>
    internal string? SavedPath { get; }

    /// <summary>Zero-based position in the batch that emitted this result, or null for a single export.</summary>
    public int? SequenceIndex { get; }

    /// <summary>Total number of results when known before emission, or null for open-ended streaming batches.</summary>
    public int? SequenceCount { get; }

    /// <summary>Findings recorded while exporting, including approximations and omissions.</summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }

    /// <summary>Creates an aggregate report for this result.</summary>
    public OfficeImageExportReport CreateReport() => new OfficeImageExportReport(new[] { this });

    /// <summary>
    /// Saves the encoded image to a file, appending the canonical extension when the path has none, and returns the report
    /// with the written path in <see cref="OfficeConversionReport.OutputPath"/>.
    /// </summary>
    /// <param name="path">Destination file path.</param>
    /// <param name="options">
    /// Optional output settings: <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing file
    /// (default <see cref="OfficeFileConflictPolicy.Replace"/>), <see cref="OfficeOutputOptions.LossPolicy"/>
    /// <see cref="OfficeLossPolicy.Fail"/> refuses to write an image whose diagnostics report loss, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> caps the payload size.
    /// </param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <exception cref="OfficeConversionException">The options ask to fail on loss and the diagnostics report loss.</exception>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public OfficeImageExportReport Save(
#pragma warning restore RS0026
        string path,
        OfficeOutputOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(path)) {
            throw new System.ArgumentException("Output path cannot be null or whitespace.", nameof(path));
        }

        OfficeImageExportReport report = PrepareSave(options);
        string resolvedPath = OfficeImageExportPath.WriteAllBytes(path, Format, _bytes, ResolveConflict(options), cancellationToken);
        return report.WithSavedOutput(resolvedPath);
    }

    /// <summary>Writes the encoded image to a caller-owned stream without closing it and returns the report.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">
    /// Optional output settings: <see cref="OfficeOutputOptions.LossPolicy"/> <see cref="OfficeLossPolicy.Fail"/> refuses to
    /// write an image whose diagnostics report loss, and <see cref="OfficeOutputOptions.MaxOutputBytes"/> caps the payload size.
    /// </param>
    /// <param name="cancellationToken">Cancels the write before the stream changes.</param>
    /// <exception cref="OfficeConversionException">The options ask to fail on loss and the diagnostics report loss.</exception>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public OfficeImageExportReport Save(Stream stream, OfficeOutputOptions? options = null, CancellationToken cancellationToken = default) {
#pragma warning restore RS0026
        OfficeImageExportReport report = PrepareSave(options);
        OfficeStreamWriter.WriteAllBytes(stream, _bytes, cancellationToken);
        return report;
    }

#pragma warning disable RS0026 // The required string or Stream first argument keeps the path and stream overloads unambiguous.
    /// <summary>
    /// Asynchronously saves the encoded image to a file, appending the canonical extension when the path has none, and returns
    /// the report with the written path in <see cref="OfficeConversionReport.OutputPath"/>.
    /// </summary>
    /// <param name="path">Destination file path.</param>
    /// <param name="options">Optional output settings, as for <see cref="Save(string, OfficeOutputOptions?, CancellationToken)"/>.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <exception cref="OfficeConversionException">The options ask to fail on loss and the diagnostics report loss.</exception>
    public async Task<OfficeImageExportReport> SaveAsync(
        string path,
        OfficeOutputOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (string.IsNullOrWhiteSpace(path)) {
            throw new System.ArgumentException("Output path cannot be null or whitespace.", nameof(path));
        }

        cancellationToken.ThrowIfCancellationRequested();
        OfficeImageExportReport report = PrepareSave(options);
        string resolvedPath = await OfficeImageExportPath.WriteAllBytesAsync(
            path,
            Format,
            _bytes,
            ResolveConflict(options),
            cancellationToken).ConfigureAwait(false);
        return report.WithSavedOutput(resolvedPath);
    }

#pragma warning restore RS0026

    /// <summary>Asynchronously writes the encoded image to a caller-owned stream without closing it and returns the report.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Optional output settings, as for <see cref="Save(Stream, OfficeOutputOptions?, CancellationToken)"/>.</param>
    /// <param name="cancellationToken">Cancels the write before the stream changes.</param>
    /// <exception cref="OfficeConversionException">The options ask to fail on loss and the diagnostics report loss.</exception>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public async Task<OfficeImageExportReport> SaveAsync(
#pragma warning restore RS0026
        Stream stream,
        OfficeOutputOptions? options = null,
        CancellationToken cancellationToken = default) {
        OfficeImageExportReport report = PrepareSave(options);
        await OfficeStreamWriter.WriteAllBytesAsync(stream, _bytes, cancellationToken).ConfigureAwait(false);
        return report;
    }

    private OfficeImageExportReport PrepareSave(OfficeOutputOptions? options) {
        options?.Validate();
        if (options != null && _bytes.LongLength > options.MaxOutputBytes) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.ImageExport, nameof(OfficeOutputOptions.MaxOutputBytes),
                options.MaxOutputBytes, _bytes.LongLength,
                "The encoded image has " + _bytes.LongLength + " bytes, more than the " + options.MaxOutputBytes + " the options allow.");
        }
        OfficeImageExportReport report = CreateReport();
        if (options?.LossPolicy == OfficeLossPolicy.Fail) report.ThrowIfLoss();
        return report;
    }

    private static OfficeFileConflictPolicy ResolveConflict(OfficeOutputOptions? options) =>
        options?.FileConflict ?? OfficeFileConflictPolicy.Replace;

    internal string WriteToFile(
        string path,
        OfficeFileConflictPolicy conflictPolicy,
        CancellationToken cancellationToken = default) =>
        OfficeImageExportPath.WriteAllBytes(path, Format, _bytes, conflictPolicy, cancellationToken);

    internal void WriteTo(Stream stream, CancellationToken cancellationToken) =>
        OfficeStreamWriter.WriteAllBytes(stream, _bytes, cancellationToken);

    internal Task WriteToAsync(Stream stream, CancellationToken cancellationToken) =>
        OfficeStreamWriter.WriteAllBytesAsync(stream, _bytes, cancellationToken);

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

    /// <summary>Creates a copy with replacement diagnostics while preserving payload and batch metadata.</summary>
    internal OfficeImageExportResult WithDiagnostics(IReadOnlyList<OfficeDiagnostic> diagnostics) =>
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
