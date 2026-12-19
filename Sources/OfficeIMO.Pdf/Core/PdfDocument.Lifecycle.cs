#pragma warning disable RS0026 // The required path, stream or compose callback keeps the Create and Save overloads unambiguous.
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    private string? _filePath;
    private Stream? _destinationStream;
    private IDisposable? _conversionInput;

    // A converter may retain a snapshot for running content laid out when the PDF is written.
    internal void RetainConversionInput(IDisposable input) => _conversionInput = input;
    internal IDisposable? ConversionInput => _conversionInput;

    /// <summary>Gets the associated path, or null for a document created or loaded in memory.</summary>
    public string? FilePath => _filePath;

    /// <summary>Creates an empty PDF bound to a writable, seekable stream. Saving replaces its contents.
    /// The caller owns the stream. Saving to a path switches subsequent saves to that path.</summary>
    public static PdfDocument Create(Stream stream, PdfCreateOptions? options = null) {
        OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        return new PdfDocument(options) { _destinationStream = stream };
    }

    /// <summary>Creates an empty PDF associated with a path. The file is written on Save.</summary>
    public static PdfDocument Create(string path, PdfCreateOptions? options = null) =>
        new PdfDocument(options) { _filePath = ValidateOutputPath(path) };

    /// <summary>
    /// Creates a PDF associated with <paramref name="path"/> and composes its content with the scoped DSL.
    /// </summary>
    /// <param name="path">Destination associated with the document, written on <see cref="Save(PdfSaveOptions?, CancellationToken)"/>.</param>
    /// <param name="compose">Builds the content through the document's scope: pages, sections and flow content.</param>
    /// <param name="options">Optional document-wide rendering, catalog, security, and compliance options.</param>
    /// <returns>The composed document. Saving it stays a separate call.</returns>
    public static PdfDocument Create(string path, System.Action<PdfDocumentScope> compose, PdfCreateOptions? options = null) {
        Guard.NotNull(compose, nameof(compose));
        return Create(path, options).Compose(compose);
    }

    /// <summary>Composes a PDF for a caller-owned stream. Call Save to write the document.</summary>
    public static PdfDocument Create(Stream stream, System.Action<PdfDocumentScope> compose, PdfCreateOptions? options = null) {
        Guard.NotNull(compose, nameof(compose));
        return Create(stream, options).Compose(compose);
    }

    /// <summary>Serializes PDF bytes and checks any new native-output fidelity findings.</summary>
    public byte[] ToBytes(PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfSaveOptions effective = PdfSaveOptions.CreateEffective(options);
        return OfficeReportDelivery.Run(effective, (out OfficeConversionReport report) => {
            var timer = System.Diagnostics.Stopwatch.StartNew();
            byte[] bytes = ToBytesCore(effective, collect: effective.OnReport != null, cancellationToken, out PdfConversionReport? diagnostics, out int? pageCount);
            effective.EnsureWithinOutputLimit(bytes.Length);
            report = NativeReport(diagnostics, pageCount, timer);
            return bytes;
        });
    }

    // Only a save that reports, or that refuses loss, collects the diagnostics.
    private byte[] ToBytesCore(PdfSaveOptions options, bool collect, CancellationToken cancellationToken,
        out PdfConversionReport? diagnostics, out int? pageCount) {
        diagnostics = null;
        if (options.Encryption != null) {
            if (_source == null) _options.ValidateOutputEncryption(options.Encryption);
            PdfSaveOptions unencrypted = options.Clone();
            unencrypted.Encryption = null;
            byte[] input = ToBytesCore(unencrypted, collect, cancellationToken, out diagnostics, out pageCount);
            if (_source != null) {
                PdfReadDocument current = PdfReadDocument.Open(input, ReadOptions, cancellationToken);
                PdfComplianceValidator.ValidateOutputEncryptionIdentification(current);
            }
            PdfSecurityMutationResult encrypted = PdfSecurityEditor.Encrypt(input, options.Encryption, ReadOptions, cancellationToken: cancellationToken);
            byte[] output = encrypted.Pdf;
            if (_source == null)
                PdfComplianceValidator.ValidateGeneratedArtifact(_options, output, encrypted.OutputReadOptions, cancellationToken);
            return output;
        }
        if (_source != null) return SerializeBytes(cancellationToken, out pageCount);
        if (TryPublishCompletedOutput(options, out byte[] completed, out diagnostics, out pageCount)) return completed;
        // The scope isolates this save even when nothing is collected: its diagnostics never flow into an enclosing conversion.
        using var scope = new PdfOutputDiagnosticScope(collects: collect || !options.AcceptsLoss);
        byte[] bytes = SerializeBytes(cancellationToken, out pageCount);
        diagnostics = scope.Report;
        if (!options.AcceptsLoss) PdfConversionEvidence.CreateReport("Pdf", new[] { diagnostics }).ThrowIfLoss();
        return bytes;
    }

    /// <summary>Saves to the associated path or stream.</summary>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The pages written and what the PDF could not represent. The page count is 0 when an opened file is written back without counting its pages.</returns>
    public OfficeConversionReport Save(PdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(_filePath ?? throw new InvalidOperationException("The document has no associated path or writable, seekable stream. Save to a path or stream instead."), options, cancellationToken);

    /// <summary>Atomically saves the native document to a file and associates that path.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The pages written and what the PDF could not represent. The page count is 0 when an opened file is written back without counting its pages.</returns>
    public OfficeConversionReport Save(string path, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = PdfSaveOptions.CreateEffective(options);
        string fullPath = ValidateOutputPath(path);
        if (Volatile.Read(ref _completedOutput) == null) ThrowIfTextEncodingPreflightFails(cancellationToken);
        OfficeConversionReport? report = null;
        OfficeFileCommit.Write(fullPath, output => report = WriteNativeWithLossCheck(output, options, cancellationToken),
            cancellationToken, ResolveConflictPolicy(options));
        _filePath = fullPath;
        _destinationStream = null;
        return report!.WithOutputPath(fullPath);
    }

    /// <summary>Writes native PDF to a caller-owned stream. The associated destination does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The pages written and what the PDF could not represent. The page count is 0 when an opened file is written back without counting its pages.</returns>
    public OfficeConversionReport Save(Stream stream, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
        ValidateSaveDestination(stream);
        return SaveNativeStream(stream, PdfSaveOptions.CreateEffective(options), cancellationToken);
    }

    /// <summary>Asynchronously saves to the associated path or stream.</summary>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The pages written and what the PDF could not represent. The page count is 0 when an opened file is written back without counting its pages.</returns>
    public Task<OfficeConversionReport> SaveAsync(PdfSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(_filePath ?? throw new InvalidOperationException("The document has no associated path or writable, seekable stream. Save to a path or stream instead."), options, cancellationToken);

    /// <summary>Asynchronously saves the native document to a file and associates that path.</summary>
    /// <param name="path">Destination path.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The pages written and what the PDF could not represent. The page count is 0 when an opened file is written back without counting its pages.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = PdfSaveOptions.CreateEffective(options);
        string fullPath = ValidateOutputPath(path);
        ThrowIfTextEncodingPreflightFails(cancellationToken);
        OfficeConversionReport? report = null;
        await OfficeFileCommit.WriteAsync(fullPath, output => report = WriteNativeWithLossCheck(output, options, cancellationToken),
            ResolveConflictPolicy(options), cancellationToken).ConfigureAwait(false);
        _filePath = fullPath;
        _destinationStream = null;
        return report!.WithOutputPath(fullPath);
    }

    /// <summary>Asynchronously writes native PDF to a caller-owned stream. The associated destination does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults, which refuse a save that would lose content.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The pages written and what the PDF could not represent. The page count is 0 when an opened file is written back without counting its pages.</returns>
    public Task<OfficeConversionReport> SaveAsync(Stream stream, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
        ValidateSaveDestination(stream);
        return SaveNativeStreamAsync(stream, PdfSaveOptions.CreateEffective(options), cancellationToken);
    }

    internal void ValidateSaveDestination(Stream stream) => _source?.ValidateDestination(stream);

    private static OfficeFileCommit.ConflictPolicy ResolveConflictPolicy(PdfSaveOptions options) =>
        OfficeFileCommit.ForSave(options.FileConflict, nameof(options));

    /// <summary>Completes this document's lifetime. Caller-owned streams remain open.</summary>
    public void Dispose() {
        try {
            _source?.Dispose();
        } finally {
            Interlocked.Exchange(ref _conversionInput, null)?.Dispose();
        }
    }

}
