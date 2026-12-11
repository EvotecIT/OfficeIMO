using OfficeIMO.Core.Internal;

namespace OfficeIMO.Pdf;

public sealed partial class PdfDocument {
    private string? _filePath;
    private IDisposable? _conversionInput;

    // A converter may retain a snapshot for running content laid out when the PDF is written.
    internal void RetainConversionInput(IDisposable input) => _conversionInput = input;
    internal IDisposable? ConversionInput => _conversionInput;

    /// <summary>Gets the associated path, or null for a document created or loaded in memory.</summary>
    public string? FilePath => _filePath;

    /// <summary>Creates an empty PDF associated with a path. The file is written on Save.</summary>
    public static PdfDocument Create(string filePath, PdfCreateOptions? options = null) =>
        new PdfDocument(options) { _filePath = ValidateOutputPath(filePath) };

    /// <summary>Saves to the associated path, rejecting serialization loss by default.</summary>
    public void Save() => Save(_filePath ?? throw new InvalidOperationException("The document has no associated path."));

    /// <summary>Saves to the associated path using explicit native-output options.</summary>
    public void Save(PdfSaveOptions options) =>
        Save(_filePath ?? throw new InvalidOperationException("The document has no associated path."), options);

    /// <summary>Serializes PDF bytes and checks any new native-output fidelity findings.</summary>
    public byte[] ToBytes(PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfSaveOptions effective = PdfSaveOptions.CreateEffective(options);
        byte[] bytes = ToBytesCore(effective, cancellationToken);
        effective.EnsureWithinOutputLimit(bytes.Length);
        return bytes;
    }

    private byte[] ToBytesCore(PdfSaveOptions options, CancellationToken cancellationToken) {
        if (options.Encryption != null) {
            if (_source == null) _options.ValidateOutputEncryption(options.Encryption);
            PdfSaveOptions unencrypted = options.Clone();
            unencrypted.Encryption = null;
            byte[] input = ToBytesCore(unencrypted, cancellationToken);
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
        if (_source != null) return SerializeBytes(cancellationToken);
        if (TryPublishCompletedOutput(options, out byte[] completed)) return completed;
        // A caller that accepts loss never reads the report, so its diagnostics are not collected; the scope still
        // keeps them from flowing into an enclosing conversion.
        if (options.AcceptsLoss) {
            using var quiet = new PdfOutputDiagnosticScope(collects: false);
            return SerializeBytes(cancellationToken);
        }
        using var scope = new PdfOutputDiagnosticScope();
        byte[] bytes = SerializeBytes(cancellationToken);
        PdfConversionEvidence.CreateReport("Pdf", new[] { scope.Report }).ThrowIfLoss();
        return bytes;
    }

    /// <summary>Atomically saves the native document to a file and associates that path.</summary>
    public void Save(string path, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = PdfSaveOptions.CreateEffective(options);
        string fullPath = ValidateOutputPath(path);
        if (Volatile.Read(ref _completedOutput) == null) ThrowIfTextEncodingPreflightFails(cancellationToken);
        OfficeFileCommit.Write(fullPath, output => WriteNativeWithLossCheck(output, options, cancellationToken),
            cancellationToken, ResolveConflictPolicy(options));
        _filePath = fullPath;
    }

    /// <summary>Writes native PDF to a caller-owned stream after validating fidelity.</summary>
    public void Save(Stream stream, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
        ValidateSaveDestination(stream);
        SaveNativeStream(stream, PdfSaveOptions.CreateEffective(options), cancellationToken);
    }

    /// <summary>Asynchronously saves the native document to its associated path.</summary>
    public Task SaveAsync(CancellationToken cancellationToken = default) =>
        SaveAsync(_filePath ?? throw new InvalidOperationException("The document has no associated path."), null, cancellationToken);

    /// <summary>Asynchronously saves the native document to a file and associates that path.</summary>
    public async Task SaveAsync(string path, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        options = PdfSaveOptions.CreateEffective(options);
        string fullPath = ValidateOutputPath(path);
        ThrowIfTextEncodingPreflightFails(cancellationToken);
        await OfficeFileCommit.WriteAsync(fullPath, output => WriteNativeWithLossCheck(output, options, cancellationToken),
            ResolveConflictPolicy(options), cancellationToken).ConfigureAwait(false);
        _filePath = fullPath;
    }

    /// <summary>Asynchronously writes native PDF to a caller-owned stream after validating fidelity.</summary>
    public async Task SaveAsync(Stream stream, PdfSaveOptions? options = null, CancellationToken cancellationToken = default) {
        Guard.NotNull(stream, nameof(stream));
        if (!stream.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(stream));
        ValidateSaveDestination(stream);
        await SaveNativeStreamAsync(stream, PdfSaveOptions.CreateEffective(options), cancellationToken).ConfigureAwait(false);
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

    /// <summary>Completes this in-memory document's lifetime asynchronously.</summary>
    public Task DisposeAsync() { Dispose(); return Task.CompletedTask; }
}
