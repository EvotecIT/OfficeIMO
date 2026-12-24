#pragma warning disable RS0026 // The required path or stream keeps the save overloads unambiguous.
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.PowerPoint;

public sealed partial class PowerPointDocument {
    private string? _loadedPassword;
    private bool _savePasswordStateAssigned;
    private int? _savedLegacyKeySize;
    private bool? _savedLegacyEncryptProperties;
    private static PowerPointDocument AssociateEncryptedDocument(PowerPointDocument value, string? path, string password, Stream? source = null) {
        value._filePath = path ?? string.Empty;
        value._loadedPassword = password;
        value._savePasswordStateAssigned = true;
        if (source != null) value._sourceStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(source, OfficeDocumentAccessMode.ReadWrite);
        return value;
    }
    private string? ResolveSavePassword(PowerPointSaveOptions? options) {
        string? current = _savePasswordStateAssigned ? _loadedPassword : _legacyPptPackage?.EncryptionPassword;
        return options == null ? current : options.ResolvePassword(current);
    }

    private void RecordSavedSecurity(PowerPointSaveOptions? options, bool legacy) {
        _loadedPassword = ResolveSavePassword(options);
        _savePasswordStateAssigned = true;
        if (!legacy) return;
        _savedLegacyKeySize = options?.ResolveLegacyKeySize(_savedLegacyKeySize ?? _legacyPptPackage?.EncryptionKeySizeBits)
            ?? _savedLegacyKeySize ?? _legacyPptPackage?.EncryptionKeySizeBits ?? 128;
        _savedLegacyEncryptProperties = options?.ResolveLegacyProperties(_savedLegacyEncryptProperties ?? _legacyPptPackage?.EncryptedDocumentProperties)
            ?? _savedLegacyEncryptProperties ?? _legacyPptPackage?.EncryptedDocumentProperties ?? true;
    }

    private PowerPointSaveOptions? ApplySavedLegacyProfile(PowerPointSaveOptions? options, PowerPointFileFormat format) {
        if (!IsLegacyBinaryFormat(format) || !_savedLegacyKeySize.HasValue) return options;
        if (_savedLegacyKeySize == (_legacyPptPackage?.EncryptionKeySizeBits ?? 128)
            && _savedLegacyEncryptProperties == (_legacyPptPackage?.EncryptedDocumentProperties ?? true)) return options;
        PowerPointSaveOptions effective = options?.Clone() ?? new PowerPointSaveOptions { Format = format };
        effective.LegacyPptEncryptionKeySizeBits = options?.ResolveLegacyKeySize(_savedLegacyKeySize) ?? _savedLegacyKeySize.Value;
        effective.LegacyPptEncryptDocumentProperties = options?.ResolveLegacyProperties(_savedLegacyEncryptProperties) ?? _savedLegacyEncryptProperties ?? true;
        return effective;
    }

    /// <summary>Refuses a conversion destination whose extension PowerPoint output does not cover.</summary>
    internal static void RequireDestination(string path) => OfficeDestinationFormat.Require(path, "PowerPoint", WritableFormats);

    private static IEnumerable<OfficeFormatDescriptor> WritableFormats =>
        PowerPointFormatCatalog.All.Where(static format => format.Extension != ".ppa");

    /// <summary>A binary add-in can only be written back from an imported one.</summary>
    private bool IsImportedAddIn => string.Equals(SourceFormatDescriptor.Extension, ".ppa", StringComparison.Ordinal);

    /// <summary>The bytes <see cref="Save(string, PowerPointSaveOptions?, System.Threading.CancellationToken)"/> would write to <paramref name="path"/>, for a conversion that commits them itself.</summary>
    internal byte[] EncodeForPath(string path, PowerPointSaveOptions? options = null) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        OfficeSaveReport saved = BeginSaveReport();
        byte[] bytes = CheckOutputLimit(CreateUnifiedBytesForPath(path, CopyForSave(options)), options);
        signatures.Complete();
        options?.OnReport?.Invoke(saved.ToPath(path, Slides.Count));
        return bytes;
    }

    /// <summary>Encodes the presentation in the format the path's extension selects.</summary>
    private byte[] CreateUnifiedBytesForPath(string path, PowerPointSaveOptions? options) =>
        OfficeInvalidFile.Save(OfficeLimitOwners.PowerPoint, () => CreateUnifiedBytesForPathCore(path, options));

    private byte[] CreateUnifiedBytesForPathCore(string path, PowerPointSaveOptions? options) {
        EnsureWritableForSave();
        PowerPointFileFormat format = PowerPointDocumentLoadRouting.GetFormat(path);
        if (IsLegacyBinaryFormat(format)) {
            PowerPointSaveOptions native = options?.Clone() ?? new PowerPointSaveOptions();
            native.Format = format;
            return CheckOutputLimit(EncodeNativeBytes(native), native);
        }
        return ResolveSavePassword(options) is string password
            ? OfficeEncryption.EncryptPackage(CreateBytesForPath(path, options), password)
            : CreateBytesForPath(path, options);
    }
    /// <summary>Encodes the native presentation using one save options bag.</summary>
    /// <remarks>A read-only Open XML presentation is captured through an independent native copy. Saving the read-only document remains forbidden.</remarks>
    /// <param name="options">Save settings, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => EncodeWithReport(options, out report));
    }

    private byte[] EncodeWithReport(PowerPointSaveOptions? options, out OfficeConversionReport report) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        options?.Validate();
        byte[] bytes;
        if (AccessMode == OfficeDocumentAccessMode.ReadOnly && _legacyPptPackage == null) {
            bytes = CaptureReadOnlyPackage(options, out report);
        } else {
            OfficeSaveReport saved = BeginSaveReport();
            bytes = CheckOutputLimit(EncodeNativeBytes(options), options);
            report = saved.ToStream(ResolveStreamFormat(options).ToString().ToUpperInvariant(), Slides.Count);
        }
        signatures.Complete();
        return bytes;
    }

    private byte[] EncodeNativeBytes(PowerPointSaveOptions? options) =>
        OfficeInvalidFile.Save(OfficeLimitOwners.PowerPoint, () => EncodeNativeBytesCore(options));

    private byte[] EncodeNativeBytesCore(PowerPointSaveOptions? options) {
        PowerPointFileFormat format = ResolveStreamFormat(options);
        options = ApplySavedLegacyProfile(options, format);
        if (IsLegacyBinaryFormat(format) && _legacyPptPackage?.WasEncryptedSource == true) {
            if (ResolveSavePassword(options) == null)
                return CreatePlainLegacyPptBytesForSave(options);
            if (options?.HasPasswordOverride != true && options?.HasLegacyEncryptionOverride != true
                && string.Equals(ResolveSavePassword(options), _legacyPptPackage.EncryptionPassword, StringComparison.Ordinal))
                return EncodeBytes(format, options);
        }
        return ResolveSavePassword(options) is string password ? ToEncryptedBytes(password, format, options) : EncodeBytes(format, options);
    }
    // MaxOutputBytes bounds every encoded presentation before it reaches a stream or file; FileConflict applies to paths.
    private static byte[] CheckOutputLimit(byte[] bytes, PowerPointSaveOptions? options) {
        OfficeBoundedDocumentSave.EnsureWithinLimit(bytes.LongLength, options ?? DefaultSaveOptions);
        return bytes;
    }

    private static readonly PowerPointSaveOptions DefaultSaveOptions = new();

    private static void CommitSavedBytes(string path, byte[] bytes, PowerPointSaveOptions? options) =>
        OfficeFileCommit.WriteAllBytes(path, CheckOutputLimit(bytes, options), SaveConflictPolicy(options, path));

    private static Task CommitSavedBytesAsync(string path, byte[] bytes, PowerPointSaveOptions? options, CancellationToken cancellationToken) =>
        OfficeFileCommit.WriteAllBytesAsync(path, CheckOutputLimit(bytes, options), SaveConflictPolicy(options, path), cancellationToken);

    private static OfficeFileCommit.ConflictPolicy SaveConflictPolicy(PowerPointSaveOptions? options, string path) =>
        OfficeFileCommit.ForSave(options?.FileConflict ?? OfficeFileConflictPolicy.Replace, nameof(PowerPointSaveOptions.FileConflict), path);

    /// <summary>The checked copy one save works on, so a caller can reuse or change its options while the save runs.</summary>
    private static PowerPointSaveOptions? CopyForSave(PowerPointSaveOptions? options) {
        PowerPointSaveOptions? copy = options?.Clone();
        copy?.Validate();
        return copy;
    }

    private void EnsureWritableForSave() {
        ThrowIfDisposed();
        if (AccessMode == OfficeDocumentAccessMode.ReadOnly)
            throw new InvalidOperationException("The presentation is read-only and cannot be saved.");
    }

    private byte[] CaptureReadOnlyPackage(PowerPointSaveOptions? options, out OfficeConversionReport report) {
        using var package = new MemoryStream();
        CapturePackage(package);
        package.Position = 0;
        using var snapshot = Load(package, new PowerPointLoadOptions {
            MaxInputBytes = package.Length,
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = _maximumSlideXmlCharacters },
            PersistenceMode = OfficeDocumentPersistenceMode.Explicit
        });
        var effective = options?.Clone() ?? new PowerPointSaveOptions();
        if (!effective.HasPasswordOverride) effective.Password = ResolveSavePassword(options);
        // The snapshot returns its report to the outer ToBytes, which delivers it once.
        effective.OnReport = null;
        return snapshot.EncodeWithReport(effective, out report);
    }

    /// <summary>
    /// Captures the current package, including edits, without changing the document's destination.
    /// </summary>
    internal byte[] CapturePackageBytes() => CapturePackageBytes(processMarkupCompatibility: true);

    private byte[] CapturePackageBytes(bool processMarkupCompatibility) {
        using var package = new MemoryStream();
        CapturePackage(package, processMarkupCompatibility);
        return package.ToArray();
    }

    private void CapturePackage(Stream package, bool processMarkupCompatibility = false) {
        ThrowIfDisposed();
        long start = package.Position;
        if (_pendingEdits && _pendingPackage != null) {
            _pendingPackage.Save(package);
        } else if (_packageStream is { CanRead: true, CanSeek: true } loaded) {
            long previous = loaded.Position;
            try {
                loaded.Position = 0;
                loaded.CopyTo(package);
            } finally {
                loaded.Position = previous;
            }
        } else {
            throw new InvalidOperationException("The presentation has no readable package.");
        }
        if (processMarkupCompatibility && _deferredPackageOptions is { MarkupCompatibilityMode: not OfficeOpenXmlMarkupCompatibilityMode.NoProcess } settings)
            ApplyMarkupCompatibility(package, start, settings.MarkupCompatibilityTargetVersion, ConfiguredPartCharacterLimit);
    }

    /// <summary>
    /// The part character limit the caller set when loading, or zero for no limit.
    /// </summary>
    internal long ConfiguredPartCharacterLimit => _deferredPackageOptions?.MaxCharactersInPart ?? 0;

    /// <summary>Saves the presentation back to the file or stream it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public OfficeConversionReport Save(PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (!string.IsNullOrEmpty(_filePath)) return Save(_filePath, options, cancellationToken);
        if (_sourceStream == null)
            throw new InvalidOperationException("The presentation has no associated destination. Pass a path or a stream to Save.");
        options = KeepSourceFormatForAssociatedStream(options);
        return Save(_sourceStream, options, cancellationToken);
    }

    /// <summary>Saves the presentation to a PowerPoint file and makes it the associated file.</summary>
    /// <param name="path">Destination path. Its extension selects the PowerPoint file type.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public OfficeConversionReport Save(string path, PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        byte[] bytes = CreatePathBytes(path, ref options, out OfficeSaveReport saved, cancellationToken);
        CommitSavedBytes(path, bytes, options);
        _filePath = path;
        RecordSavedSecurity(options, IsLegacyBinaryFormat(PowerPointDocumentLoadRouting.GetFormat(path)));
        _discardChangesOnDispose = false;
        signatures.Complete();
        return saved.ToPath(path, Slides.Count);
    }

    /// <summary>Saves the presentation to a stream, which stays open. The associated destination does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public OfficeConversionReport Save(Stream stream, PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = CopyForSave(options);
        EnsureWritableForSave();
        OfficeSaveReport saved = BeginSaveReport();
        PowerPointFileFormat format = ResolveStreamFormat(options);
        byte[] bytes = CheckOutputLimit(EncodeNativeBytes(options), options);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeStreamWriter.WriteAllBytes(stream, bytes, cancellationToken);
        // A copy written to another stream leaves the password the next Save() uses unchanged.
        if (ReferenceEquals(stream, _sourceStream)) RecordSavedSecurity(options, IsLegacyBinaryFormat(format));
        _discardChangesOnDispose = false;
        signatures.Complete();
        return saved.ToStream(format.ToString().ToUpperInvariant(), Slides.Count);
    }

    /// <summary>Asynchronously saves the presentation back to the file or stream it was opened from.</summary>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public Task<OfficeConversionReport> SaveAsync(PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        if (!string.IsNullOrEmpty(_filePath)) return SaveAsync(_filePath, options, cancellationToken);
        if (_sourceStream == null)
            throw new InvalidOperationException("The presentation has no associated destination. Pass a path or a stream to SaveAsync.");
        options = KeepSourceFormatForAssociatedStream(options);
        return SaveAsync(_sourceStream, options, cancellationToken);
    }

    /// <summary>Asynchronously saves the presentation to a PowerPoint file and makes it the associated file.</summary>
    /// <param name="path">Destination path. Its extension selects the PowerPoint file type.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        byte[] bytes = CreatePathBytes(path, ref options, out OfficeSaveReport saved, cancellationToken);
        await CommitSavedBytesAsync(path, bytes, options, cancellationToken).ConfigureAwait(false);
        _filePath = path;
        RecordSavedSecurity(options, IsLegacyBinaryFormat(PowerPointDocumentLoadRouting.GetFormat(path)));
        _discardChangesOnDispose = false;
        signatures.Complete();
        return saved.ToPath(path, Slides.Count);
    }

    /// <summary>Asynchronously saves the presentation to a stream, which stays open. The associated destination does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        options = CopyForSave(options);
        EnsureWritableForSave();
        OfficeSaveReport saved = BeginSaveReport();
        PowerPointFileFormat format = ResolveStreamFormat(options);
        byte[] bytes = CheckOutputLimit(EncodeNativeBytes(options), options);
        await OfficeStreamWriter.WriteAllBytesAsync(stream, bytes, cancellationToken).ConfigureAwait(false);
        // A copy written to another stream leaves the password the next Save() uses unchanged.
        if (ReferenceEquals(stream, _sourceStream)) RecordSavedSecurity(options, IsLegacyBinaryFormat(format));
        _discardChangesOnDispose = false;
        signatures.Complete();
        return saved.ToStream(format.ToString().ToUpperInvariant(), Slides.Count);
    }

    /// <summary>Saves an independent copy without changing the presentation's associated destination.</summary>
    /// <param name="path">Destination path. Its extension selects the PowerPoint file type.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public OfficeConversionReport SaveCopy(string path, PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        byte[] bytes = CreatePathBytes(path, ref options, out OfficeSaveReport saved, cancellationToken);
        CommitSavedBytes(path, bytes, options);
        _discardChangesOnDispose = false;
        signatures.Complete();
        return saved.ToPath(path, Slides.Count);
    }

    /// <summary>Asynchronously saves an independent copy without changing the presentation's associated destination.</summary>
    /// <param name="path">Destination path. Its extension selects the PowerPoint file type.</param>
    /// <param name="options">Save settings, or null for the defaults. Loss is refused unless <see cref="OfficeOutputOptions.LossPolicy"/> accepts it.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>What was written and what the file type could not carry.</returns>
    public async Task<OfficeConversionReport> SaveCopyAsync(string path, PowerPointSaveOptions? options = null, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        byte[] bytes = CreatePathBytes(path, ref options, out OfficeSaveReport saved, cancellationToken);
        await CommitSavedBytesAsync(path, bytes, options, cancellationToken).ConfigureAwait(false);
        _discardChangesOnDispose = false;
        signatures.Complete();
        return saved.ToPath(path, Slides.Count);
    }

    private byte[] CreatePathBytes(string path, ref PowerPointSaveOptions? options, out OfficeSaveReport saved, CancellationToken cancellationToken) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        options = CopyForSave(options);
        SaveConflictPolicy(options, path);
        EnsureDestinationFileWritable(path);
        cancellationToken.ThrowIfCancellationRequested();
        saved = BeginSaveReport();
        byte[] bytes = CreateUnifiedBytesForPath(path, options);
        cancellationToken.ThrowIfCancellationRequested();
        return bytes;
    }

    // Saving back to the associated stream keeps a binary source binary unless the caller names another format.
    private PowerPointSaveOptions? KeepSourceFormatForAssociatedStream(PowerPointSaveOptions? options) {
        if (!IsLegacyBinaryFormat(SourceFormat) || options?.ExplicitFormat != null) return options;
        PowerPointSaveOptions effective = options?.Clone() ?? new PowerPointSaveOptions();
        effective.Format = SourceFormat;
        return effective;
    }

    // A stream has no extension to name the file type. Without an explicit format, a macro-enabled presentation stays one.
    private PowerPointFileFormat ResolveStreamFormat(PowerPointSaveOptions? options) =>
        options?.ExplicitFormat ?? (_loadedDocumentType is { } loaded && IsMacroEnabledDocumentType(loaded) ? PowerPointFileFormat.Pptm : PowerPointFileFormat.Pptx);

    // What the save in progress can't carry. The encoders add to it, and the save returns it.
    private OfficeSaveReport _saveReport = new("PowerPoint");

    private OfficeSaveReport BeginSaveReport() => _saveReport = new OfficeSaveReport("PowerPoint");
}
