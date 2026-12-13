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
        if (source != null) value._sourceStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(source, DocumentAccessMode.ReadWrite);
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

    /// <summary>The bytes <see cref="Save(string)"/> would write to <paramref name="path"/>, for a conversion that commits them itself.</summary>
    internal byte[] EncodeForPath(string path, PowerPointSaveOptions? options = null) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        byte[] bytes = CheckOutputLimit(CreateUnifiedBytesForPath(path, CopyForSave(options)), options);
        signatures.Complete();
        return bytes;
    }

    /// <summary>Encodes the presentation in the format the path's extension selects.</summary>
    private byte[] CreateUnifiedBytesForPath(string path, PowerPointSaveOptions? options) {
        EnsureWritableForSave();
        PowerPointFileFormat format = PowerPointDocumentLoadRouting.GetFormat(path);
        if (IsLegacyBinaryFormat(format)) {
            PowerPointSaveOptions native = options?.Clone() ?? new PowerPointSaveOptions();
            native.Format = format;
            return ToBytes(native);
        }
        return ResolveSavePassword(options) is string password
            ? OfficeEncryption.EncryptPackage(CreateBytesForPath(path, options), password)
            : CreateBytesForPath(path, options);
    }
    /// <summary>Encodes the native presentation using one save options bag.</summary>
    /// <remarks>A read-only Open XML presentation is captured through an independent native copy. Saving the read-only document remains forbidden.</remarks>
    public byte[] ToBytes(PowerPointSaveOptions? options = null) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        options?.Validate();
        byte[] bytes = CheckOutputLimit(EncodeNativeBytes(options), options);
        signatures.Complete();
        return bytes;
    }

    private byte[] EncodeNativeBytes(PowerPointSaveOptions? options) {
        if (AccessMode == DocumentAccessMode.ReadOnly && _legacyPptPackage == null)
            return CaptureReadOnlyPackage(options);
        PowerPointFileFormat format = options?.Format ?? PowerPointFileFormat.Pptx;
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
        if (AccessMode == DocumentAccessMode.ReadOnly)
            throw new InvalidOperationException("The presentation is read-only and cannot be saved.");
    }

    private byte[] CaptureReadOnlyPackage(PowerPointSaveOptions? options) {
        using var package = new MemoryStream();
        CapturePackage(package);
        package.Position = 0;
        using var snapshot = Load(package, new PowerPointLoadOptions {
            MaxInputBytes = package.Length,
            PackageOptions = new OfficeOpenXmlPackageOptions { MaxCharactersInPart = _maximumSlideXmlCharacters },
            PersistenceMode = DocumentPersistenceMode.Explicit
        });
        var effective = options?.Clone() ?? new PowerPointSaveOptions();
        if (!effective.HasPasswordOverride) effective.Password = ResolveSavePassword(options);
        return snapshot.ToBytes(effective);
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

    /// <summary>Saves the native presentation to a caller-owned stream.</summary>
    public void Save(Stream destination, PowerPointSaveOptions? options = null) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        options = CopyForSave(options);
        EnsureWritableForSave();
        OfficeStreamWriter.WriteAllBytes(destination, ToBytes(options));
        RecordSavedSecurity(options, IsLegacyBinaryFormat(options?.Format ?? PowerPointFileFormat.Pptx));
        _discardChangesOnDispose = false;
        signatures.Complete();
    }
    /// <summary>Saves the native presentation asynchronously to a caller-owned stream.</summary>
    public Task SaveAsync(Stream destination, CancellationToken cancellationToken = default) =>
        SaveAsync(destination, options: null, cancellationToken);
    /// <summary>Saves the native presentation asynchronously to a caller-owned stream.</summary>
    public async Task SaveAsync(Stream destination, PowerPointSaveOptions? options, CancellationToken cancellationToken = default) {
        using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
        cancellationToken.ThrowIfCancellationRequested();
        options = CopyForSave(options);
        EnsureWritableForSave();
        byte[] bytes = ToBytes(options);
        await OfficeStreamWriter.WriteAllBytesAsync(destination, bytes, cancellationToken).ConfigureAwait(false);
        RecordSavedSecurity(options, IsLegacyBinaryFormat(options?.Format ?? PowerPointFileFormat.Pptx));
        _discardChangesOnDispose = false;
        signatures.Complete();
    }
    /// <summary>Saves pending changes to the associated destination using native output options.</summary>
    public void Save(PowerPointSaveOptions options) {
        if (!string.IsNullOrEmpty(_filePath)) Save(_filePath, options);
        else if (_sourceStream != null) Save(_sourceStream, options);
        else throw new InvalidOperationException("The presentation has no associated destination.");
    }
    /// <summary>Saves pending changes asynchronously to the associated destination.</summary>
    public Task SaveAsync(PowerPointSaveOptions options, CancellationToken cancellationToken = default) {
        if (!string.IsNullOrEmpty(_filePath)) return SaveAsync(_filePath, options, cancellationToken);
        if (_sourceStream != null) return SaveAsync(_sourceStream, options, cancellationToken);
        throw new InvalidOperationException("The presentation has no associated destination.");
    }
}
