using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    // The readers take the token from the options, so the call works on a copy that carries it.
    private static ExcelLoadOptions? ForLoad(ExcelLoadOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (!cancellationToken.CanBeCanceled) return options;
        ExcelLoadOptions settings = (options ?? new ExcelLoadOptions()).Snapshot();
        settings.LoadCancellationToken = cancellationToken;
        return settings;
    }

    // Only take ownership of a complete, stable ZIP snapshot. Other formats and size failures use
    // the stream path so its native probes, input-limit checks and diagnostic rules still apply.
    internal static ExcelDocument? TryLoadOwnedReadOnlyZipSnapshot(
        byte[] bytes, ExcelLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.AccessMode != OfficeDocumentAccessMode.ReadOnly || options.Password != null
            || !ExcelDocumentLoadRouting.HasZipSignature(bytes) || bytes.LongLength > ResolveInputLimit(options)) {
            return null;
        }

        ExcelLoadOptions settings = options.Snapshot();
        settings.LoadCancellationToken = cancellationToken;
        return CompleteCancellableLoad(OfficeInvalidFile.Read(OfficeLimitOwners.Excel, () => LoadFromByteArray(bytes, settings, filePath: null)), cancellationToken);
    }

    private static ExcelDocument CompleteCancellableLoad(ExcelDocument document, CancellationToken cancellationToken) {
        try { cancellationToken.ThrowIfCancellationRequested(); return document; }
        catch { DiscardLoaded(document); throw; }
    }

    // Under LossPolicy.Fail a load whose source projection lost content is refused and the workbook is discarded.
    private static ExcelDocument EnforceLossPolicy(ExcelDocument document, ExcelLoadOptions? options, string source) {
        if (options == null || options.LossPolicy == OfficeLossPolicy.Report) return document;
        if (!Enum.IsDefined(typeof(OfficeLossPolicy), options.LossPolicy)) {
            DiscardLoaded(document);
            throw new ArgumentOutOfRangeException(nameof(options), "LossPolicy is not a defined value.");
        }
        try {
            document.CreateLoadReport(source, TimeSpan.Zero).ThrowIfLoss();
            return document;
        } catch {
            DiscardLoaded(document);
            throw;
        }
    }

    // A load the caller doesn't receive must not save the workbook during disposal.
    private static void DiscardLoaded(ExcelDocument document) {
        document._persistenceMode = OfficeDocumentPersistenceMode.Explicit;
        document._copyPackageToSourceOnDispose = false;
        document._copyPackageToFilePathOnDispose = false;
        document.Dispose();
    }

    private string? _loadedPassword;

    private static ExcelDocument AssociateEncryptedWorkbook(ExcelDocument document, string? path, string password, Stream? source = null, ExcelLoadOptions? options = null) {
        try {
            if (source != null) OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(source,
                options?.PersistenceMode ?? OfficeDocumentPersistenceMode.Explicit, nameof(source));
        } catch { document.Dispose(); throw; }
        document.FilePath = path;
        document._loadedPassword = password;
        document._persistenceMode = options?.PersistenceMode ?? OfficeDocumentPersistenceMode.Explicit;
        if (source != null) document._sourceStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(source, OfficeDocumentAccessMode.ReadWrite);
        return document;
    }

    private static ExcelDocument CreateFromUnifiedOptions(string? path, Stream? destination, ExcelCreateOptions options) {
        if (options.Template != null && options.TemplateStream != null)
            throw new ArgumentException("Choose a template path or a template stream.", nameof(options));
        if (options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose && path == null && destination == null)
            throw new ArgumentException("SaveOnDispose requires an associated destination.", nameof(options));
        if (options.FileConflict == OfficeFileConflictPolicy.Rename)
            throw new ArgumentException("A created workbook keeps its path, so FileConflict cannot be Rename.", nameof(options));
        if (path != null && options.FileConflict == OfficeFileConflictPolicy.Fail && File.Exists(path))
            throw new IOException($"The destination '{path}' already exists.");
        ExcelDocument document;
        var loadOptions = new ExcelLoadOptions {
            AccessMode = OfficeDocumentAccessMode.ReadWrite,
            PersistenceMode = OfficeDocumentPersistenceMode.Explicit,
            PackageOptions = options.PackageOptions
        };
        if (options.Template != null) {
            using var source = File.OpenRead(options.Template);
            document = Load(source, loadOptions);
        } else {
            document = Load(options.TemplateStream ?? throw new ArgumentException("A template is required.", nameof(options)), loadOptions);
        }
        try {
            document.ApplyCreateDocumentType(path, options.DocumentType);
            if (options.Theme != null) document.ApplyTheme(options.Theme);
            if (options.FirstSheetName != null && document.Sheets.Count == 0) document.AddSheet(options.FirstSheetName);
            document.FilePath = path;
            document._sourceStream = destination;
            document._persistenceMode = options.PersistenceMode;
            bool saveOnDispose = options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose;
            document._copyPackageToSourceOnDispose = saveOnDispose && destination != null;
            document._copyPackageToFilePathOnDispose = saveOnDispose && path != null;
            return document;
        } catch {
            document.Dispose();
            throw;
        }
    }

    /// <summary>A known destination extension decides the type on save; other output takes the requested type, kept macro-enabled while VBA is present.</summary>
    private void ApplyCreateDocumentType(string? path, ExcelDocumentType documentType) {
        if (CreatedDocumentTypeOf(path).HasValue) return;
        if (TryReadDeferredDocumentType(out ExcelDocumentType current, out bool macros)) {
            ExcelDocumentType wanted = KeepVbaDocumentType(documentType, macros);
            if (current == wanted) return;
            ChangeOwnedSpreadsheetDocumentType(wanted);
            return;
        }
        ChangeOpenSpreadsheetDocumentType(documentType);
    }

    private static ExcelDocumentType KeepVbaDocumentType(ExcelDocumentType target, bool hasMacros) => hasMacros ? target switch {
        ExcelDocumentType.Workbook => ExcelDocumentType.MacroEnabledWorkbook,
        ExcelDocumentType.Template => ExcelDocumentType.MacroEnabledTemplate,
        _ => target
    } : target;

    private string? ResolveSavePassword(ExcelSaveOptions? options) =>
        options == null ? _loadedPassword : options.ResolvePassword(_loadedPassword);

    private static ExcelFileFormat ResolvePathFormat(string path) =>
        ExcelDocumentLoadRouting.HasLegacyXlsExtension(path) ? ExcelFileFormat.Xls
        : ExcelDocumentLoadRouting.HasXlsbExtension(path) ? ExcelFileFormat.Xlsb : ExcelFileFormat.Xlsx;

    private async Task SaveEncryptedFileAsync(string path, string password, ExcelSaveOptions? options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        EnsureDestinationFileWritable(path);
        EnsureDirectoryWritable(path);
        ExcelFileFormat format = ResolvePathFormat(path);
        if (format == ExcelFileFormat.Xlsx) AlignSpreadsheetDocumentTypeWithFilePath(path);
        using var stage = new MemoryStream();
        SaveEncrypted(stage, password, format, options, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        await CommitPreparedPackageToFileAsync(path, stage.ToArray(), options, cancellationToken).ConfigureAwait(false);
        FilePath = path;
        _loadedPassword = password;
        DisableImplicitPersistenceAfterEncryptedSave();
    }
}
