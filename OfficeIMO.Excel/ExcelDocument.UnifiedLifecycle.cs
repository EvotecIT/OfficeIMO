using DocumentFormat.OpenXml;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Excel;

public partial class ExcelDocument {
    /// <summary>Loads a workbook with cancellation during native XLSB record projection.</summary>
    public static ExcelDocument Load(string path, ExcelLoadOptions? options, CancellationToken cancellationToken) {
        ExcelLoadOptions settings = (options ?? new ExcelLoadOptions()).Snapshot();
        settings.LoadCancellationToken = cancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        return CompleteCancellableLoad(Load(path, settings), cancellationToken);
    }

    /// <summary>Loads a caller-owned stream with cancellation during native XLSB record projection.</summary>
    public static ExcelDocument Load(Stream stream, ExcelLoadOptions? options, CancellationToken cancellationToken) {
        ExcelLoadOptions settings = (options ?? new ExcelLoadOptions()).Snapshot();
        settings.LoadCancellationToken = cancellationToken;
        cancellationToken.ThrowIfCancellationRequested();
        return CompleteCancellableLoad(Load(stream, settings), cancellationToken);
    }

    // Only take ownership of a complete, stable ZIP snapshot. Other formats and size failures use
    // the stream path so its native probes, input-limit checks and diagnostic rules still apply.
    internal static ExcelDocument? TryLoadOwnedReadOnlyZipSnapshot(
        byte[] bytes, ExcelLoadOptions options, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (options.AccessMode != DocumentAccessMode.ReadOnly || options.Password != null
            || !ExcelDocumentLoadRouting.HasZipSignature(bytes) || bytes.LongLength > ResolveInputLimit(options)) {
            return null;
        }

        ExcelLoadOptions settings = options.Snapshot();
        settings.LoadCancellationToken = cancellationToken;
        return CompleteCancellableLoad(LoadFromByteArray(bytes, settings, filePath: null), cancellationToken);
    }

    private static ExcelDocument CompleteCancellableLoad(ExcelDocument document, CancellationToken cancellationToken) {
        try { cancellationToken.ThrowIfCancellationRequested(); return document; }
        catch {
            // Cancelling a load must not save a partially loaded workbook during disposal.
            document._persistenceMode = DocumentPersistenceMode.Explicit;
            document._copyPackageToSourceOnDispose = false;
            document._copyPackageToFilePathOnDispose = false;
            document.Dispose();
            throw;
        }
    }

    private string? _loadedPassword;

    private static ExcelDocument AssociateEncryptedWorkbook(ExcelDocument document, string? path, string password, Stream? source = null, ExcelLoadOptions? options = null) {
        try {
            if (source != null) OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(source,
                options?.PersistenceMode ?? DocumentPersistenceMode.Explicit, nameof(source));
        } catch { document.Dispose(); throw; }
        document.FilePath = path;
        document._loadedPassword = password;
        document._persistenceMode = options?.PersistenceMode ?? DocumentPersistenceMode.Explicit;
        if (source != null) document._sourceStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(source, DocumentAccessMode.ReadWrite);
        return document;
    }

    private static ExcelDocument CreateFromUnifiedOptions(string? path, Stream? destination, ExcelCreateOptions options) {
        if (options.Template != null && options.TemplateStream != null)
            throw new ArgumentException("Choose a template path or a template stream.", nameof(options));
        if (options.PersistenceMode == DocumentPersistenceMode.SaveOnDispose && path == null && destination == null)
            throw new ArgumentException("SaveOnDispose requires an associated destination.", nameof(options));
        if (path != null && !options.Overwrite && File.Exists(path))
            throw new IOException($"The destination '{path}' already exists.");
        ExcelDocument document;
        var loadOptions = new ExcelLoadOptions {
            AccessMode = DocumentAccessMode.ReadWrite,
            PersistenceMode = DocumentPersistenceMode.Explicit,
            OpenSettings = options.OpenSettings
        };
        if (options.Template != null) {
            using var source = File.OpenRead(options.Template);
            document = Load(source, loadOptions);
        } else {
            document = Load(options.TemplateStream ?? throw new ArgumentException("A template is required.", nameof(options)), loadOptions);
        }
        document.ApplyCreateDocumentType(path, options.DocumentType);
        if (options.Theme != null) {
            document.ApplyTheme(options.Theme);
        }
        document.FilePath = path;
        document._sourceStream = destination;
        document._persistenceMode = options.PersistenceMode;
        bool saveOnDispose = options.PersistenceMode == DocumentPersistenceMode.SaveOnDispose;
        document._copyPackageToSourceOnDispose = saveOnDispose && destination != null;
        document._copyPackageToFilePathOnDispose = saveOnDispose && path != null;
        if (options.FirstSheetName != null && document.Sheets.Count == 0) document.AddSheet(options.FirstSheetName);
        return document;
    }

    /// <summary>A known destination extension decides the type on save; other output takes the requested type, kept macro-enabled while VBA is present.</summary>
    private void ApplyCreateDocumentType(string? path, ExcelDocumentType documentType) {
        if (ResolveSpreadsheetDocumentType(path).HasValue) return;
        if (TryReadDeferredDocumentType(out ExcelDocumentType current, out bool macros)) {
            ExcelDocumentType wanted = documentType;
            if (macros && wanted == ExcelDocumentType.Workbook) wanted = ExcelDocumentType.MacroEnabledWorkbook;
            if (macros && wanted == ExcelDocumentType.Template) wanted = ExcelDocumentType.MacroEnabledTemplate;
            if (current == wanted || TryEditOwnedPackage((package, workbookPartName) => {
                string? contentType = CreatedMainContentType(wanted);
                if (contentType == null) return false;
                package.SetOverride(workbookPartName, contentType);
                return true;
            }, canRewriteAsTabular: true)) return;
        }
        SpreadsheetDocumentType target = documentType.ToOpenXml();
        if (HasMacros && target == SpreadsheetDocumentType.Workbook) target = SpreadsheetDocumentType.MacroEnabledWorkbook;
        if (HasMacros && target == SpreadsheetDocumentType.Template) target = SpreadsheetDocumentType.MacroEnabledTemplate;
        if (_spreadSheetDocument.DocumentType == target) return;
        ChangeSpreadsheetDocumentType(target);
        MarkPackageDirty();
    }

    private string? ResolveSavePassword(ExcelSaveOptions? options) =>
        options == null ? _loadedPassword : options.ResolvePassword(_loadedPassword);

    /// <summary>Encodes the workbook using one native-output options bag.</summary>
    public byte[] ToBytes(ExcelSaveOptions? options = null) {
        using var stream = new MemoryStream();
        Save(stream, options);
        return stream.ToArray();
    }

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
        SaveEncrypted(stage, password, format, options);
        cancellationToken.ThrowIfCancellationRequested();
        await OfficeFileCommit.WriteAllBytesAsync(path, stage.ToArray(), cancellationToken: cancellationToken).ConfigureAwait(false);
        FilePath = path;
        _loadedPassword = password;
        DisableImplicitPersistenceAfterEncryptedSave();
    }
}
