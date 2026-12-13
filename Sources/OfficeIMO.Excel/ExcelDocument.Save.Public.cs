using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        /// <summary>Opens the associated workbook in the operating system's registered application.</summary>
        public void OpenInApplication(string? filePath = null) {
            string? target = string.IsNullOrEmpty(filePath) ? FilePath : filePath;
            if (string.IsNullOrEmpty(target)) {
                throw new InvalidOperationException("The workbook has no associated file path.");
            }
            OfficeFileLauncher.Open(target!);
        }

        /// <summary>
        /// Performs a safety preflight across all worksheets to reduce the likelihood of Excel prompting
        /// for repairs on open. It removes empty containers (Hyperlinks/MergeCells), drops orphaned drawing
        /// and header/footer references, and cleans up invalid table references.
        /// </summary>
        public void PreflightWorkbook() {
            MaterializePendingDirectCellValueSheetIfNeeded();
            PreflightWorkbook(Sheets);
            _requiresSavePreflight = false;
        }

        private void PreflightWorkbook(IEnumerable<ExcelSheet> sheets, bool saveWorksheets = true) {
            foreach (var sheet in sheets) {
                sheet.Preflight(saveWorksheets);
            }
            CleanupWorkbookViewArtifacts(save: true);
            CleanupStyleAndSharedStringArtifacts(save: true);
            CleanupCalculationArtifacts(save: true);
            CleanupDefinedNameArtifacts(includeAggressiveRepairs: false, save: true);
        }

        private static void EnsureDirectoryWritable(string path) {
            if (string.IsNullOrWhiteSpace(path)) {
                return;
            }

            var directory = Path.GetDirectoryName(Path.GetFullPath(path));
            if (string.IsNullOrEmpty(directory)) {
                return;
            }

            if (!Directory.Exists(directory)) {
                Directory.CreateDirectory(directory);
                return;
            }

            var directoryInfo = new DirectoryInfo(directory);
            if (directoryInfo.Attributes.HasFlag(FileAttributes.ReadOnly)) {
                throw new IOException($"Failed to save to '{path}'. The directory is read-only.");
            }
        }

        private void EnsureDestinationFileWritable(string path) {
            // The .xlt, .xla, .xlm and .xlw refusal explains the binary limits itself.
            if (!ExcelDocumentLoadRouting.HasLegacyBinaryExcelExtension(path)) OfficeDestinationFormat.RequireOwn(path, "Excel", WritableFormats, FilePath);
            if (File.Exists(path) && new FileInfo(path).IsReadOnly) {
                throw new IOException($"Failed to save to '{path}'. The file is read-only.");
            }
        }

        /// <summary>Checks that the workbook can be saved, then drops external links no formula uses any more.</summary>
        private void BeginSave() {
            if (FileOpenAccess == FileAccess.Read) {
                throw new InvalidOperationException("The workbook is read-only and cannot be saved.");
            }
            RemoveUnusedExternalLinks();
        }

        /// <summary>
        /// Saves the document without opening it.
        /// </summary>
        /// <param name="filePath">Path to save to.</param>
        public void Save(string filePath) {
            SaveFile(filePath, options: null);
        }

        /// <summary>Saves the document with typed options and no positional Boolean.</summary>
        /// <param name="filePath">Path to save to.</param>
        /// <param name="options">Optional save policy settings.</param>
        public void Save(string filePath, ExcelSaveOptions? options) {
            SaveFile(filePath, options);
        }

        private void SaveFile(string? filePath, ExcelSaveOptions? options) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            SaveFileCore(filePath, options);
            signatures.Complete();
        }

        private void SaveFileCore(string? filePath, ExcelSaveOptions? options) {
            options = CopyForSave(options);
            if ((string.IsNullOrEmpty(filePath) ? FilePath : filePath) is { Length: > 0 } known) SaveConflictPolicy(options, known);
            BeginSave();
            if (string.IsNullOrEmpty(filePath) && string.IsNullOrEmpty(FilePath)) {
                if (_sourceStream != null) {
                    Save(_sourceStream, options);
                    return;
                }

                throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call Save(Stream).");
            }
            if (SavesStrict(options, string.IsNullOrEmpty(filePath) ? FilePath : filePath)) {
                SaveStrictToFile(filePath, options ?? new ExcelSaveOptions());
                return;
            }

            string path = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call Save(Stream).");
            if (ResolveSavePassword(options) is string password) {
                SaveEncrypted(path, password, options);
                _loadedPassword = password;
                return;
            }
            EnsureEarlyBiffOutputPath(path);
            bool saveCompleted = true;
            try {
            var originalFilePath = FilePath;
            EnsureLegacyXlsSaveDoesNotDropImportedContent(
                options,
                preserveLinkedVbaProject: ExcelDocumentLoadRouting.HasLegacyXlsExtension(path),
                preserveNativeRecords: ExcelDocumentLoadRouting.HasLegacyXlsExtension(path));
            EnsureLegacyBinaryExcelSaveTargetSupported(path, allowNativeXls: true, options);
            EnsureXlsbFileTargetSupported(path, options);

            // Ensure target directory is writable
            EnsureDestinationFileWritable(path);
            EnsureDirectoryWritable(path);

            OpenDeferredPackageForBinaryTarget(IsBinaryWorkbookPath(path), ExcelDocumentLoadRouting.HasXlsbExtension(path));
            if (TrySaveUnchangedXlsbToFile(path, options)) {
                return;
            }

            if (TrySaveNativeLegacyXlsToFile(path, options)) {
                return;
            }

            if (TryWriteDeferredPackageToFile(path, options)) {
                return;
            }

            AlignSpreadsheetDocumentTypeWithFilePath(path);

            if (TrySaveFileBackedPackageToFile(path, options, CancellationToken.None)) {
                return;
            }

            if (TrySaveDirectDataSetPackageToFile(path, options, CancellationToken.None, out _)) {
                return;
            }

            PrepareCellValueBuffersForExtendedSave(options);
            bool preferExtendedPackageWriter = _materializedDirectDataSetFastSaveModel != null;
            Stopwatch? saveStageWatch = Execution.OnTiming == null ? null : Stopwatch.StartNew();
            PrepareWorkbookForSave(options, skipDirectFastSaveSheetPreparation: preferExtendedPackageWriter, fastWritersReadWorksheets: true);
            ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbook");

            string? extendedPackageSkipReason = null;
            if (preferExtendedPackageWriter
                && TrySaveWithExtendedPackageToFile(path, options, out extendedPackageSkipReason)) {
                return;
            }

            if (preferExtendedPackageWriter) {
                MaterializeDirectDataSetFastSaveModelIfNeeded();
                PrepareWorkbookForSave(options, fastWritersReadWorksheets: true);
                ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbookFallback");
            }

            if (TrySaveWithSimplePackageToFile(path, options, out string? fastPackageSkipReason, alreadyPrepared: true)) {
                return;
            }

            if (!preferExtendedPackageWriter
                && TrySaveWithExtendedPackageToFile(path, options, out extendedPackageSkipReason)) {
                return;
            }

            if (TrySaveSplicedPackageToFile(path, options, extendedPackageSkipReason ?? fastPackageSkipReason)) {
                return;
            }

            var payload = PreparePackageForSave(options);
            try {
                var finalizedBytes = FinalizePackageBytes(payload, options);
                ThrowIfOpenXmlValidationFails(finalizedBytes, options);
                CommitPreparedPackageToFile(path, finalizedBytes, options);
                ReloadFromBytes(finalizedBytes);
                FilePath = path;
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(extendedPackageSkipReason ?? fastPackageSkipReason);
            } catch {
                TryRestoreDocumentState(payload);
                FilePath = originalFilePath;
                throw;
            }
                    } catch { saveCompleted = false; throw; }
            finally { if (saveCompleted) _loadedPassword = null; }
        }

        /// <summary>
        /// Saves the workbook with password-to-open encryption selected by its destination extension.
        /// XLSX/XLSM use Office package encryption, XLSB encrypts a native BIFF12 package, and XLS uses RC4 with CryptoAPI retained for protected auxiliary entries.
        /// Password-bearing Load retains encrypted persistence for its associated destination, including SaveOnDispose.
        /// </summary>
        /// <param name="filePath">Destination path. When empty, uses the original <see cref="FilePath"/>.</param>
        /// <param name="password">Password used to encrypt the workbook package.</param>
        /// <param name="saveOptions">Optional save behaviors (safe defined-name repair, post-save Open XML validation).</param>
        internal void SaveEncrypted(string filePath, string password, ExcelSaveOptions? saveOptions = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(password);
            BeginSave();
            if (string.IsNullOrEmpty(filePath) && string.IsNullOrEmpty(FilePath)) {
                throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call SaveEncrypted(Stream, ...).");
            }

            string path = string.IsNullOrEmpty(filePath) ? FilePath! : filePath;
            EnsureEarlyBiffOutputPath(path);
            var originalFilePath = FilePath;
            if (TrySaveEncryptedBinaryToFile(path, password, saveOptions)) {
                signatures.Complete();
                return;
            }
            EnsureLegacyXlsSaveDoesNotDropImportedContent(saveOptions);
            EnsureLegacyBinaryEncryptedSaveTargetSupported(path);
            EnsureXlsbFileTargetSupported(path, saveOptions, allowUnchangedCopy: false);
            AlignSpreadsheetDocumentTypeWithFilePath(path);
            EnsureDestinationFileWritable(path);
            EnsureDirectoryWritable(path);

            var payload = PreparePackageForSave(saveOptions, prepareForEncryption: true);
            try {
                var finalizedBytes = FinalizePackageBytes(payload, saveOptions);
                ThrowIfOpenXmlValidationFails(finalizedBytes, saveOptions);
                var encryptedBytes = OfficeEncryption.EncryptPackage(finalizedBytes, password);
                CommitPreparedPackageToFile(path, encryptedBytes, saveOptions);
                ReloadFromBytes(finalizedBytes);
                FilePath = path;
                DisableImplicitPersistenceAfterEncryptedSave();
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("Encrypted saves use the standard package finalization path.");
            } catch {
                TryRestoreDocumentState(payload);
                FilePath = originalFilePath;
                throw;
            }
            signatures.Complete();
        }

        /// <summary>
        /// Saves the document without opening it.
        /// </summary>
        public void Save() {
            Save(options: null);
        }

        /// <summary>Saves to the associated destination with optional save settings.</summary>
        public void Save(ExcelSaveOptions? options) {
            if (string.IsNullOrEmpty(FilePath) && _sourceStream != null) {
                Save(_sourceStream, options);
            } else {
                SaveFile(FilePath, options);
            }
        }



        /// <summary>
        /// Asynchronously saves the document.
        /// </summary>
        /// <param name="filePath">Optional path to save to.</param>
        /// <param name="options">Optional save policy settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>A task representing the asynchronous operation.</returns>
        private async Task SaveFileAsyncCore(string? filePath, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            options = CopyForSave(options);
            if ((string.IsNullOrEmpty(filePath) ? FilePath : filePath) is { Length: > 0 } known) SaveConflictPolicy(options, known);
            BeginSave();
            if (string.IsNullOrEmpty(filePath) && string.IsNullOrEmpty(FilePath)) {
                if (_sourceStream != null) {
                    await SaveAsync(_sourceStream, options, cancellationToken).ConfigureAwait(false);
                    return;
                }

                throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call Save(Stream).");
            }
            if (SavesStrict(options, string.IsNullOrEmpty(filePath) ? FilePath : filePath)) {
                cancellationToken.ThrowIfCancellationRequested();
                SaveStrictToFile(filePath, options ?? new ExcelSaveOptions());
                return;
            }

            string target = (string.IsNullOrEmpty(filePath) ? FilePath : filePath)
                ?? throw new InvalidOperationException("This workbook is not associated with a file path. Provide a file path or call Save(Stream).");
            EnsureEarlyBiffOutputPath(target);
            if (ResolveSavePassword(options) is string password) {
                await SaveEncryptedFileAsync(target, password, options, cancellationToken).ConfigureAwait(false);
                return;
            }
            bool saveCompleted = true;
            try {
            var originalFilePath = FilePath;
            EnsureLegacyXlsSaveDoesNotDropImportedContent(
                options,
                preserveLinkedVbaProject: ExcelDocumentLoadRouting.HasLegacyXlsExtension(target),
                preserveNativeRecords: ExcelDocumentLoadRouting.HasLegacyXlsExtension(target));
            EnsureLegacyBinaryExcelSaveTargetSupported(target, allowNativeXls: true, options);
            EnsureXlsbFileTargetSupported(target, options);
            EnsureDestinationFileWritable(target);
            EnsureDirectoryWritable(target);

            OpenDeferredPackageForBinaryTarget(IsBinaryWorkbookPath(target), ExcelDocumentLoadRouting.HasXlsbExtension(target));
            if (await TrySaveUnchangedXlsbToFileAsync(target, options, cancellationToken).ConfigureAwait(false)) {
                return;
            }

            if (await TrySaveNativeLegacyXlsToFileAsync(target, options, cancellationToken).ConfigureAwait(false)) {
                return;
            }

            if (TryWriteDeferredPackageToFile(target, options, cancellationToken)) {
                return;
            }

            AlignSpreadsheetDocumentTypeWithFilePath(target);

            if (TrySaveFileBackedPackageToFile(target, options, cancellationToken)) {
                return;
            }

            if (TrySaveDirectDataSetPackageToFile(target, options, cancellationToken, out _)) {
                return;
            }

            cancellationToken.ThrowIfCancellationRequested();
            PrepareCellValueBuffersForExtendedSave(options);
            bool preferExtendedPackageWriter = _materializedDirectDataSetFastSaveModel != null;
            Stopwatch? saveStageWatch = Execution.OnTiming == null ? null : Stopwatch.StartNew();
            PrepareWorkbookForSave(options, skipDirectFastSaveSheetPreparation: preferExtendedPackageWriter, fastWritersReadWorksheets: true);
            ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbook");

            string? extendedPackageSkipReason = null;
            if (preferExtendedPackageWriter
                && TrySaveWithExtendedPackageToFile(target, options, out extendedPackageSkipReason, cancellationToken)) {
                return;
            }

            if (preferExtendedPackageWriter) {
                MaterializeDirectDataSetFastSaveModelIfNeeded();
                PrepareWorkbookForSave(options, fastWritersReadWorksheets: true);
                ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbookFallback");
            }

            if (TrySaveWithSimplePackageToFile(target, options, out string? fastPackageSkipReason, cancellationToken, alreadyPrepared: true)) {
                return;
            }

            if (!preferExtendedPackageWriter
                && TrySaveWithExtendedPackageToFile(target, options, out extendedPackageSkipReason, cancellationToken)) {
                return;
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (TrySaveSplicedPackageToFile(target, options, extendedPackageSkipReason ?? fastPackageSkipReason)) {
                return;
            }

            var payload = PreparePackageForSave(options);
            try {
                var finalizedBytes = FinalizePackageBytes(payload, options);
                ThrowIfOpenXmlValidationFails(finalizedBytes, options);
                await CommitPreparedPackageToFileAsync(target, finalizedBytes, options, cancellationToken).ConfigureAwait(false);
                ReloadFromBytes(finalizedBytes);
                FilePath = target;
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(extendedPackageSkipReason ?? fastPackageSkipReason);
            } catch {
                TryRestoreDocumentState(payload);
                FilePath = originalFilePath;
                throw;
            }
                    } catch { saveCompleted = false; throw; }
            finally { if (saveCompleted) _loadedPassword = null; }
        }

        /// <summary>Encodes the workbook in the selected physical format.</summary>
        internal byte[] ToBytes(ExcelFileFormat format, ExcelSaveOptions? options = null) {
            ExcelSaveOptions settings = options?.Clone() ?? new ExcelSaveOptions();
            settings.Format = format;
            return ToBytes(settings);
        }



        /// <summary>
        /// Saves the document into a writable stream as XLSX.
        /// </summary>
        /// <param name="destination">Writable stream that receives the Excel package content.</param>
        public void Save(Stream destination) {
            Save(destination, (ExcelSaveOptions?)null);
        }

        /// <summary>
        /// Saves the document into a writable stream with optional robustness options.
        /// </summary>
        /// <param name="destination">Writable stream that receives the Excel package content.</param>
        /// <param name="options">Optional save behaviors (safe defined-name repair, post-save Open XML validation).</param>
        public void Save(Stream destination, ExcelSaveOptions? options) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            options = CopyForSave(options);
            if (SavesStrict(options)) SaveStrictToStream(destination, options ?? new ExcelSaveOptions());
            else if (ResolveSavePassword(options) is string password) SaveEncrypted(destination, password, options?.Format ?? ExcelFileFormat.Xlsx, options);
            else Save(destination, options?.Format ?? ExcelFileFormat.Xlsx, options);
            signatures.Complete();
        }

        /// <summary>Saves the workbook to a stream in the explicitly selected physical format.</summary>
        /// <param name="destination">Writable destination stream. This one-time save does not change the associated destination.</param>
        /// <param name="format">Physical XLSX, XLS, or XLSB format.</param>
        /// <param name="options">Optional save settings.</param>
        internal void Save(Stream destination, ExcelFileFormat format, ExcelSaveOptions? options = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            SaveToStreamCore(destination, format, options);
            if (destination.CanSeek) {
                EnsureWithinOutputLimit(destination.Length, options);
                destination.Seek(0, SeekOrigin.Begin);
            }
            signatures.Complete();
        }

        /// <summary>The checked copy one save works on, so a caller can reuse or change its options while the save runs.</summary>
        private static ExcelSaveOptions? CopyForSave(ExcelSaveOptions? options) {
            ExcelSaveOptions? copy = options?.Clone();
            copy?.Validate();
            return copy;
        }

        // The direct package writers bound their writes to a seekable destination, and a prepared package is checked before
        // writing. A forward-only one cannot be, so its writes are counted, whichever package writer produces them.
        private static Stream LimitForwardOnlyOutput(Stream destination, ExcelSaveOptions? options) =>
            destination.CanSeek
                ? destination
                : new OfficeLimitedWriteStream(destination, (options ?? DefaultSaveOptions).MaxOutputBytes, leaveOpen: true);

        /// <summary>Bounds what the native binary writers put into a seekable destination, which the limited stream keeps seekable.</summary>
        private static Stream LimitNativeOutput(Stream destination, ExcelSaveOptions? options) =>
            destination is OfficeLimitedWriteStream
                ? destination
                : new OfficeLimitedWriteStream(destination, (options ?? DefaultSaveOptions).MaxOutputBytes, leaveOpen: true, seekable: true);

        private void SaveToStreamCore(Stream destination, ExcelFileFormat format, ExcelSaveOptions? options) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
            EnsureEarlyBiffOutputStream(destination, format);
            EnsureXlsbStreamTargetSupported(format, options);
            BeginSave();
            EnsureLegacyXlsSaveDoesNotDropImportedContent(
                options,
                preserveLinkedVbaProject: format == ExcelFileFormat.Xls,
                preserveNativeRecords: format == ExcelFileFormat.Xls);

            destination = LimitForwardOnlyOutput(destination, options);
            if (OfficeIMO.Core.Internal.OfficeRuntime.IsNetFramework && !destination.CanSeek) {
                SaveNonSeekableFrameworkDestination(destination, format, options);
                return;
            }

            if (format == ExcelFileFormat.Xlsb
                && TryPrepareOwnedXlsbCreation(destination, options, CancellationToken.None, out ArraySegment<byte> native)) {
                EnsureWithinOutputLimit(native.Count, options);
                destination.Write(native.Array!, native.Offset, native.Count);
                destination.Flush();
                LastSaveDiagnostics = ExcelSaveDiagnostics.NativeBinaryDirectPackage();
                return;
            }

            OpenDeferredPackageForBinaryTarget(format is ExcelFileFormat.Xls or ExcelFileFormat.Xlsb, format == ExcelFileFormat.Xlsb);
            if (TrySaveUnchangedXlsbToStream(LimitNativeOutput(destination, options), format, options)) {
                return;
            }

            if (TrySaveNativeLegacyXlsToStream(destination, format, options)) {
                return;
            }

            if (TryWriteUnchangedPackageToStream(destination, options)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.UnchangedPackage();
                return;
            }

            if (TryWriteDeferredPackageToStream(destination, options)) {
                return;
            }

            if (TryWritePropertiesOnlyPackage(destination, options)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.UnchangedPackage();
                return;
            }

            if (TryWriteDirectDataSetPackage(destination, options, updateDocumentState: true, CancellationToken.None, out _)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.DirectDataSetPackage();
                return;
            }

            PrepareCellValueBuffersForExtendedSave(options);
            bool preferExtendedPackageWriter = _materializedDirectDataSetFastSaveModel != null;
            Stopwatch? saveStageWatch = Execution.OnTiming == null ? null : Stopwatch.StartNew();
            PrepareWorkbookForSave(options, skipDirectFastSaveSheetPreparation: preferExtendedPackageWriter, fastWritersReadWorksheets: true);
            ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbook");

            string? extendedPackageSkipReason = null;
            if (preferExtendedPackageWriter
                && TryWriteExtendedWorkbookPackage(destination, options, updateDocumentState: true, out extendedPackageSkipReason)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.ExtendedPackage();
                return;
            }

            if (preferExtendedPackageWriter) {
                MaterializeDirectDataSetFastSaveModelIfNeeded();
                PrepareWorkbookForSave(options, fastWritersReadWorksheets: true);
                ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbookFallback");
            }

            if (TryWriteSimpleWorkbookPackage(destination, options, updateDocumentState: true, out string? fastPackageSkipReason)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.SimplePackage();
                return;
            }

            if (!preferExtendedPackageWriter
                && TryWriteExtendedWorkbookPackage(destination, options, updateDocumentState: true, out extendedPackageSkipReason)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.ExtendedPackage();
                return;
            }

            if (TryWriteSplicedPackage(destination, options)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(extendedPackageSkipReason ?? fastPackageSkipReason);
                return;
            }

            var payload = PreparePackageForSave(options, closeDocument: false);
            try {
                var finalizedBytes = FinalizePackageBytes(payload, options);
                ThrowIfOpenXmlValidationFails(finalizedBytes, options);
                PrepareDestinationStreamForWrite(destination);
                destination.Write(finalizedBytes, 0, finalizedBytes.Length);
                try { destination.Flush(); } catch (NotSupportedException) { }
                MarkPackageClean(finalizedBytes);
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(extendedPackageSkipReason ?? fastPackageSkipReason);
            } catch {
                TryRestoreDocumentState(payload);
                throw;
            }
        }

        /// <summary>
        /// Saves the workbook as a password-encrypted Office Open XML package to a stream.
        /// Use the format overload for native XLS or XLSB output. Encrypting the associated stream disables implicit persistence unless the workbook retains a password.
        /// </summary>
        /// <param name="destination">Writable stream that receives the encrypted workbook.</param>
        /// <param name="password">Password used to encrypt the workbook package.</param>
        /// <param name="saveOptions">Optional save behaviors (safe defined-name repair, post-save Open XML validation).</param>
        internal void SaveEncrypted(Stream destination, string password, ExcelSaveOptions? saveOptions = null) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            ArgumentNullException.ThrowIfNull(destination);
            ArgumentNullException.ThrowIfNull(password);
            if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
            EnsureEarlyBiffOutputStream(destination, ExcelFileFormat.Xlsx);
            BeginSave();
            EnsureLegacyXlsSaveDoesNotDropImportedContent(saveOptions);
            EnsureXlsbStringStorageSupported(isXlsbTarget: false, saveOptions);

            if (CanUseUnchangedPackageFastPath(saveOptions) && _unchangedPackageBytes != null) {
                ThrowIfPackageMaterializationExceedsLimit(_unchangedPackageBytes.LongLength, saveOptions);
                WriteEncryptedWorkbookToStream(destination, OfficeEncryption.EncryptPackage(_unchangedPackageBytes, password), saveOptions);
                LastSaveDiagnostics = ExcelSaveDiagnostics.UnchangedPackage();
                signatures.Complete();
                return;
            }

            var payload = PreparePackageForSave(saveOptions, closeDocument: false, prepareForEncryption: true);
            try {
                var finalizedBytes = FinalizePackageBytes(payload, saveOptions);
                ThrowIfOpenXmlValidationFails(finalizedBytes, saveOptions);
                WriteEncryptedWorkbookToStream(destination, OfficeEncryption.EncryptPackage(finalizedBytes, password), saveOptions);
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard("Encrypted saves use the standard package finalization path.");
            } catch {
                TryRestoreDocumentState(payload);
                throw;
            }
            signatures.Complete();
        }

        /// <summary>
        /// Asynchronously saves the document into a writable stream.
        /// </summary>
        /// <param name="destination">Writable stream that receives the Excel package content.</param>
        /// <param name="cancellationToken">Cancels the asynchronous save work.</param>
        public Task SaveAsync(Stream destination, CancellationToken cancellationToken = default) {
            return SaveAsync(destination, (ExcelSaveOptions?)null, cancellationToken);
        }

        /// <summary>
        /// Asynchronously saves the document into a writable stream with optional robustness options.
        /// </summary>
        /// <param name="destination">Writable stream that receives the Excel package content.</param>
        /// <param name="options">Optional save behaviors (safe defined-name repair, post-save Open XML validation).</param>
        /// <param name="cancellationToken">Cancels the asynchronous save work.</param>
        public async Task SaveAsync(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            options = CopyForSave(options);
            await SaveToStreamAsync(destination, options, cancellationToken).ConfigureAwait(false);
            signatures.Complete();
        }

        private Task SaveToStreamAsync(Stream destination, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (SavesStrict(options)) {
                cancellationToken.ThrowIfCancellationRequested();
                using var staging = new MemoryStream();
                SaveStrictToStream(staging, options ?? new ExcelSaveOptions());
                return OfficeStreamWriter.WriteAllBytesAsync(destination, staging.ToArray(), cancellationToken);
            }
            if (ResolveSavePassword(options) is string password) {
                cancellationToken.ThrowIfCancellationRequested();
                ExcelFileFormat format = options?.Format ?? ExcelFileFormat.Xlsx;
                EnsureEarlyBiffOutputStream(destination, format);
                using var staging = new MemoryStream();
                SaveEncrypted(staging, password, format, options);
                return OfficeStreamWriter.WriteAllBytesAsync(destination, staging.ToArray(), cancellationToken,
                    beforeWrite: () => DisableImplicitPersistenceAfterEncryptedSave(destination));
            }
            return SaveAsync(destination, options?.Format ?? ExcelFileFormat.Xlsx, options, cancellationToken);
        }

        /// <summary>Asynchronously saves the workbook to a stream in the selected physical format.</summary>
        /// <param name="destination">Writable destination stream.</param>
        /// <param name="format">Physical XLSX or XLS format.</param>
        /// <param name="options">Optional save settings.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        internal async Task SaveAsync(Stream destination, ExcelFileFormat format, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            await SaveToStreamAsyncCore(destination, format, options, cancellationToken).ConfigureAwait(false);
            if (destination.CanSeek) {
                EnsureWithinOutputLimit(destination.Length, options);
                destination.Seek(0, SeekOrigin.Begin);
            }
            signatures.Complete();
        }

        private async Task SaveToStreamAsyncCore(Stream destination, ExcelFileFormat format, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            ArgumentNullException.ThrowIfNull(destination);
            if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
            EnsureEarlyBiffOutputStream(destination, format);
            EnsureXlsbStreamTargetSupported(format, options);
            BeginSave();
            EnsureLegacyXlsSaveDoesNotDropImportedContent(
                options,
                preserveLinkedVbaProject: format == ExcelFileFormat.Xls,
                preserveNativeRecords: format == ExcelFileFormat.Xls);

            destination = LimitForwardOnlyOutput(destination, options);
            if (OfficeIMO.Core.Internal.OfficeRuntime.IsNetFramework && !destination.CanSeek) {
                await SaveNonSeekableFrameworkDestinationAsync(destination, format, options, cancellationToken).ConfigureAwait(false);
                return;
            }

            if (format == ExcelFileFormat.Xlsb
                && TryPrepareOwnedXlsbCreation(destination, options, cancellationToken, out ArraySegment<byte> native)) {
                EnsureWithinOutputLimit(native.Count, options);
                await destination.WriteAsync(native.Array!, native.Offset, native.Count, cancellationToken).ConfigureAwait(false);
                await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
                LastSaveDiagnostics = ExcelSaveDiagnostics.NativeBinaryDirectPackage();
                return;
            }

            OpenDeferredPackageForBinaryTarget(format is ExcelFileFormat.Xls or ExcelFileFormat.Xlsb, format == ExcelFileFormat.Xlsb);
            if (await TrySaveUnchangedXlsbToStreamAsync(LimitNativeOutput(destination, options), format, options, cancellationToken).ConfigureAwait(false)) {
                return;
            }

            if (await TrySaveNativeLegacyXlsToStreamAsync(destination, format, options, cancellationToken).ConfigureAwait(false)) {
                return;
            }

            if (await TryWriteUnchangedPackageToStreamAsync(destination, options, cancellationToken).ConfigureAwait(false)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.UnchangedPackage();
                return;
            }

            if (await TryWriteDeferredPackageToStreamAsync(destination, options, cancellationToken).ConfigureAwait(false)) {
                return;
            }

            if (TryWriteDirectDataSetPackage(destination, options, updateDocumentState: true, cancellationToken, out _)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.DirectDataSetPackage();
                return;
            }

            PrepareCellValueBuffersForExtendedSave(options);
            bool preferExtendedPackageWriter = _materializedDirectDataSetFastSaveModel != null;
            Stopwatch? saveStageWatch = Execution.OnTiming == null ? null : Stopwatch.StartNew();
            PrepareWorkbookForSave(options, skipDirectFastSaveSheetPreparation: preferExtendedPackageWriter, fastWritersReadWorksheets: true);
            ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbook");
            cancellationToken.ThrowIfCancellationRequested();

            string? extendedPackageSkipReason = null;
            if (preferExtendedPackageWriter
                && TryWriteExtendedWorkbookPackage(destination, options, updateDocumentState: true, out extendedPackageSkipReason, cancellationToken)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.ExtendedPackage();
                return;
            }

            if (preferExtendedPackageWriter) {
                MaterializeDirectDataSetFastSaveModelIfNeeded();
                PrepareWorkbookForSave(options, fastWritersReadWorksheets: true);
                ReportSaveTiming(saveStageWatch, "Save.PrepareWorkbookFallback");
            }

            if (TryWriteSimpleWorkbookPackage(destination, options, updateDocumentState: true, out string? fastPackageSkipReason, cancellationToken)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.SimplePackage();
                return;
            }

            if (!preferExtendedPackageWriter
                && TryWriteExtendedWorkbookPackage(destination, options, updateDocumentState: true, out extendedPackageSkipReason, cancellationToken)) {
                LastSaveDiagnostics = ExcelSaveDiagnostics.ExtendedPackage();
                return;
            }

            cancellationToken.ThrowIfCancellationRequested();
            if (TrySplicePackage(options) is byte[] splicedPackage) {
                PrepareDestinationStreamForWrite(destination);
                await destination.WriteAsync(splicedPackage, 0, splicedPackage.Length, cancellationToken).ConfigureAwait(false);
                try { await destination.FlushAsync(cancellationToken).ConfigureAwait(false); } catch (NotSupportedException) { }
                MarkPackageClean(splicedPackage);
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(extendedPackageSkipReason ?? fastPackageSkipReason);
                return;
            }

            var payload = PreparePackageForSave(options, closeDocument: false);
            try {
                var finalizedBytes = FinalizePackageBytes(payload, options);
                ThrowIfOpenXmlValidationFails(finalizedBytes, options);
                PrepareDestinationStreamForWrite(destination);
                await destination.WriteAsync(finalizedBytes, 0, finalizedBytes.Length, cancellationToken).ConfigureAwait(false);
                try { await destination.FlushAsync(cancellationToken).ConfigureAwait(false); } catch (NotSupportedException) { }
                MarkPackageClean(finalizedBytes);
                LastSaveDiagnostics = ExcelSaveDiagnostics.Standard(extendedPackageSkipReason ?? fastPackageSkipReason);
            } catch {
                TryRestoreDocumentState(payload);
                throw;
            }
        }

        private void SaveNonSeekableFrameworkDestination(
            Stream destination,
            ExcelFileFormat format,
            ExcelSaveOptions? options) {
            using FileStream stagingFile = OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-",
                ".tmp",
                FileOptions.SequentialScan,
                out _);
            using var staging = new ExcelBoundedSeekableStream(
                stagingFile,
                ResolveTemporaryPackageLimit(options),
                leaveOpen: true);
            SaveToStreamCore(staging, format, options);
            // The staged package is complete, so its length is the output size.
            EnsureWithinOutputLimit(staging.Length, options);
            staging.Position = 0L;
            staging.CopyTo(destination, 81920);
            destination.Flush();
        }

        private async Task SaveNonSeekableFrameworkDestinationAsync(
            Stream destination,
            ExcelFileFormat format,
            ExcelSaveOptions? options,
            CancellationToken cancellationToken) {
            using FileStream stagingFile = OfficeTemporaryFile.Create(
                "OfficeIMO.Excel-",
                ".tmp",
                FileOptions.Asynchronous | FileOptions.SequentialScan,
                out _);
            using var staging = new ExcelBoundedSeekableStream(
                stagingFile,
                ResolveTemporaryPackageLimit(options),
                leaveOpen: true);
            await SaveToStreamAsyncCore(staging, format, options, cancellationToken).ConfigureAwait(false);
            // The staged package is complete, so its length is the output size.
            EnsureWithinOutputLimit(staging.Length, options);
            staging.Position = 0L;
            await staging.CopyToAsync(destination, 81920, cancellationToken).ConfigureAwait(false);
            await destination.FlushAsync(cancellationToken).ConfigureAwait(false);
        }

        private static long ResolveTemporaryPackageLimit(ExcelSaveOptions? options) {
            long? limit = options == null
                ? ExcelSaveOptions.DefaultMaxTemporaryPackageBytes
                : options.MaxTemporaryPackageBytes;
            if (limit.HasValue && limit.Value <= 0) {
                throw new ArgumentOutOfRangeException(nameof(ExcelSaveOptions.MaxTemporaryPackageBytes));
            }
            return limit ?? long.MaxValue;
        }


        /// <summary>
        /// Asynchronously saves the document.
        /// </summary>
        /// <param name="cancellationToken">Cancellation token.</param>
        public Task SaveAsync(CancellationToken cancellationToken = default) {
            return SaveAsync(options: null, cancellationToken);
        }

        /// <summary>Asynchronously saves to the associated destination with optional save settings.</summary>
        public Task SaveAsync(ExcelSaveOptions? options, CancellationToken cancellationToken = default) {
            if (string.IsNullOrEmpty(FilePath) && _sourceStream != null) {
                return SaveAsync(_sourceStream, options, cancellationToken);
            }
            return SaveFileAsync(FilePath, options, cancellationToken);
        }

        /// <summary>Asynchronously saves to a path with optional save settings.</summary>
        public Task SaveAsync(string filePath, ExcelSaveOptions? options = null, CancellationToken cancellationToken = default) {
            return SaveFileAsync(filePath, options, cancellationToken);
        }

        private async Task SaveFileAsync(string? filePath, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            using OfficeSignatureSaveGuard.Scope signatures = SignatureGuard.Begin();
            await SaveFileAsyncCore(filePath, options, cancellationToken).ConfigureAwait(false);
            signatures.Complete();
        }
    }
}
