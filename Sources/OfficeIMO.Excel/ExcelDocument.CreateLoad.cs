#pragma warning disable RS0026 // The required first parameter keeps the overloads unambiguous.
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Core.Internal;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Excel.Xlsb.Projection;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {

        private static ExcelDocumentType? ResolveSpreadsheetDocumentType(string? filePath) {
            if (string.IsNullOrWhiteSpace(filePath)) {
                return null;
            }

            return Path.GetExtension(filePath).ToLowerInvariant() switch {
                ".xlsx" => ExcelDocumentType.Workbook,
                ".xlsm" => ExcelDocumentType.MacroEnabledWorkbook,
                ".xltx" => ExcelDocumentType.Template,
                ".xltm" => ExcelDocumentType.MacroEnabledTemplate,
                ".xlam" => ExcelDocumentType.AddIn,
                _ => null
            };
        }

        private void AlignSpreadsheetDocumentTypeWithFilePath(string filePath) {
            ExcelDocumentType? target = ResolveSpreadsheetDocumentType(filePath);
            if (!target.HasValue) {
                return;
            }

            bool macroFreeTarget = target.Value == ExcelDocumentType.Workbook
                || target.Value == ExcelDocumentType.Template;
            ExcelDocumentType current = ReadOpenDocumentType();
            bool currentlyMacroEnabled = current == ExcelDocumentType.MacroEnabledWorkbook
                || current == ExcelDocumentType.MacroEnabledTemplate
                || current == ExcelDocumentType.AddIn;
            if (macroFreeTarget && HasVbaProject && currentlyMacroEnabled) {
                throw new InvalidOperationException(
                    "A workbook containing VBA cannot be saved to a macro-free .xlsx or .xltx destination. Use .xlsm/.xltm or remove the VBA project first.");
            }

            if (current != target.Value) {
                ChangeSpreadsheetDocumentType(target.Value);
                MarkPackageDirty();
            }
        }

        /// <summary>
        /// Creates a new workbook over a package OfficeIMO writes itself; the package opens over it when something needs the model.
        /// </summary>
        private static ExcelDocument CreateOwnedDocument(ExcelCreateOptions options, ExcelDocumentType type, string? filePath, Stream? sourceStream) {
            string mainContentType = CreatedMainContentType(type) ?? throw new ArgumentOutOfRangeException(nameof(options), type, "Unknown workbook type.");
            OfficeOpcEditablePackage package = CreateWorkbookPackage(mainContentType, options.Theme);
            ExcelDocument? document = null;
            try {
                var deferred = new ExcelDeferredWorkbook(CreatedWorkbookPartName, new List<ExcelDeferredSheet>(), date1904: false);
                document = CreateDeferredDocument(deferred, packageBytes: null, loadSettings: null, readOnly: false, filePath, sourceStream,
                    leaveSourceStreamOpen: true, options.PersistenceMode, package);
                document._deferredCreated = true;
                document._deferredPackageWrittenHere = true;
                bool saveOnDispose = options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose;
                document._copyPackageToSourceOnDispose = saveOnDispose && sourceStream != null;
                document._copyPackageToFilePathOnDispose = saveOnDispose && filePath != null;
                document._creationTheme = options.Theme ?? OfficeTheme.Default;
                document._defaultFontTheme = options.Theme;
                document._packageDirty = true;
                document._packageContentTypesKnownNormalized = false;
                if (options.FirstSheetName != null) document.AddSheet(options.FirstSheetName);
                return document;
            } catch {
                if (document == null) package.Dispose();
                else document._deferredPackageBytes = null;
                throw;
            }
        }

        /// <summary>Creates a document over a loaded package that opens on first use; see <see cref="OpenDeferredPackage"/>.</summary>
        private static ExcelDocument CreateDeferredDocument(
            ExcelDeferredWorkbook deferred,
            byte[]? packageBytes,
            OfficeOpenXmlPackageOptions? loadSettings,
            bool readOnly,
            string? filePath,
            Stream? sourceStream,
            bool leaveSourceStreamOpen,
            OfficeDocumentPersistenceMode persistenceMode,
            OfficeOpcEditablePackage? ownedPackage = null) {
            var document = new ExcelDocument {
                FilePath = filePath,
                _deferredWorkbook = deferred,
                _deferredPackageBytes = packageBytes,
                _editableWorkbookPackage = ownedPackage,
                _loadSettings = loadSettings,
                _deferredReadOnly = readOnly,
                _sourceStream = sourceStream,
                _leaveSourceStreamOpen = leaveSourceStreamOpen,
                _packageContentTypesKnownNormalized = true,
                _simplePackageContentKnown = false,
                _requiresSavePreflight = false,
                _packageDirty = false,
                _packagePropertiesDirty = false,
                _unchangedPackageBytes = packageBytes,
                _persistenceMode = persistenceMode,
                _sourceMaxCharactersInPart = ReadMaxCharactersInPart(loadSettings),
                _readSnapshotAllowed = true,
            };

            document.InitializeDocumentProperties();
            document.ApplicationProperties = new ExcelApplicationProperties(document);
            if (deferred.HasCustomProperties) document.LoadCustomDocumentProperties();
            return document;
        }

        private static ExcelDocument CreateDeferredDocument(ExcelDeferredWorkbook deferred, byte[] packageBytes, bool readOnly) =>
            CreateDeferredDocument(deferred, packageBytes, loadSettings: null, readOnly,
                filePath: null, sourceStream: null, leaveSourceStreamOpen: true, OfficeDocumentPersistenceMode.Explicit);


        private static ExcelDocument LoadFromByteArray(
            byte[] bytes,
            ExcelLoadOptions options,
            string? filePath,
            Stream? originalStream = null,
            bool leaveOriginalStreamOpen = true,
            bool captureSourcePackageSecurity = true) {
            ArgumentNullException.ThrowIfNull(bytes);
            ArgumentNullException.ThrowIfNull(options);
            OfficeDocumentLifecycle.Validate(options.AccessMode, options.PersistenceMode, "workbook");
            long? inputLimit = ResolveInputLimit(options);
            if (inputLimit.HasValue && bytes.LongLength > inputLimit.Value) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Excel, "MaxInputBytes", inputLimit.Value, bytes.LongLength,
                    message: $"Workbook input contains {bytes.LongLength} bytes, exceeding MaxInputBytes ({inputLimit.Value}).");
            }
            // XML Spreadsheet 2003 is one XML file, not a package: its reader admits no external or embedded content.
            if (IsSpreadsheetXml(bytes)) return LoadSpreadsheetXml(bytes, options, filePath);
            if (TryLoadLegacySpreadsheet(bytes, options, filePath) is { } legacySpreadsheet) return legacySpreadsheet;
            if (options.PackageSecurity != null) {
                OfficePackageSecurityInspector.Validate(bytes, options.PackageSecurity);
            } else {
                OfficePackageSecurityInspector.ValidateDefaultExpandedSize(bytes);
            }

            bool readOnly = options.AccessMode == OfficeDocumentAccessMode.ReadOnly;
            bool saveOnDispose = options.PersistenceMode == OfficeDocumentPersistenceMode.SaveOnDispose;
            Stream? associatedStream = OfficeDocumentLifecycle.ResolveAssociatedDestination(
                originalStream,
                options.AccessMode);

            ExcelFileFormat detectedFormat = ExcelDocumentLoadRouting.DetectFormat(bytes, filePath,
                options.PackageSecurity?.MaxPartCount);
            if (!options.AllowBinaryProjection && detectedFormat is ExcelFileFormat.Xls or ExcelFileFormat.Xlsb) {
                throw new NotSupportedException("This load profile accepts XML workbook packages only; XLS and XLSB projection is disabled.");
            }
            if (detectedFormat == ExcelFileFormat.Xls) {
                ExcelDocument document = LoadLegacyXlsFromNormalFlow(
                    bytes, readOnly, saveOnDispose, filePath, CreateLegacyImportOptions(options),
                    earlyBiffSecurityPolicy: options.PackageSecurity);
                document.RememberEarlyBiffSource(originalStream);
                return captureSourcePackageSecurity ? WithSourcePackageInspection(document, bytes, options) : document;
            }

            if (detectedFormat == ExcelFileFormat.Xlsb) {
                ExcelDocument document = LoadXlsbFromNormalFlow(bytes, readOnly, saveOnDispose, filePath, options.XlsbImportOptions,
                    callerValidatedPackage: options.PackageSecurity != null);
                return captureSourcePackageSecurity ? WithSourcePackageInspection(document, bytes, options) : document;
            }

            OfficeOpenXmlPackageOptions? loadSettings = options.PackageOptions;
            long maxCharactersInPart = ReadMaxCharactersInPart(loadSettings);
            bool shouldCopyBack = saveOnDispose && associatedStream != null;
            bool shouldCopyBackToFilePath = !shouldCopyBack && !string.IsNullOrEmpty(filePath) && saveOnDispose;
            bool shouldRetainPackageStream = shouldCopyBack || shouldCopyBackToFilePath;

            Stream? normalizedStream = null;

            try {
                byte[] unchangedPackageBytes;
                // A correction that keeps every part's content type waits until the package is needed as saved, so a
                // workbook that is only read does not copy its package to rewrite one small part.
                bool contentTypesNormalized = Utilities.ExcelPackageUtilities.TryNormalizeContentTypes(
                    bytes, maxCharactersInPart, deferReadNeutralCorrection: true,
                    out byte[] normalizedBytes, out _, out byte[]? deferredContentTypes);
                loadSettings = WithoutUnreachablePartLimit(loadSettings, normalizedBytes);
                bool hasCompatibilityCarrier = OfficeCompatibilitySourceCarrier.ContainsPackageCarrier(bytes);
                ExcelDeferredWorkbook? deferred = contentTypesNormalized && !hasCompatibilityCarrier && IsPlainLoadSettings(loadSettings)
                    ? TryReadDeferredWorkbook(normalizedBytes)
                    : null;
                if (deferred != null) {
                    ExcelDocument deferredDocument = CreateDeferredDocument(deferred, normalizedBytes, loadSettings, readOnly,
                        filePath, associatedStream, leaveOriginalStreamOpen, options.PersistenceMode);
                    deferredDocument._sourceMaxCharactersInPart = maxCharactersInPart;
                    deferredDocument._extensionIdsUnchecked = true;
                    if (deferredContentTypes != null) {
                        deferredDocument._deferredContentTypes = new DeferredContentTypes(normalizedBytes, deferredContentTypes);
                    }
                    deferredDocument._copyPackageToSourceOnDispose = shouldCopyBack;
                    deferredDocument._copyPackageToFilePathOnDispose = shouldCopyBackToFilePath;
                    return captureSourcePackageSecurity ? WithSourcePackageInspection(deferredDocument, bytes, options) : deferredDocument;
                }
                if (deferredContentTypes != null) {
                    // The opened package route takes the corrected package itself.
                    byte[]? corrected = Utilities.ExcelPackageUtilities.TryBuildWithContentTypes(normalizedBytes, deferredContentTypes);
                    if (corrected != null) normalizedBytes = corrected;
                    else contentTypesNormalized = false;
                }
                if (!shouldRetainPackageStream && contentTypesNormalized) {
                    normalizedStream = OfficePackageLoadSource.CreatePackageStream(normalizedBytes, OfficeDocumentAccessMode.ReadWrite);
                    unchangedPackageBytes = normalizedBytes;
                } else {
                    // A package copied back on dispose is read and written over the loaded array, which it copies only
                    // when it first writes. Like NonDisposingMemoryStream, the stream keeps its bytes after the package
                    // closes it, until DisposeStream releases it.
                    Stream packageStream = shouldRetainPackageStream
                        ? new OfficeCopyOnWriteStream(bytes, survivesDispose: true)
                        : new MemoryStream(bytes.Length + StreamBufferSize);
                    normalizedStream = packageStream;
                    if (!shouldRetainPackageStream) {
                        packageStream.Write(bytes, 0, bytes.Length);
                        packageStream.Position = 0;
                    }

                    bool normalizedContentTypes = Utilities.ExcelPackageUtilities.NormalizeContentTypes(
                        packageStream,
                        leaveOpen: true,
                        maxCharactersInPart: maxCharactersInPart);
                    packageStream.Position = 0;
                    unchangedPackageBytes = normalizedContentTypes ? OfficePackageLoadSource.ReadPackageBytes(packageStream) : bytes;
                }

                ExcelDocument document = OpenMaterializedDocument(
                    normalizedStream,
                    readOnly,
                    loadSettings,
                    filePath,
                    shouldRetainPackageStream,
                    associatedStream,
                    shouldCopyBack,
                    leaveOriginalStreamOpen,
                    shouldCopyBackToFilePath,
                    unchangedPackageBytes,
                    options.PersistenceMode);
                document._sourceMaxCharactersInPart = maxCharactersInPart;
                document._extensionIdsUnchecked = true;
                document._openXmlOriginalPackageBytes = hasCompatibilityCarrier
                    ? (byte[])bytes.Clone()
                    : null;
                return captureSourcePackageSecurity ? WithSourcePackageInspection(document, bytes, options) : document;
            } catch (Exception ex) when (ex is InvalidDataException || ex is XmlException) {
                normalizedStream?.Dispose();
                throw ExcelPackagePartFailure.CreateLoadException(filePath != null ? $"'{filePath}'" : "workbook stream", ex);
            } catch {
                DisposeStream(normalizedStream);
                throw;
            }
        }

        private static byte[] ReadAllBytes(Stream stream, ExcelLoadOptions options) {
            long? inputLimit = ResolveInputLimit(options);
            var probeLimit = Legacy.EarlyBiffWorkbook.ProbeInputLimitFor(options.MaxLegacyInputBytes);
            try {
                return options.PackageSecurity != null
                    && inputLimit == options.PackageSecurity.MaxPackageBytes
                    ? OfficePackageSecurityInspector.ReadBounded(stream, options.PackageSecurity, options.LoadCancellationToken,
                        Legacy.EarlyBiffWorkbook.ProbeLength, probeLimit)
                    : OfficeStreamReader.ReadAllBytes(stream, options.LoadCancellationToken, inputLimit, Legacy.EarlyBiffWorkbook.ProbeLength, probeLimit);
            } catch (InvalidDataException exception) when (IsLegacyInputLimit(exception, inputLimit)) {
                throw CreateLegacyInputLimit(exception);
            }
        }

        // A legacy binary workbook is bound by the lower MaxLegacyInputBytes once its header is recognized.
        private static bool IsLegacyInputLimit(InvalidDataException exception, long? inputLimit) =>
            OfficeStreamReader.GetExceededSizeLimit(exception) is long exceeded && exceeded < (inputLimit ?? long.MaxValue);

        private static OfficeLimitExceededException CreateLegacyInputLimit(InvalidDataException exception) =>
            new(OfficeLimitOwners.Excel, nameof(ExcelLoadOptions.MaxLegacyInputBytes), OfficeStreamReader.GetExceededSizeLimit(exception),
                message: exception.Message, innerException: exception);

        private static async Task<byte[]> ReadAllBytesAsync(Stream stream, CancellationToken cancellationToken,
            ExcelLoadOptions options) {
            long? inputLimit = ResolveInputLimit(options);
            var probeLimit = Legacy.EarlyBiffWorkbook.ProbeInputLimitFor(options.MaxLegacyInputBytes);
            try {
                return options.PackageSecurity != null
                    && inputLimit == options.PackageSecurity.MaxPackageBytes
                    ? await OfficePackageSecurityInspector.ReadBoundedAsync(stream, options.PackageSecurity, cancellationToken, Legacy.EarlyBiffWorkbook.ProbeLength, probeLimit)
                        .ConfigureAwait(false)
                    : await OfficeStreamReader.ReadAllBytesAsync(stream, cancellationToken, inputLimit, Legacy.EarlyBiffWorkbook.ProbeLength, probeLimit)
                        .ConfigureAwait(false);
            } catch (InvalidDataException exception) when (IsLegacyInputLimit(exception, inputLimit)) {
                throw CreateLegacyInputLimit(exception);
            }
        }

        private static long? ResolveInputLimit(ExcelLoadOptions options) {
            long? configured = options.MaxInputBytes;
            if (configured.HasValue && configured.Value < 1) {
                throw new ArgumentOutOfRangeException(nameof(options.MaxInputBytes));
            }
            if (options.PackageSecurity == null) return configured;
            long packageLimit = options.PackageSecurity.MaxPackageBytes;
            if (packageLimit < 1) {
                throw new ArgumentOutOfRangeException(nameof(OfficePackageSecurityOptions.MaxPackageBytes));
            }
            return configured.HasValue ? Math.Min(configured.Value, packageLimit) : packageLimit;
        }

        private static LegacyXlsImportOptions CreateLegacyImportOptions(ExcelLoadOptions options) {
            long? limit = ResolveInputLimit(options);
            LegacyXlsImportOptions legacy = options.CreateLegacyXlsOptions();
            if (limit < legacy.MaxInputBytes) {
                legacy.MaxInputBytes = checked((int)limit.Value);
                legacy.InputLimitName = nameof(ExcelLoadOptions.MaxInputBytes);
            }
            legacy.CancellationToken = options.XlsbImportOptions.CancellationToken;
            return legacy;
        }

        private static void DisposeStream(Stream? stream) {
            if (stream == null) {
                return;
            }

            if (stream is NonDisposingMemoryStream ndms) {
                ndms.DisposeUnderlying();
            } else if (stream is OfficeCopyOnWriteStream copyOnWrite) {
                copyOnWrite.Release();
            } else {
                stream.Dispose();
            }
        }

        internal static ExcelDocument LoadLegacyXlsFromNormalFlow(
            byte[] bytes,
            bool readOnly,
            bool saveOnDispose,
            string? filePath,
            LegacyXlsImportOptions? importOptions = null,
            Action<LegacyXlsWorkbook>? beforeProjection = null,
            OfficePackageSecurityOptions? earlyBiffSecurityPolicy = null) {
            if (!readOnly && saveOnDispose) {
                throw new NotSupportedException("SaveOnDispose is not supported for imported XLS workbooks. Use an explicit Save operation.");
            }

            LegacyXlsImportOptions effectiveOptions = importOptions ?? new LegacyXlsImportOptions();
            effectiveOptions.CancellationToken.ThrowIfCancellationRequested();
            if (Legacy.EarlyBiffWorkbook.Identify(bytes) != null) {
                return LoadEarlyBiff(bytes, readOnly, filePath, effectiveOptions, earlyBiffSecurityPolicy);
            }

            LegacyXlsWorkbook workbook = LegacyXlsWorkbook.Load(bytes, effectiveOptions);
            effectiveOptions.CancellationToken.ThrowIfCancellationRequested();
            XlsImportDiagnostic[] errors = workbook.Diagnostics
                .Where(diagnostic => diagnostic.Severity == OfficeDiagnosticSeverity.Error)
                .ToArray();
            if (errors.Length > 0) {
                ThrowIfPasswordFailed(workbook, effectiveOptions.Password);
                throw new InvalidDataException("Legacy XLS import failed: " + FormatLegacyXlsDiagnostics(errors));
            }
            beforeProjection?.Invoke(workbook);

            return ProjectLoadedLegacyXlsWorkbook(
                workbook,
                filePath,
                readOnly,
                effectiveOptions.CancellationToken);
        }

        private static string FormatLegacyXlsDiagnostics(IEnumerable<XlsImportDiagnostic> diagnostics) {
            const int maxDiagnostics = 6;
            XlsImportDiagnostic[] selected = diagnostics.Take(maxDiagnostics + 1).ToArray();
            string message = string.Join("; ", selected.Take(maxDiagnostics).Select(diagnostic => diagnostic.ToString()));
            if (selected.Length > maxDiagnostics) {
                message += $"; +{selected.Length - maxDiagnostics} more";
            }

            return message;
        }

        private static ExcelDocument LoadXlsbFromNormalFlow(
            byte[] bytes,
            bool readOnly,
            bool saveOnDispose,
            string? filePath,
            XlsbImportOptions? importOptions,
            bool callerValidatedPackage) {
            if (!readOnly && saveOnDispose) {
                throw new NotSupportedException("SaveOnDispose is not supported for imported XLSB workbooks. Use an explicit Save operation.");
            }

            if (!callerValidatedPackage) {
                OfficePackageSecurityInspector.Validate(bytes, OfficePackageSecurityOptions.SecureDefaults);
            }

            XlsbImportOptions effectiveOptions = importOptions ?? new XlsbImportOptions();
            effectiveOptions.Validate();
            try {
                return ProjectXlsb(bytes, readOnly, filePath, effectiveOptions);
            } catch (Exception exception) when (exception is OverflowException or ArgumentException) {
                // The options are valid here, so a value the model or its XML cannot hold comes from the file.
                throw new InvalidDataException("The XLSB workbook holds a value outside the range its records allow.", exception);
            }
        }

        private static ExcelDocument ProjectXlsb(byte[] bytes, bool readOnly, string? filePath, XlsbImportOptions effectiveOptions) {
            XlsbWorkbook workbook = XlsbWorkbookReader.Load(bytes, effectiveOptions);
            ExcelDocument? owned = TryProjectXlsbOnOwnedPackage(workbook, readOnly,
                effectiveOptions.CancellationToken, effectiveOptions.MaxCells);
            if (owned != null) {
                try {
                    owned.MarkLoadedFromOwnedXlsb(filePath, workbook);
                    owned.MarkFormulaCachesLoaded();
                    return owned;
                } catch {
                    owned.Dispose();
                    throw;
                }
            }
            ExcelDocument document = XlsbWorkbookProjector.ToExcelDocument(workbook,
                effectiveOptions.CancellationToken, effectiveOptions.MaxCells);
            try {
                XlsbDocumentPropertiesProjector.Apply(document, workbook);
            } catch {
                document.Dispose();
                throw;
            }
            if (readOnly) {
                document = ReopenProjectedWorkbookReadOnly(document);
            }
            document.MarkLoadedFromXlsb(filePath, workbook);
            document.MarkFormulaCachesLoaded();
            return document;
        }

        /// <summary>
        /// Loads an existing Excel document.
        /// </summary>
        /// <param name="path">Path to the file.</param>
        /// <param name="options">Access, persistence, and low-level package options.</param>
        /// <param name="cancellationToken">Cancels the load.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        public static ExcelDocument Load(string path, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Excel, () => EnforceLossPolicy(CompleteCancellableLoad(LoadCore(path, ForLoad(options, cancellationToken)), cancellationToken), options, path)),
                (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

        private static ExcelDocument LoadCore(string filePath, ExcelLoadOptions? options) {
            if (options?.Password is string password) return AssociateEncryptedWorkbook(LoadEncrypted(filePath, password, options), filePath, password, options: options);
            if (options?.FileBacked == true) return OpenFileBacked(filePath, options, options.LoadCancellationToken);
            ArgumentNullException.ThrowIfNull(filePath);

            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            byte[] bytes;
            using (var source = new FileStream(filePath, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete)) {
                bytes = ReadAllBytes(source, resolved);
            }
            return LoadFromByteArray(bytes, resolved, filePath);
        }

        /// <summary>
        /// Loads a password-encrypted Office Open XML workbook or legacy binary `.xls` workbook.
        /// </summary>
        /// <param name="filePath">Path to the encrypted workbook.</param>
        /// <param name="password">Password used to decrypt the workbook package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        internal static ExcelDocument LoadEncrypted(string filePath, string password, ExcelLoadOptions? options = null) {
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentNullException.ThrowIfNull(password);
            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            byte[] encryptedBytes;
            using (var source = new FileStream(filePath, FileMode.Open, FileAccess.Read,
                FileShare.ReadWrite | FileShare.Delete)) {
                encryptedBytes = ReadAllBytes(source, resolved);
            }
            if (resolved.PackageSecurity != null) {
                OfficePackageSecurityInspector.Validate(encryptedBytes, resolved.PackageSecurity);
            }
            if (ExcelDocumentLoadRouting.IsEncryptedLegacyXls(encryptedBytes, filePath)) {
                return WithSourcePackageInspection(LoadEncryptedLegacyXls(encryptedBytes, password, resolved.AccessMode == OfficeDocumentAccessMode.ReadOnly, resolved, resolved.LoadCancellationToken), encryptedBytes, resolved, "encrypted-source-container");
            }

            var packageBytes = OfficeEncryption.DecryptPackage(encryptedBytes, password, resolved.LoadCancellationToken,
                maximumDecryptedPackageBytes: null, OfficeLimitOwners.Excel);
            return WithSourcePackageInspection(LoadFromByteArray(packageBytes, resolved, filePath: null, captureSourcePackageSecurity: false), encryptedBytes, resolved, "encrypted-source-container");
        }

        /// <summary>
        /// Loads an existing Excel document from the provided stream.
        /// </summary>
        /// <param name="stream">Input stream containing the workbook package. Editable writable seekable sources become the associated destination; other sources remain detached.</param>
        /// <param name="options">Access, persistence, and low-level package options.</param>
        /// <param name="cancellationToken">Cancels the load.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        public static ExcelDocument Load(Stream stream, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.Load(options?.OnReport, () => OfficeInvalidFile.Read(OfficeLimitOwners.Excel, () => EnforceLossPolicy(CompleteCancellableLoad(LoadCore(stream, ForLoad(options, cancellationToken)), cancellationToken), options, "Excel stream")),
                (document, elapsed) => document.CreateLoadReport("Excel stream", elapsed), DiscardLoaded);

        private static ExcelDocument LoadCore(Stream stream, ExcelLoadOptions? options) {
            if (options?.Password is string password) return AssociateEncryptedWorkbook(LoadEncrypted(stream, password, options), null, password, options.AccessMode == OfficeDocumentAccessMode.ReadOnly ? null : stream, options);
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "workbook");
            OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, resolved.PersistenceMode, nameof(stream));

            var bytes = ReadAllBytes(stream, resolved);
            return LoadFromByteArray(
                bytes,
                resolved,
                filePath: null,
                originalStream: stream,
                leaveOriginalStreamOpen: true);
        }

        /// <summary>
        /// Loads a password-encrypted Office Open XML workbook or legacy binary workbook from a stream.
        /// </summary>
        /// <param name="stream">Input stream containing the encrypted workbook.</param>
        /// <param name="password">Password used to decrypt the workbook package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        internal static ExcelDocument LoadEncrypted(Stream stream, string password, ExcelLoadOptions? options = null) {
            ArgumentNullException.ThrowIfNull(stream);
            ArgumentNullException.ThrowIfNull(password);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;

            var encryptedBytes = ReadAllBytes(stream, resolved);
            if (resolved.PackageSecurity != null) {
                OfficePackageSecurityInspector.Validate(encryptedBytes, resolved.PackageSecurity);
            }
            if (ExcelDocumentLoadRouting.IsEncryptedLegacyXls(encryptedBytes, filePath: null)) {
                return WithSourcePackageInspection(LoadEncryptedLegacyXls(encryptedBytes, password, resolved.AccessMode == OfficeDocumentAccessMode.ReadOnly, resolved, resolved.LoadCancellationToken), encryptedBytes, resolved, "encrypted-source-container");
            }

            var packageBytes = OfficeEncryption.DecryptPackage(encryptedBytes, password, resolved.LoadCancellationToken,
                maximumDecryptedPackageBytes: null, OfficeLimitOwners.Excel);
            return WithSourcePackageInspection(LoadFromByteArray(packageBytes, resolved, filePath: null, captureSourcePackageSecurity: false), encryptedBytes, resolved, "encrypted-source-container");
        }

        /// <summary>
        /// Asynchronously loads an Excel document from the specified path.
        /// </summary>
        /// <param name="path">Path to the Excel file.</param>
        /// <param name="options">Access, persistence, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        /// <exception cref="FileNotFoundException">Thrown when the file does not exist.</exception>
        public static Task<ExcelDocument> LoadAsync(string path, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Excel, async () => EnforceLossPolicy(await LoadCoreAsync(path, options, cancellationToken).ConfigureAwait(false), options, path)),
                (document, elapsed) => document.CreateLoadReport(path, elapsed), DiscardLoaded);

        private static async Task<ExcelDocument> LoadCoreAsync(string filePath, ExcelLoadOptions? options, CancellationToken cancellationToken) {
            options = (options ?? new ExcelLoadOptions()).Snapshot();
            options.LoadCancellationToken = cancellationToken;
            cancellationToken.ThrowIfCancellationRequested();
            if (options?.Password is string password) return CompleteCancellableLoad(AssociateEncryptedWorkbook(await LoadEncryptedAsync(filePath, password, options, cancellationToken).ConfigureAwait(false), filePath, password, options: options), cancellationToken);
            if (options?.FileBacked == true) return CompleteCancellableLoad(await Task.Run(() => OpenFileBacked(filePath, options, cancellationToken), cancellationToken).ConfigureAwait(false), cancellationToken);
            ArgumentNullException.ThrowIfNull(filePath);
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            var bytes = await ReadAllBytesCompatAsync(filePath, cancellationToken, resolved)
                .ConfigureAwait(false);
            return CompleteCancellableLoad(LoadFromByteArray(bytes, resolved, filePath), cancellationToken);
        }

        /// <summary>
        /// Asynchronously loads a password-encrypted Office Open XML workbook or legacy binary `.xls` workbook.
        /// </summary>
        /// <param name="filePath">Path to the encrypted workbook.</param>
        /// <param name="password">Password used to decrypt the workbook package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        internal static async Task<ExcelDocument> LoadEncryptedAsync(string filePath, string password, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(filePath);
            ArgumentNullException.ThrowIfNull(password);
            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
            resolved.LoadCancellationToken = cancellationToken;
            if (!File.Exists(filePath)) {
                throw new FileNotFoundException($"File '{filePath}' doesn't exist.", filePath);
            }

            var encryptedBytes = await ReadAllBytesCompatAsync(filePath, cancellationToken, resolved)
                .ConfigureAwait(false);
            return LoadEncryptedInput(encryptedBytes, password, resolved, filePath, cancellationToken);
        }

        /// <summary>
        /// Asynchronously loads an Excel document from the provided stream.
        /// </summary>
        /// <param name="stream">Input stream containing the workbook package. Editable writable seekable sources become the associated destination; other sources remain detached.</param>
        /// <param name="options">Access, persistence, and low-level package options.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        public static Task<ExcelDocument> LoadAsync(Stream stream, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) =>
            OfficeReportDelivery.LoadAsync(options?.OnReport, () => OfficeInvalidFile.ReadAsync(OfficeLimitOwners.Excel, async () => EnforceLossPolicy(await LoadCoreAsync(stream, options, cancellationToken).ConfigureAwait(false), options, "Excel stream")),
                (document, elapsed) => document.CreateLoadReport("Excel stream", elapsed), DiscardLoaded);

        private static async Task<ExcelDocument> LoadCoreAsync(Stream stream, ExcelLoadOptions? options, CancellationToken cancellationToken) {
            options = (options ?? new ExcelLoadOptions()).Snapshot();
            options.LoadCancellationToken = cancellationToken;
            cancellationToken.ThrowIfCancellationRequested();
            if (options?.Password is string password) return CompleteCancellableLoad(AssociateEncryptedWorkbook(await LoadEncryptedAsync(stream, password, options, cancellationToken).ConfigureAwait(false), null, password, options.AccessMode == OfficeDocumentAccessMode.ReadOnly ? null : stream, options), cancellationToken);
            ArgumentNullException.ThrowIfNull(stream);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));

            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "workbook");
            OfficeDocumentLifecycle.EnsureSaveOnDisposeDestination(stream, resolved.PersistenceMode, nameof(stream));

            var bytes = await ReadAllBytesAsync(stream, cancellationToken, resolved)
                .ConfigureAwait(false);
            return CompleteCancellableLoad(LoadFromByteArray(
                bytes,
                resolved,
                filePath: null,
                originalStream: stream,
                leaveOriginalStreamOpen: true), cancellationToken);
        }

        /// <summary>
        /// Asynchronously loads a password-encrypted Office Open XML workbook or legacy binary workbook from a stream.
        /// </summary>
        /// <param name="stream">Input stream containing the encrypted workbook.</param>
        /// <param name="password">Password used to decrypt the workbook package.</param>
        /// <param name="options">Access and load options for the decrypted package.</param>
        /// <param name="cancellationToken">Cancellation token.</param>
        /// <returns>Loaded <see cref="ExcelDocument"/> instance.</returns>
        internal static async Task<ExcelDocument> LoadEncryptedAsync(Stream stream, string password, ExcelLoadOptions? options = null, CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(stream);
            ArgumentNullException.ThrowIfNull(password);
            if (!stream.CanRead) throw new ArgumentException("Stream must be readable.", nameof(stream));
            ExcelLoadOptions resolved = options ?? new ExcelLoadOptions();
            OfficeDocumentLifecycle.Validate(resolved.AccessMode, resolved.PersistenceMode, "document");
            resolved = resolved.Snapshot();
            resolved.PersistenceMode = OfficeDocumentPersistenceMode.Explicit;
            resolved.LoadCancellationToken = cancellationToken;

            var encryptedBytes = await ReadAllBytesAsync(stream, cancellationToken, resolved)
                .ConfigureAwait(false);
            return LoadEncryptedInput(encryptedBytes, password, resolved, sourcePath: null, cancellationToken);
        }

        private static ExcelDocument LoadEncryptedLegacyXls(byte[] bytes, string password, bool readOnly,
            ExcelLoadOptions options, CancellationToken cancellationToken) {
            if (!options.AllowBinaryProjection) throw new NotSupportedException("This load profile accepts XML workbook packages only; encrypted XLS projection is disabled.");
            LegacyXlsImportOptions importOptions = CreateLegacyImportOptions(options);
            importOptions.Password = password;
            importOptions.CancellationToken = cancellationToken;
            LegacyXlsWorkbook workbook = LegacyXlsWorkbook.Load(bytes, importOptions);
            cancellationToken.ThrowIfCancellationRequested();
            if (!workbook.WasEncryptedSource) {
                throw new InvalidDataException("LoadEncrypted requires a password-encrypted legacy XLS workbook.");
            }
            ThrowIfPasswordFailed(workbook, password);
            return ProjectLoadedLegacyXlsWorkbook(workbook, sourcePath: null, readOnly, cancellationToken);
        }

    }
}
