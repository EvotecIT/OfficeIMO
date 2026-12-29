using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Legacy;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Excel.LegacyXls;
using OfficeIMO.Excel.LegacyXls.Model;
using OfficeIMO.Excel.LegacyXls.Write;
using OfficeIMO.Excel.Xlsb;
using OfficeIMO.Excel.Xlsb.Model;
using OfficeIMO.Drawing;

namespace OfficeIMO.Excel {
    public partial class ExcelDocument {
        private XlsImportDiagnostic[] _legacyXlsImportDiagnostics = Array.Empty<XlsImportDiagnostic>();
        private XlsUnsupportedFeature[] _legacyXlsUnsupportedFeatures = Array.Empty<XlsUnsupportedFeature>();
        private XlsPreservedFeatureRecord[] _legacyXlsPreservedFeatures = Array.Empty<XlsPreservedFeatureRecord>();
        private XlsUnsupportedSheet[] _legacyXlsUnsupportedSheets = Array.Empty<XlsUnsupportedSheet>();
        private XlsChartSheet[] _legacyXlsChartSheets = Array.Empty<XlsChartSheet>();
        private XlsCompoundFeatureRecord[] _legacyXlsCompoundFeatures = Array.Empty<XlsCompoundFeatureRecord>();
        private OfficeCompoundFile? _legacyXlsSourceCompoundFile;
        private string? _legacyXlsSourcePath;
        private string? _xlsbSourcePath;
        private byte[]? _xlsbOriginalPackageBytes;
        private byte[]? _openXmlOriginalPackageBytes;
        private bool _legacyXlsWasEncryptedSource;
        private readonly Dictionary<string, bool> _legacyXlsEncryptedSummaryEntries = new(StringComparer.OrdinalIgnoreCase);
        private XlsbWorkbook? _xlsbAdvancedWorkbook;
        private XlsbImportDiagnostic[] _xlsbImportDiagnostics = Array.Empty<XlsbImportDiagnostic>();
        private XlsbPreservedRecordInfo[] _xlsbPreservedRecords = Array.Empty<XlsbPreservedRecordInfo>();

        /// <summary>Gets the detected physical format of the workbook source.</summary>
        public ExcelFileFormat SourceFormat { get; private set; } = ExcelFileFormat.Xlsx;

        /// <summary>Gets the concrete source format, including modern template, add-in, macro, and XLSB variants.</summary>
        public OfficeFormatDescriptor SourceFormatDescriptor => SourceFormat switch {
            ExcelFileFormat.Xls => ExcelFormatCatalog.GetDescriptor(SourceFormat, _legacyXlsSourcePath),
            ExcelFileFormat.Xlsb => ExcelFormatCatalog.GetDescriptor(SourceFormat, _xlsbSourcePath),
            ExcelFileFormat.SpreadsheetMl2003 => ExcelFormatCatalog.SpreadsheetMl2003,
            _ => ExcelFormatCatalog.GetDescriptor(TryReadDeferredDocumentType(out ExcelDocumentType type, out _) ? type : ReadOpenDocumentType())
        };

        /// <summary>Gets the original legacy source path, or the current Open XML file association.</summary>
        public string? SourcePath => SourceFormat switch {
            ExcelFileFormat.Xls => _legacyXlsSourcePath,
            ExcelFileFormat.Xlsb => _xlsbSourcePath,
            _ => string.IsNullOrWhiteSpace(FilePath) ? null : FilePath
        };

        /// <summary>Gets diagnostics produced while importing an XLSB source.</summary>
        public IReadOnlyList<XlsbImportDiagnostic> XlsbImportDiagnostics => _xlsbImportDiagnostics;

        /// <summary>Gets BIFF12 records retained from the XLSB source but not projected into the normal workbook model.</summary>
        public IReadOnlyList<XlsbPreservedRecordInfo> XlsbPreservedRecords => _xlsbPreservedRecords;

        /// <summary>
        /// Gets diagnostics produced while importing a legacy binary XLS source through normal loading.
        /// </summary>
        public IReadOnlyList<XlsImportDiagnostic> LegacyXlsImportDiagnostics => _legacyXlsImportDiagnostics;

        /// <summary>
        /// Gets unsupported or preserve-only legacy XLS features discovered during normal loading.
        /// </summary>
        public IReadOnlyList<XlsUnsupportedFeature> LegacyXlsUnsupportedFeatures => _legacyXlsUnsupportedFeatures;

        /// <summary>Gets preserve-only BIFF feature records that were not projected into the normal workbook model.</summary>
        public IReadOnlyList<XlsPreservedFeatureRecord> LegacyXlsPreservedFeatures => _legacyXlsPreservedFeatures;

        /// <summary>
        /// Gets legacy XLS sheet entries that were discovered but not projected as normal worksheets.
        /// </summary>
        public IReadOnlyList<XlsUnsupportedSheet> LegacyXlsUnsupportedSheets => _legacyXlsUnsupportedSheets;

        /// <summary>
        /// Gets legacy XLS chart sheets decoded during import and projected as chart-sheet package parts.
        /// </summary>
        public IReadOnlyList<XlsChartSheet> LegacyXlsChartSheets => _legacyXlsChartSheets;

        /// <summary>
        /// Gets legacy XLS compound-container features decoded during import but not projected into the normal workbook package.
        /// </summary>
        public IReadOnlyList<XlsCompoundFeatureRecord> LegacyXlsCompoundFeatures => _legacyXlsCompoundFeatures;

        /// <summary>Tries to read an original source retained by a compatibility conversion.</summary>
        public bool TryGetCompatibilitySourcePayload(
            out OfficeCompatibilitySourcePayload? payload,
            out string? error) {
            if (SourceFormat == ExcelFileFormat.Xls) {
                return OfficeCompatibilitySourceCarrier.TryRead(
                    _legacyXlsSourceCompoundFile,
                    out payload,
                    out error);
            }

            if (SourceFormat == ExcelFileFormat.Xlsb && _xlsbOriginalPackageBytes != null) {
                return OfficeCompatibilitySourceCarrier.TryReadPackage(
                    _xlsbOriginalPackageBytes,
                    out payload,
                    out error);
            }

            try {
                if (_openXmlOriginalPackageBytes != null) {
                    return OfficeCompatibilitySourceCarrier.TryReadPackage(
                        _openXmlOriginalPackageBytes,
                        out payload,
                        out error);
                }

                using var snapshot = new MemoryStream();
                CommitPendingPartStreams();
                CopyMaterializedPackage(snapshot);
                return OfficeCompatibilitySourceCarrier.TryReadPackage(
                    snapshot.ToArray(),
                    out payload,
                    out error);
            } catch (Exception exception) when (
                exception is IOException
                || exception is InvalidDataException
                || exception is NotSupportedException) {
                payload = null;
                error = exception.Message;
                return false;
            }
        }

        internal OfficeCompoundFile? LegacyXlsSourceCompoundFile => _legacyXlsSourceCompoundFile;

        /// <summary>Keeps encryption intent across in-memory plaintext snapshots without retaining passwords or keys.</summary>
        internal IReadOnlyDictionary<string, bool> LegacyXlsEncryptedSummaryEntries => _legacyXlsEncryptedSummaryEntries;

        internal void MarkLoadedFromLegacyXls(string? sourcePath, LegacyXlsWorkbook workbook, CancellationToken cancellationToken = default,
            byte[]? ownedProjection = null, bool nativeRecordsAreComplete = true) {
            ArgumentNullException.ThrowIfNull(workbook);

            SourceFormat = ExcelFileFormat.Xls;
            _legacyXlsSourcePath = sourcePath;
            NoteFormulasWithoutResult(workbook.Worksheets.Select(sheet => (sheet.Name,
                sheet.Cells.Where(cell => cell.AwaitsCalculation).Select(cell => (cell.Row, cell.Column)))));
            _legacyXlsImportDiagnostics = workbook.Diagnostics.ToArray();
            CaptureLegacyLoadDiagnostics(workbook);
            _legacyXlsUnsupportedFeatures = workbook.UnsupportedFeatures.ToArray();
            _legacyXlsPreservedFeatures = workbook.PreservedFeatureRecords.ToArray();
            _legacyXlsUnsupportedSheets = workbook.UnsupportedSheets.ToArray();
            _legacyXlsChartSheets = workbook.ChartSheets.ToArray();
            _legacyXlsCompoundFeatures = workbook.CompoundFeatureRecords.ToArray();
            _legacyXlsSourceCompoundFile = workbook.SourceCompoundFile;
            _legacyXlsWasEncryptedSource = workbook.WasEncryptedSource;
            foreach (var entry in workbook.EncryptedSummaryEntries) _legacyXlsEncryptedSummaryEntries[entry.Key] = entry.Value;
            _packageDirty = false;
            _legacyXlsDeferredPreservation = ownedProjection == null
                ? null : new LegacyXlsDeferredPreservation(ownedProjection, workbook, nativeRecordsAreComplete);
            _legacyXlsPreservationSnapshot = ownedProjection == null
                ? LegacyXlsPreservationSnapshot.Capture(this, workbook, cancellationToken)
                : null;
            _openXmlOriginalPackageBytes = null;

            if (!string.IsNullOrEmpty(sourcePath)) {
                FilePath = sourcePath!;
            }
        }

        internal void MarkLoadedFromXlsb(string? sourcePath, XlsbWorkbook workbook) {
            ArgumentNullException.ThrowIfNull(workbook);

            SourceFormat = ExcelFileFormat.Xlsb;
            _legacyXlsPreservationSnapshot = null;
            _xlsbSourcePath = sourcePath;
            _xlsbOriginalPackageBytes = workbook.OriginalPackageBytes;
            _legacyXlsWasEncryptedSource = false;
            _openXmlOriginalPackageBytes = null;
            _xlsbAdvancedWorkbook = workbook;
            _xlsbPreservationGuard = OfficeIMO.Excel.Xlsb.Write.XlsbProjectionPreservationGuard.Capture(this);
            NoteFormulasWithoutResult(workbook);
            _xlsbImportDiagnostics = workbook.Diagnostics.ToArray();
            CaptureBinaryLoadDiagnostics(workbook);
            _xlsbPreservedRecords = workbook.PreservedRecords.ToArray();
            _packageDirty = false;
            _packagePropertiesDirty = false;
            CaptureXlsbDocumentPropertiesState();
            _requiresSavePreflight = false;
            _unchangedPackageBytes = null;
            _packageContentTypesKnownNormalized = false;
            if (!string.IsNullOrEmpty(sourcePath)) {
                FilePath = sourcePath!;
            }
        }

        // XLS and XLSB have no way to leave out a formula's result, so a formula saved before it was calculated has an empty
        // text and a flag that asks for the calculation. The cells are kept by worksheet name.
        private Dictionary<string, HashSet<(int Row, int Column)>>? _formulasWithoutResult;

        /// <summary>The cells of a worksheet whose formula was loaded without a result, or null when it has none.</summary>
        internal ISet<(int Row, int Column)>? FindFormulasWithoutResult(string sheetName) =>
            _formulasWithoutResult != null && _formulasWithoutResult.TryGetValue(sheetName, out HashSet<(int Row, int Column)>? cells) ? cells : null;

        private void RenameFormulasWithoutResult(string currentName, string newName) {
            if (_formulasWithoutResult == null || !_formulasWithoutResult.TryGetValue(currentName, out HashSet<(int Row, int Column)>? cells)) return;
            _formulasWithoutResult.Remove(currentName);
            _formulasWithoutResult[newName] = cells;
        }

        private void NoteFormulasWithoutResult(XlsbWorkbook workbook) =>
            NoteFormulasWithoutResult(workbook.Worksheets.Select(sheet => (sheet.Name, sheet.Cells
                .Where(cell => cell.Value is "" && cell.FormulaPayloadBytes is { Length: > 0 } payload && (payload[0] & 0x02) != 0)
                .Select(cell => (cell.Row, cell.Column)))));

        private void NoteFormulasWithoutResult(IEnumerable<(string Sheet, IEnumerable<(int Row, int Column)> Cells)> source) {
            _formulasWithoutResult = null;
            foreach ((string sheet, IEnumerable<(int Row, int Column)> found) in source) {
                var cells = new HashSet<(int Row, int Column)>(found);
                if (cells.Count != 0) (_formulasWithoutResult ??= new(StringComparer.OrdinalIgnoreCase))[sheet] = cells;
            }
        }

        private static void ThrowIfPasswordFailed(LegacyXlsWorkbook workbook, string? password) {
            if (!workbook.WasEncryptedSource) return;
            if (string.IsNullOrEmpty(password)) {
                throw new OfficePasswordException(OfficeLimitOwners.Excel, OfficePasswordFailureReason.Required,
                    "The XLS workbook is encrypted. Set ExcelLoadOptions.Password to open it.");
            }
            if (workbook.Diagnostics.Any(static diagnostic => diagnostic.Code == OfficeDiagnosticCodes.XlsBiffFilepassPasswordInvalid)) {
                throw new OfficePasswordException(OfficeLimitOwners.Excel, OfficePasswordFailureReason.Incorrect,
                    "The password does not open the encrypted XLS workbook.");
            }
        }

        internal static ExcelDocument ProjectLoadedLegacyXlsWorkbook(
            LegacyXlsWorkbook workbook,
            string? sourcePath,
            bool readOnly = false,
            CancellationToken cancellationToken = default) {
            ArgumentNullException.ThrowIfNull(workbook);
            cancellationToken.ThrowIfCancellationRequested();

            if (workbook.Worksheets.Count == 0 && workbook.ChartSheets.Count == 0) {
                throw new InvalidDataException("Legacy XLS import failed: no supported worksheets or chart sheets were projected. Unsupported legacy sheet content cannot be saved as a normal .xlsx workbook.");
            }

            ExcelDocument document;
            if (TryProjectPlainLegacyXls(workbook, cancellationToken, out byte[]? ownedProjection,
                out ExcelDeferredWorkbook? deferred, out bool nativeRecordsAreComplete)) {
                document = CreateDeferredDocument(deferred!, ownedProjection!, loadSettings: null, readOnly,
                    filePath: null, sourceStream: null, leaveSourceStreamOpen: true, OfficeDocumentPersistenceMode.Explicit);
                document._deferredCreated = true;
                document._deferredPackageWrittenHere = true;
                document._deferredHasCellMetadata = false;
                document._unchangedPackageBytes = null;
            } else {
                try {
                    document = workbook.ToExcelDocument(cancellationToken);
                } catch (Exception exception) when (exception is OverflowException or ArgumentException) {
                    throw new InvalidDataException("The XLS workbook holds a value outside the range its records allow.", exception);
                }
            }

            try {
                cancellationToken.ThrowIfCancellationRequested();
                if (readOnly && ownedProjection == null) {
                    document = ReopenProjectedWorkbookReadOnly(document);
                }
                cancellationToken.ThrowIfCancellationRequested();
                document.MarkLoadedFromLegacyXls(sourcePath, workbook, cancellationToken, ownedProjection, nativeRecordsAreComplete);
                document.MarkFormulaCachesLoaded();
                return document;
            } catch {
                document.Dispose();
                throw;
            }
        }

        private void EnsureLegacyBinaryExcelSaveTargetSupported(string path, bool allowNativeXls, ExcelSaveOptions? options = null) {
            if (ExcelDocumentLoadRouting.HasLegacyXlsExtension(path)) {
                EnsureLegacyXlsSaveDoesNotDropImportedContent(
                    options,
                    includeProjectedChartSheets: true,
                    preserveLinkedVbaProject: true,
                    preserveNativeRecords: true);

                if (allowNativeXls) {
                    return;
                }

                throw new NotSupportedException("Native XLS encrypted saving is not supported. Save encrypted workbooks to an .xlsx path instead.");
            }

            if (!ExcelDocumentLoadRouting.HasLegacyBinaryExcelExtension(path)) {
                return;
            }

            if (SourceFormat != ExcelFileFormat.Xls) {
                throw new NotSupportedException("Native XLS saving currently supports .xls workbook files only. Legacy .xlt, .xla, .xlm, and .xlw save targets are not supported.");
            }

            string source = string.IsNullOrWhiteSpace(_legacyXlsSourcePath)
                ? "a legacy binary Excel source"
                : $"legacy binary Excel source '{_legacyXlsSourcePath}'";
            throw new NotSupportedException($"Native XLS saving currently supports .xls workbook files only. This workbook was loaded from {source}; legacy .xlt, .xla, .xlm, and .xlw save targets are not supported.");
        }

        private bool HasLossyLegacyXlsImportState(bool includeProjectedChartSheets, bool preserveLinkedVbaProject) {
            return _legacyXlsUnsupportedFeatures.Length > 0
                || _legacyXlsPreservedFeatures.Length > 0
                || _legacyXlsUnsupportedSheets.Length > 0
                || (includeProjectedChartSheets && _legacyXlsChartSheets.Length > 0)
                || _legacyXlsCompoundFeatures.Any(feature =>
                    IsLossyLegacyXlsCompoundFeature(feature, preserveLinkedVbaProject));
        }

        private bool IsLossyLegacyXlsCompoundFeature(
            XlsCompoundFeatureRecord feature,
            bool preserveLinkedVbaProject) {
            if (feature.Kind == XlsCompoundFeatureRecordKind.VbaProject) {
                return !preserveLinkedVbaProject || _legacyXlsSourceCompoundFile == null;
            }

            return feature.Kind == XlsCompoundFeatureRecordKind.OleObject
                || feature.Kind == XlsCompoundFeatureRecordKind.DigitalSignature;
        }

        private void EnsureLegacyXlsSaveDoesNotDropImportedContent(
            ExcelSaveOptions? options,
            bool includeProjectedChartSheets = false,
            bool preserveLinkedVbaProject = false,
            bool preserveNativeRecords = false) {
            if (EarlyBiffImportReport?.HasLoss == true) {
                if (options?.ConversionLossPolicy == OfficeConversionLossPolicy.Allow) {
                    ReportSourceLoss();
                    return;
                }
                throw RefuseSourceLoss("Saving the early BIFF projection would omit source features. Review the load report and set ExcelSaveOptions.LossPolicy to Report to accept that loss.");
            }
            if (SourceFormat != ExcelFileFormat.Xls
                || !HasLossyLegacyXlsImportState(includeProjectedChartSheets, preserveLinkedVbaProject)
                || preserveNativeRecords && CanPreserveNativeLegacyXls(options)) {
                return;
            }
            if (options?.ConversionLossPolicy == OfficeConversionLossPolicy.Allow) {
                ReportSourceLoss(preserveLinkedVbaProject);
                return;
            }

            string source = string.IsNullOrWhiteSpace(_legacyXlsSourcePath)
                ? "a legacy binary .xls source"
                : $"legacy binary .xls source '{_legacyXlsSourcePath}'";
            string codes = string.Join(", ", _legacyXlsUnsupportedFeatures
                .Select(feature => feature.Code)
                .Concat(_legacyXlsPreservedFeatures.Select(feature => feature.Code))
                .Concat(_legacyXlsUnsupportedSheets.Select(sheet => "UnsupportedSheet:" + sheet.Kind))
                .Concat(_legacyXlsCompoundFeatures
                    .Where(feature => IsLossyLegacyXlsCompoundFeature(feature, preserveLinkedVbaProject))
                    .Select(feature => "Compound:" + feature.Kind))
                .Where(code => !string.IsNullOrWhiteSpace(code))
                .Distinct(StringComparer.Ordinal)
                .Take(8));
            string details = string.IsNullOrWhiteSpace(codes) ? string.Empty : $" Findings: {codes}.";
            throw RefuseSourceLoss($"Saving is blocked because this workbook was loaded from {source} with unsupported, preserve-only, or non-projected legacy content.{details} Review LegacyXlsUnsupportedFeatures, LegacyXlsPreservedFeatures, LegacyXlsUnsupportedSheets, and LegacyXlsCompoundFeatures, or set ExcelSaveOptions.LossPolicy to Report when that loss is intentional.", preserveLinkedVbaProject);
        }

        private static void EnsureNativeLegacyXlsCommitAllowed(string path, byte[] xlsBytes, ExcelSaveOptions? options) {
            EnsureWithinOutputLimit(xlsBytes.LongLength, options);
            SaveConflictPolicy(options, path);
        }

        private bool TrySaveNativeLegacyXlsToFile(string path, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (!ExcelDocumentLoadRouting.HasLegacyXlsExtension(path)) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            byte[] xlsBytes = BuildNativeLegacyXls(options, cancellationToken, out bool directWrite, out bool preservedWrite);
            var adoptedWorkbook = PrepareNativeLegacyXlsAdoption(xlsBytes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            bool reopenWorkingPackage = ShouldCloseOpenPackageForNativeLegacyXlsFileSave(path);
            byte[]? workingPackageBytes = reopenWorkingPackage
                ? CaptureOpenXmlPackageBytesForNativeLegacyXlsReopen()
                : null;
            // Rejections known before the commit leave the open package, its edits and its persistence untouched.
            EnsureNativeLegacyXlsCommitAllowed(path, xlsBytes, options);
            if (reopenWorkingPackage) {
                CloseOpenPackageForNativeLegacyXlsSave();
            }

            try {
                CommitPreparedPackageToFile(path, xlsBytes, options, cancellationToken);
            } catch {
                RestorePackageAfterFailedNativeLegacyXlsFileCommit(workingPackageBytes);
                throw;
            }

            FilePath = path;
            DisablePackageCopyBackAfterNativeLegacyXlsFileSave();
            if (workingPackageBytes != null) {
                ReloadFromBytes(workingPackageBytes);
            } else if (!_binaryWriteLeftContentOut) {
                MarkPackageClean(null);
            }

            // Bytes that left content out don't match the workbook: its edits stay pending for the next save.
            if (!_binaryWriteLeftContentOut) AdoptNativeLegacyXlsAfterWrite(adoptedWorkbook, CancellationToken.None);
            LastSaveDiagnostics = directWrite
                ? ExcelSaveDiagnostics.NativeBinaryDirectPackage()
                : ExcelSaveDiagnostics.Standard(preservedWrite ? "Native XLS edits preserved original BIFF records and compound streams." : "Native XLS save used the first-party BIFF8 writer.");

            return true;
        }

        private async Task<bool> TrySaveNativeLegacyXlsToFileAsync(string path, ExcelSaveOptions? options, CancellationToken cancellationToken = default) {
            if (!ExcelDocumentLoadRouting.HasLegacyXlsExtension(path)) {
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            byte[] xlsBytes = BuildNativeLegacyXls(options, cancellationToken, out bool directWrite, out bool preservedWrite);
            var adoptedWorkbook = PrepareNativeLegacyXlsAdoption(xlsBytes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            bool reopenWorkingPackage = ShouldCloseOpenPackageForNativeLegacyXlsFileSave(path);
            byte[]? workingPackageBytes = reopenWorkingPackage
                ? CaptureOpenXmlPackageBytesForNativeLegacyXlsReopen()
                : null;
            // Rejections known before the commit leave the open package, its edits and its persistence untouched.
            EnsureNativeLegacyXlsCommitAllowed(path, xlsBytes, options);
            if (reopenWorkingPackage) {
                CloseOpenPackageForNativeLegacyXlsSave();
            }

            try {
                await CommitPreparedPackageToFileAsync(path, xlsBytes, options, cancellationToken).ConfigureAwait(false);
            } catch {
                RestorePackageAfterFailedNativeLegacyXlsFileCommit(workingPackageBytes);
                throw;
            }

            FilePath = path;
            DisablePackageCopyBackAfterNativeLegacyXlsFileSave();
            if (workingPackageBytes != null) {
                ReloadFromBytes(workingPackageBytes);
            } else if (!_binaryWriteLeftContentOut) {
                MarkPackageClean(null);
            }

            // Bytes that left content out don't match the workbook: its edits stay pending for the next save.
            if (!_binaryWriteLeftContentOut) AdoptNativeLegacyXlsAfterWrite(adoptedWorkbook, CancellationToken.None);
            LastSaveDiagnostics = directWrite
                ? ExcelSaveDiagnostics.NativeBinaryDirectPackage()
                : ExcelSaveDiagnostics.Standard(preservedWrite ? "Native XLS edits preserved original BIFF records and compound streams." : "Native XLS save used the first-party BIFF8 writer.");

            return true;
        }

        private bool TrySaveNativeLegacyXlsToStream(Stream destination, ExcelFileFormat format, ExcelSaveOptions? options, CancellationToken cancellationToken) {
            if (format != ExcelFileFormat.Xls) {
                return false;
            }

            EnsureLegacyXlsSaveDoesNotDropImportedContent(
                options,
                includeProjectedChartSheets: true,
                preserveLinkedVbaProject: true,
                preserveNativeRecords: true);
            cancellationToken.ThrowIfCancellationRequested();
            // Imported workbooks must validate their candidate for adoption; cancellation and
            // timing callbacks also retain their original completion-before-publication boundary.
            // The direct writer truncates first, so it only writes where no existing content can be lost to the output limit.
            Stream? directDestination = SourceFormat != ExcelFileFormat.Xls && !(destination.CanSeek && destination.Length > 0)
                && !cancellationToken.CanBeCanceled && Execution.OnTiming == null ? LimitNativeOutput(destination, options) : null;
            byte[] xlsBytes = BuildNativeLegacyXls(options, cancellationToken, out bool directWrite, out bool preservedWrite, directDestination);
            var adoptedWorkbook = PrepareNativeLegacyXlsAdoption(xlsBytes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            if (!directWrite || directDestination == null) {
                WriteFinishedPackage(destination, new ArraySegment<byte>(xlsBytes), options, cancellationToken);
            } else {
                try { destination.Flush(); } catch (NotSupportedException) { }
            }
            DisablePackageCopyBackAfterNativeLegacyXlsSave(destination);
            // Bytes that left content out don't match the workbook: its edits stay pending for the next save.
            if (!_binaryWriteLeftContentOut) {
                MarkPackageClean(null);
                AdoptNativeLegacyXlsAfterWrite(adoptedWorkbook, CancellationToken.None);
            }
            LastSaveDiagnostics = directWrite ? ExcelSaveDiagnostics.NativeBinaryDirectPackage()
                : ExcelSaveDiagnostics.Standard(preservedWrite ? "Native XLS edits preserved original BIFF records and compound streams." : "Native XLS stream save used the first-party BIFF8 writer.");
            return true;
        }

        private async Task<bool> TrySaveNativeLegacyXlsToStreamAsync(Stream destination, ExcelFileFormat format, ExcelSaveOptions? options, CancellationToken cancellationToken = default) {
            if (format != ExcelFileFormat.Xls) {
                return false;
            }

            EnsureLegacyXlsSaveDoesNotDropImportedContent(
                options,
                includeProjectedChartSheets: true,
                preserveLinkedVbaProject: true,
                preserveNativeRecords: true);
            cancellationToken.ThrowIfCancellationRequested();
            byte[] xlsBytes = BuildNativeLegacyXls(options, cancellationToken, out bool directWrite, out bool preservedWrite);
            var adoptedWorkbook = PrepareNativeLegacyXlsAdoption(xlsBytes, cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            await WriteFinishedPackageAsync(destination, xlsBytes, 0, xlsBytes.Length, options, cancellationToken).ConfigureAwait(false);
            DisablePackageCopyBackAfterNativeLegacyXlsSave(destination);
            // Bytes that left content out don't match the workbook: its edits stay pending for the next save.
            if (!_binaryWriteLeftContentOut) {
                MarkPackageClean(null);
                AdoptNativeLegacyXlsAfterWrite(adoptedWorkbook, CancellationToken.None);
            }
            LastSaveDiagnostics = directWrite ? ExcelSaveDiagnostics.NativeBinaryDirectPackage()
                : ExcelSaveDiagnostics.Standard(preservedWrite ? "Native XLS edits preserved original BIFF records and compound streams." : "Native XLS stream save used the first-party BIFF8 writer.");
            return true;
        }

        private bool TryBuildDirectTabularLegacyXls(
            ExcelSaveOptions? options,
            CancellationToken cancellationToken,
            out byte[] xlsBytes,
            Stream? destination = null) {
            xlsBytes = Array.Empty<byte>();
            if (!TryGetDirectTabularSaveSource(options, cancellationToken, "Xls", out ExcelDirectTabularSource source)) {
                return false;
            }

            if (!OfficeIMO.Excel.LegacyXls.Write.LegacyXlsWriter.TryWriteDirectTabularWorkbook(this, source, cancellationToken, out xlsBytes, destination)) {
                Execution.ReportInfo("Save.Xls.Direct skipped: the tabular values require the general BIFF8 value encoder.");
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            return true;
        }

        private bool TryGetDirectTabularSaveSource(
            ExcelSaveOptions? options,
            CancellationToken cancellationToken,
            string formatName,
            out ExcelDirectTabularSource source) {
            source = null!;
            bool Skip(string reason) {
                Execution.ReportInfo($"Save.{formatName}.Direct skipped: " + reason);
                return false;
            }

            if (options?.FastPackageWriter == false
                || options?.SafePreflight == true
                || options?.SafeRepairDefinedNames == true
                || HasCalculationSaveWork(options)) {
                return Skip("save options require the general native writer path.");
            }

            bool pendingWritesRequireSavePreflight = _pendingDirectCellValueRequiresSavePreflight;
            PromotePendingDirectCellValueSheetIfPossible();
            _requiresSavePreflight |= pendingWritesRequireSavePreflight;
            if (_packagePropertiesDirty
                || _requiresSavePreflight
                || ExcelPartRef.Workbook(this).Root.Child(OfficeXmlNamespaces.SpreadsheetML, "definedNames")
                    .Child(OfficeXmlNamespaces.SpreadsheetML, "definedName").Exists
                || HasWorkbookContentOutsideDirectDataSetImport(allowSheets: true)) {
                return Skip("workbook state requires materialization or preflight.");
            }
            if (!LegacyXlsWritePreflight.SupportsWorkbookPackageParts(ExcelPartRef.Workbook(this), out string? packagePartReason)) {
                return Skip(packagePartReason ?? "workbook package parts require preflight.");
            }

            DirectDataSetSaveCandidate? candidate = _directDataSetSaveCandidate;
            if (candidate == null || !candidate.IsValid || !candidate.IsDeferred
                || !TryCreateDirectPackageModel(candidate.Model, out DirectDataSetWorkbookModel model, out _)
                || model.Sheets.Count != 1) {
                return Skip("no single validated deferred tabular model is available.");
            }

            DirectDataSetSheetModel sheet = model.Sheets[0];
            if (sheet.HasTable
                || sheet.IncludeAutoFilter
                || sheet.AutoFitColumns
                || sheet.Metadata?.IsEmpty == false
                || sheet.ColumnNumberFormats != null
                || !ExcelA1.TryParseRange(sheet.Range, out int firstRow, out int firstColumn, out int lastRow, out int lastColumn)
                || firstRow != 1
                || firstColumn != 1
                || lastRow != sheet.Table.RowCount + (sheet.IncludeHeaderRow ? 1 : 0)
                || lastColumn != sheet.Table.ColumnCount) {
                return Skip(
                    "the deferred worksheet uses metadata or a non-contiguous shape " +
                    $"(table={sheet.HasTable}, filter={sheet.IncludeAutoFilter}, autoFit={sheet.AutoFitColumns}, " +
                    $"omitBlank={sheet.OmitBlankCells}, valueFormats={sheet.UseCellValueNumberFormats}, " +
                    $"metadata={sheet.Metadata?.IsEmpty == false}, columnFormats={sheet.ColumnNumberFormats != null}, " +
                    $"range='{sheet.Range}', rows={sheet.Table.RowCount}, columns={sheet.Table.ColumnCount}).");
            }

            cancellationToken.ThrowIfCancellationRequested();
            ApplySignatureMutationPolicy(options);
            source = new ExcelDirectTabularSource(
                sheet.SheetName,
                sheet.Table,
                sheet.IncludeHeaderRow,
                preserveMissingValues: sheet.OmitBlankCells,
                useCellValueNumberFormats: sheet.UseCellValueNumberFormats);
            return true;
        }

        private byte[] CaptureOpenXmlPackageBytesForNativeLegacyXlsReopen() {
            using var snapshot = new MemoryStream();
            CommitPendingPartStreams();
            var worksheets = CollectLoadedWorksheetGrids();
            var carriageReturns = CollectLoadedCarriageReturnParts(ExcelPartRef.Workbook(this));
            CopyMaterializedPackage(snapshot);
            if (worksheets.Count == 0 && carriageReturns.Count == 0) return snapshot.ToArray();
            using var rewritten = new MemoryStream();
            RewritePackageWithOwnedParts(snapshot, rewritten, carriageReturns, worksheets);
            return rewritten.ToArray();
        }

        private void RestorePackageAfterFailedNativeLegacyXlsFileCommit(byte[]? workingPackageBytes) {
            if (workingPackageBytes == null) {
                return;
            }

            try {
                ReloadFromBytes(workingPackageBytes);
            } catch {
            }
        }

        private bool ShouldCloseOpenPackageForNativeLegacyXlsFileSave(string path) {
            if (SourceFormat == ExcelFileFormat.Xls || string.IsNullOrWhiteSpace(FilePath)) {
                return false;
            }

            return true;
        }

        private void CloseOpenPackageForNativeLegacyXlsSave() {
            CloseSpreadsheetDocumentAfterNativeLegacyXlsSave();
            DisposePackageStreamAfterNativeLegacyXlsSave(disposeSourceStream: false);
        }

        private void DisablePackageCopyBackAfterNativeLegacyXlsFileSave() {
            _sourceStream = null;
            _copyPackageToSourceOnDispose = false;
            _copyPackageToFilePathOnDispose = false;
            _leaveSourceStreamOpen = true;
        }

        private void DisablePackageCopyBackAfterNativeLegacyXlsSave(Stream destination) {
            Stream target = destination is OfficeLimitedWriteStream limited ? limited.Inner : destination;
            if (!ReferenceEquals(target, _sourceStream)) {
                return;
            }

            _sourceStream = null;
            _copyPackageToSourceOnDispose = false;
            _copyPackageToFilePathOnDispose = false;
            _leaveSourceStreamOpen = true;
        }

        private void CloseSpreadsheetDocumentAfterNativeLegacyXlsSave() {
            if (HasMaterializedWorkbook()) {
                ClosePackageForReload();
                ClearMaterializedPackageReference();
            }
        }

        private void DisposePackageStreamAfterNativeLegacyXlsSave(bool disposeSourceStream) {
            if (_packageStream != null) {
                DisposeStream(_packageStream);
                _packageStream = null;
            }

            if (disposeSourceStream && _sourceStream != null) {
                try { _sourceStream.Dispose(); } catch { }
            }

            _sourceStream = null;
            _copyPackageToSourceOnDispose = false;
            _copyPackageToFilePathOnDispose = false;
            _leaveSourceStreamOpen = true;
        }

        private static void EnsureLegacyBinaryEncryptedSaveTargetSupported(string path) {
            if (!ExcelDocumentLoadRouting.HasLegacyBinaryExcelExtension(path)) {
                return;
            }

            throw new NotSupportedException("Encrypted saving is supported for Office Open XML workbooks only. Save encrypted workbooks to an .xlsx path instead.");
        }
    }
}
