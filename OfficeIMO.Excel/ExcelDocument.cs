using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using DocumentFormat.OpenXml.Validation;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.IO.Packaging;
using System.Xml;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Represents an Excel document and provides methods for creating,
    /// loading and saving spreadsheets.
    /// </summary>
    public partial class ExcelDocument : IDisposable, IAsyncDisposable {
        private const int StreamBufferSize = 4096;
        private OfficeCopyOnWriteStream? _packageCopyOnWriteStream;
        private SpreadsheetDocument? _packageOnCopyOnWriteStream;

        /// <summary>The grid loader applies neither a part size limit nor markup-compatibility processing, as the streaming readers do not.</summary>
        internal bool AllowsWorksheetGridLoader => _readSnapshotAllowed && FileOpenAccess != FileAccess.Read;
        private static readonly Lazy<byte[]> DefaultThemeBytes = new(CreateDefaultThemeBytes);
        // Allocated only when an operation actually needs a serialized apply stage.
        // Publication must be atomic because the first operation may itself be concurrent.
        internal ReaderWriterLockSlim? _lock;
        internal List<UInt32Value> id = new List<UInt32Value>() { 0 };
        private readonly Dictionary<string, int> _sharedStringCache = new Dictionary<string, int>();
        private Dictionary<string, bool>? _sharedStringLineBreakCache;
        private readonly object _sharedStringLock = new object();
        private int _sharedStringTableCount = -1;
        // Workbook-level cache of table names for fast uniqueness checks
        private HashSet<string>? _tableNameCache;
        private readonly object _tableMetadataLock = new object();
        private uint? _nextTableId;
        private System.Collections.Generic.IEqualityComparer<string> _tableNameComparer = System.StringComparer.OrdinalIgnoreCase;
        private List<ExcelSheet>? _cachedSheets;
        private bool _sheetCacheDirty = true;
        private List<CachedSheetElement> _cachedSheetElements = new List<CachedSheetElement>();
        private readonly object _sheetCacheRebuildGate = new();
        private bool _customDocumentPropertiesDirty;
        private DocumentPersistenceMode _persistenceMode = DocumentPersistenceMode.Explicit;

        /// <summary>
        /// Enables caching of <see cref="ExcelSheet"/> wrappers for faster repeat access at the cost of higher memory usage.
        /// Set to <see langword="false"/> to avoid holding references to every sheet in very large workbooks.
        /// </summary>
        public bool SheetCachingEnabled { get; set; } = true;

        /// <summary>
        /// Controls how workbook-level table name uniqueness is compared.
        /// Defaults to <see cref="StringComparer.OrdinalIgnoreCase"/>. Changing this will reset the
        /// internal cache and rebuild it on next use. Set it once before adding tables for predictable behavior.
        /// </summary>
        public System.Collections.Generic.IEqualityComparer<string> TableNameComparer {
            get => _tableNameComparer;
            set {
                System.ArgumentNullException.ThrowIfNull(value);
                if (!object.ReferenceEquals(_tableNameComparer, value)) {
                    _tableNameComparer = value;
                    _tableNameCache = null; // rebuild lazily on next use with the new comparer
                }
            }
        }

        /// <summary>
        /// Optional default chart style preset applied to charts created in this workbook.
        /// </summary>
        public ExcelChartStylePreset? DefaultChartStylePreset { get; set; }

        /// <summary>
        /// Execution policy for controlling parallel vs sequential operations.
        /// </summary>
        public ExcelExecutionPolicy Execution { get; } = new();

        // Serial mode uses LocalDateTime unless a caller supplies a strategy, so serial values follow
        // Excel's local time interpretation.
        private Func<DateTimeOffset, DateTime> _dateTimeOffsetWriteStrategy = static dto => dto.LocalDateTime;
        private ExcelDateTimeOffsetWriteMode _dateTimeOffsetWriteMode = ExcelDateTimeOffsetWriteMode.Text;

        /// <summary>
        /// Controls how <see cref="DateTimeOffset"/> values are written to worksheet cells. Defaults to
        /// <see cref="ExcelDateTimeOffsetWriteMode.Text"/>, which writes ISO 8601 text and keeps the offset.
        /// <see cref="ExcelDateTimeOffsetWriteMode.Serial"/> writes date serials converted by <see cref="DateTimeOffsetWriteStrategy"/>.
        /// </summary>
        public ExcelDateTimeOffsetWriteMode DateTimeOffsetWriteMode {
            get => _dateTimeOffsetWriteMode;
            set {
                if (value != ExcelDateTimeOffsetWriteMode.Text && value != ExcelDateTimeOffsetWriteMode.Serial) {
                    throw new ArgumentOutOfRangeException(nameof(value));
                }

                _dateTimeOffsetWriteMode = value;
            }
        }

        /// <summary>
        /// Controls how <see cref="DateTimeOffset"/> values are converted to <see cref="DateTime"/>
        /// when <see cref="DateTimeOffsetWriteMode"/> is <see cref="ExcelDateTimeOffsetWriteMode.Serial"/>.
        /// Defaults to <see cref="DateTimeOffset.LocalDateTime"/>. Assigning a strategy selects serial mode.
        /// </summary>
        /// <remarks>
        /// The delegate influences the numeric serial value stored in the cell but does not automatically
        /// change number formats. Apply the desired cell formatting separately.
        /// </remarks>
        public Func<DateTimeOffset, DateTime> DateTimeOffsetWriteStrategy {
            get => _dateTimeOffsetWriteStrategy;
            set {
                _dateTimeOffsetWriteStrategy = value ?? throw new ArgumentNullException(nameof(value));
                _dateTimeOffsetWriteMode = ExcelDateTimeOffsetWriteMode.Serial;
            }
        }

        /// <summary>The conversion every write path uses; text mode is the shared marker strategy.</summary>
        internal Func<DateTimeOffset, DateTime> EffectiveDateTimeOffsetWriteStrategy =>
            _dateTimeOffsetWriteMode == ExcelDateTimeOffsetWriteMode.Text
                ? CoerceValueHelper.DateTimeOffsetTextStrategy
                : _dateTimeOffsetWriteStrategy;

        internal ReaderWriterLockSlim EnsureLock() {
            ReaderWriterLockSlim? existing = Volatile.Read(ref _lock);
            if (existing != null) return existing;

            var created = new ReaderWriterLockSlim(); // default: NoRecursion
            existing = Interlocked.CompareExchange(ref _lock, created, null);
            if (existing == null) return created;

            created.Dispose();
            return existing;
        }

        internal bool EnsureWorkbookThemeAndStyles() {
            var workbookPart = _spreadSheetDocument?.WorkbookPart ?? _workBookPart;
            bool changed = false;

            if (!workbookPart.GetPartsOfType<ThemePart>().Any()) {
                ThemePart themePart = workbookPart.AddNewPart<ThemePart>();
                using var themeStream = new MemoryStream(DefaultThemeBytes.Value);
                themePart.FeedData(themeStream);
                changed = true;
            }

            var stylesPart = workbookPart.WorkbookStylesPart;
            if (stylesPart == null) {
                stylesPart = workbookPart.AddNewPart<WorkbookStylesPart>();
                changed = true;
            }

            if (stylesPart.Stylesheet == null) {
                stylesPart.Stylesheet = CreateDefaultStylesheet(_defaultFontTheme);
                stylesPart.Stylesheet.Save();
                changed = true;
            }

            return changed;
        }

        internal static Stylesheet CreateDefaultStylesheet(OfficeTheme? theme = null) {
            var stylesheet = new Stylesheet();

            stylesheet.Fonts = new Fonts(CreateDefaultFont(theme));
            stylesheet.Fonts.Count = (uint)stylesheet.Fonts.Count();

            stylesheet.Fills = new Fills(
                new Fill(new PatternFill { PatternType = PatternValues.None }),
                new Fill(new PatternFill { PatternType = PatternValues.Gray125 })
            );
            stylesheet.Fills.Count = (uint)stylesheet.Fills.Count();

            stylesheet.Borders = new Borders(new Border());
            stylesheet.Borders.Count = (uint)stylesheet.Borders.Count();

            stylesheet.CellStyleFormats = new CellStyleFormats(new CellFormat {
                NumberFormatId = 0U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 0U
            });
            stylesheet.CellStyleFormats.Count = (uint)stylesheet.CellStyleFormats.Count();

            stylesheet.CellFormats = new CellFormats(new CellFormat {
                NumberFormatId = 0U,
                FontId = 0U,
                FillId = 0U,
                BorderId = 0U,
                FormatId = 0U
            });
            stylesheet.CellFormats.Count = (uint)stylesheet.CellFormats.Count();

            stylesheet.CellStyles = new CellStyles(new CellStyle {
                Name = "Normal",
                FormatId = 0U,
                BuiltinId = 0U
            });
            stylesheet.CellStyles.Count = (uint)stylesheet.CellStyles.Count();

            stylesheet.DifferentialFormats = new DifferentialFormats { Count = 0U };
            stylesheet.TableStyles = new TableStyles {
                Count = 0U,
                DefaultTableStyle = "TableStyleMedium2",
                DefaultPivotStyle = "PivotStyleLight16"
            };

            return stylesheet;
        }

        private static byte[] LoadEmbeddedResource(string resourceName) {
            var assembly = typeof(ExcelDocument).Assembly;
            using Stream? stream = assembly.GetManifestResourceStream(resourceName);
            if (stream == null) {
                throw new InvalidOperationException($"Missing embedded resource '{resourceName}'.");
            }

            using var buffer = new MemoryStream();
            stream.CopyTo(buffer);
            return buffer.ToArray();
        }

        private void MarkSheetCacheDirty()
        {
            _sheetCacheDirty = true;
            _cachedSheets = null;
            MarkPackageDirty();
        }

        /// <summary>
        /// Records a worksheet that was just appended to the workbook. A valid cache gains the new wrapper
        /// (its sheet element is last in the workbook and its id is already registered), so adding sheets one
        /// at a time doesn't rebuild a wrapper for every earlier sheet.
        /// </summary>
        private void AppendNewSheetToCache(ExcelSheet sheet)
        {
            if (SheetCachingEnabled && !_sheetCacheDirty && _cachedSheets != null) {
                // The cache holds its own wrapper, as a rebuild would, rather than the one returned to the caller.
                _cachedSheets.Add(new ExcelSheet(this, _spreadSheetDocument!, sheet.SheetElement));
                _cachedSheetElements.Add(new CachedSheetElement(sheet.SheetElement));
                MarkPackageDirty();
                return;
            }

            MarkSheetCacheDirty();
        }

        /// <summary>
        /// True when the workbook holds the same sheet elements, in the same order and with the same sheet and
        /// relationship ids, as the cache was built from. Sheets added, removed, replaced, reordered or re-pointed
        /// internally fail this check. Once the package has been handed out through <see cref="OpenXmlDocument"/>,
        /// callers can change anything behind the cache (including the part a relationship resolves to), so the
        /// cache is always rebuilt, as it was before new sheets were appended to it.
        /// </summary>
        private bool SheetCacheMatchesWorkbook()
        {
            if (_cachedSheets == null) return true;
            if (_openXmlDocumentExposed) return false;
            int index = 0;
            var sheets = _spreadSheetDocument?.WorkbookPart?.Workbook?.Sheets;
            if (sheets != null) {
                foreach (Sheet sheet in sheets.Elements<Sheet>()) {
                    if (index >= _cachedSheetElements.Count) return false;
                    CachedSheetElement cached = _cachedSheetElements[index];
                    if (!ReferenceEquals(sheet, cached.Element)
                        || sheet.SheetId?.Value != cached.SheetId
                        || !string.Equals(sheet.Id?.Value, cached.RelationshipId, StringComparison.Ordinal)) return false;
                    index++;
                }
            }

            return index == _cachedSheetElements.Count;
        }

        private readonly struct CachedSheetElement
        {
            internal CachedSheetElement(Sheet element)
            {
                Element = element;
                SheetId = element.SheetId?.Value;
                RelationshipId = element.Id?.Value;
            }

            internal Sheet Element { get; }
            internal uint? SheetId { get; }
            internal string? RelationshipId { get; }
        }

        private List<Sheet> ReadSheetElements()
        {
            var sheets = _spreadSheetDocument?.WorkbookPart?.Workbook?.Sheets;
            if (sheets == null) {
                return new List<Sheet>();
            }

            return sheets.OfType<Sheet>().ToList();
        }

        private void UpdateSheetIdCache(List<Sheet> elements)
        {
            id.Clear();
            id.Add(0);
            var seen = new HashSet<uint> { 0 };
            foreach (Sheet s in elements) {
                var sheetId = s.SheetId;
                if (sheetId != null && seen.Add(sheetId.Value)) {
                    id.Add(sheetId);
                }
            }
        }

        private List<ExcelSheet> MaterializeSheets(List<Sheet> elements)
        {
            List<ExcelSheet> listExcel = new List<ExcelSheet>(elements.Count);
            foreach (Sheet s in elements) {
                if (s.Id?.Value == null
                    || _spreadSheetDocument?.WorkbookPart?.GetPartById(s.Id.Value) is not WorksheetPart) {
                    continue;
                }

                listExcel.Add(new ExcelSheet(this, _spreadSheetDocument!, s));
            }

            return listExcel;
        }

        private void RebuildSheetCacheLocked()
        {
            // Readers in a no-lock scope (GetPivotTables, for one) rebuild the cache while holding only the shared
            // workbook read lock, so several can arrive together; the rebuild writes shared state, so they take turns.
            lock (_sheetCacheRebuildGate) {
                if (_deferredWorkbook is { } deferred) {
                    UpdateDeferredSheetIdCache(deferred);
                    // The SDK elements are bound into this list when the package opens.
                    _cachedSheetElements = new List<CachedSheetElement>();
                    _cachedSheets = SheetCachingEnabled ? MaterializeDeferredSheets(deferred) : null;
                    _sheetCacheDirty = false;
                    return;
                }
                var elements = ReadSheetElements();
                UpdateSheetIdCache(elements);
                _cachedSheetElements = elements.ConvertAll(element => new CachedSheetElement(element));
                _cachedSheets = SheetCachingEnabled ? MaterializeSheets(elements) : null;
                _sheetCacheDirty = false;
            }
        }

        private void EnsureSheetCacheInitialized(ReaderWriterLockSlim? lck)
        {
            if (!(_sheetCacheDirty || _cachedSheets == null)) return;

            if (Locking.IsNoLock || lck is null || lck.IsWriteLockHeld) {
                RebuildSheetCacheLocked();
                return;
            }

            lck.EnterWriteLock();
            try {
                if (_sheetCacheDirty || _cachedSheets == null) {
                    RebuildSheetCacheLocked();
                }
            } finally {
                lck.ExitWriteLock();
            }
        }

        private List<ExcelSheet> CloneSheetCache()
        {
            if (_cachedSheets == null) {
                return new List<ExcelSheet>();
            }

            return new List<ExcelSheet>(_cachedSheets);
        }

        private List<ExcelSheet> BuildSheetsWithoutCaching()
        {
            if (_deferredWorkbook is { } deferred) return MaterializeDeferredSheets(deferred);
            var elements = ReadSheetElements();
            return MaterializeSheets(elements);
        }

        internal List<ExcelSheet> GetSheetsForLockedOperation()
        {
            if (SheetCachingEnabled && !_sheetCacheDirty && _cachedSheets != null) {
                return CloneSheetCache();
            }
            return BuildSheetsWithoutCaching();
        }

        internal ExcelSheet GetSheetForLockedOperation(string sheetName)
        {
            ExcelSheet? sheet = GetSheetsForLockedOperation().FirstOrDefault(candidate =>
                string.Equals(candidate.Name, sheetName, StringComparison.OrdinalIgnoreCase));
            return sheet ?? throw new ArgumentOutOfRangeException(
                nameof(sheetName),
                $"Sheet '{sheetName}' not found.");
        }

        internal void InvalidateSheetCache()
        {
            Locking.ExecuteWrite(EnsureLock(), MarkSheetCacheDirty);
        }

        /// <summary>
        /// Gets a list of worksheets contained in the document.
        /// </summary>
        public IReadOnlyList<ExcelSheet> Sheets {
            get {
                var lck = EnsureLock();
                if (Locking.IsNoLock || lck is null || lck.IsWriteLockHeld) {
                    MaterializeDeferredDataSetImport();
                    if (SheetCachingEnabled) {
                        EnsureSheetCacheInitialized(lck);
                        return CloneSheetCache();
                    }

                    return BuildSheetsWithoutCaching();
                }

                if (!SheetCachingEnabled) {
                    lck.EnterReadLock();
                    try {
                        if (!RequiresDeferredMaterialization) return BuildSheetsWithoutCaching();
                    } finally {
                        lck.ExitReadLock();
                    }
                }

                lck.EnterReadLock();
                try {
                    if (!RequiresDeferredMaterialization
                        && !(_sheetCacheDirty || _cachedSheets == null)) {
                        return CloneSheetCache();
                    }
                } finally {
                    lck.ExitReadLock();
                }

                lck.EnterUpgradeableReadLock();
                try {
                    if (RequiresDeferredMaterialization) {
                        lck.EnterWriteLock();
                        try {
                            MaterializeDeferredDataSetImport();
                        } finally {
                            lck.ExitWriteLock();
                        }
                    }

                    if (!SheetCachingEnabled) return BuildSheetsWithoutCaching();
                    if (_sheetCacheDirty || _cachedSheets == null) {
                        EnsureSheetCacheInitialized(lck);
                    }

                    return CloneSheetCache();
                } finally {
                    lck.ExitUpgradeableReadLock();
                }
            }
        }

        /// <summary>
        /// Underlying Open XML spreadsheet document instance.
        /// </summary>
        internal SpreadsheetDocument _spreadSheetDocument {
            get {
                if (_deferredWorkbook != null || _deferredSdkOpening) OpenDeferredSdk(null);
                FlushPendingPackageEditsIfAny();
                return _spreadSheetDocumentValue;
            }
            set => _spreadSheetDocumentValue = value;
        }

        private SpreadsheetDocument _spreadSheetDocumentValue = null!;

        /// <summary>Gets the underlying Open XML package for advanced integration scenarios.</summary>
        /// <remarks>Use <see cref="ExcelSheet.Cell(int, int)"/> and worksheet operations to read or edit worksheet cells and rows.</remarks>
        public SpreadsheetDocument OpenXmlDocument {
            get {
                _openXmlDocumentExposed = true;
                if (_materializedDirectDataSetFastSaveModel != null) {
                    // Rows kept for the direct writer would replace edits made through the package, so the worksheet
                    // holds them from here on and the save writes it.
                    MaterializeDirectDataSetFastSaveModelIfNeeded();
                    _materializedDirectDataSetFastSaveModel = null;
                    _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
                }

                SpreadsheetDocument document = _spreadSheetDocument;
                CommitPendingPartStreams();
                ExcelSheet.MarkPackageExposed(document);
                return document;
            }
        }
        private bool _openXmlDocumentExposed;
        internal bool IsOpenXmlDocumentExposed => _openXmlDocumentExposed;
        private WorkbookPart _workBookPart {
            get {
                if (_deferredWorkbook != null || _deferredSdkOpening) OpenDeferredSdk(null);
                FlushPendingPackageEditsIfAny();
                return _workBookPartValue;
            }
            set => _workBookPartValue = value;
        }

        private WorkbookPart _workBookPartValue = null!;
        private SharedStringTablePart? _sharedStringTablePart;
        private bool _sharedStringTableDirty;
        private Stream? _packageStream;
        private Stream? _sourceStream;
        private Stream? _ownedOpenStream;
        private bool _copyPackageToSourceOnDispose;
        private bool _copyPackageToFilePathOnDispose;
        private bool _leaveSourceStreamOpen = true;
        private bool _packageContentTypesKnownNormalized;
        private bool _requiresSavePreflight;
        private bool _packageDirty = true;
        private bool _packagePropertiesDirty;
        private bool _preserveDirectDataSetSaveCandidateForNextDirtyMark;
        private int _directDataSetSaveCandidatePreservationDepth;
        private int _materializedDirectDataSetFastSaveModelPreservationDepth;
        private byte[]? _unchangedPackageBytesValue;
        private byte[]? _propertiesOnlySourceBytes;
        private byte[]? _packageBaselineBytes;

        /// <summary>The package as last loaded or saved, while nothing has changed since.</summary>
        private byte[]? _unchangedPackageBytes {
            get => _unchangedPackageBytesValue;
            set {
                _unchangedPackageBytesValue = value;
                _propertiesOnlySourceBytes = null;
                if (value != null) _packageBaselineBytes = value;
            }
        }
        private bool _simplePackageContentKnown;
        private DirectDataSetSaveCandidate? _directDataSetSaveCandidate;
        private DirectDataSetWorkbookModel? _materializedDirectDataSetFastSaveModel;
        private bool _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet;
        private ExcelSheet? _directDataSetMetadataSourceSheet;
        private readonly List<ExcelSheet> _pendingDirectCellValueSheets = new List<ExcelSheet>();
        private bool _pendingDirectCellValueRequiresSavePreflight;
        private bool _materializingDeferredDataSetImport;
        private bool _keepMaterializedCellsInBuffers;
        private bool _preserveMaterializedDirectDataSetFastSaveModelForNextDirtyMark;
        private int _directDataSetExternalCellMutationPreservationDepth;

        /// <summary>
        /// Diagnostics for the most recent save operation.
        /// </summary>
        internal ExcelSaveDiagnostics LastSaveDiagnostics {
            get => _lastSaveDiagnostics;
            private set {
                _lastSaveDiagnostics = value;
                Interlocked.Increment(ref _saveDiagnosticsVersion);
            }
        }

        private ExcelSaveDiagnostics _lastSaveDiagnostics = ExcelSaveDiagnostics.Standard("Workbook has not been saved yet.");
        // Counts diagnostics updates, so a save that reports after writing can tell whether another save reported meanwhile.
        private int _saveDiagnosticsVersion;

        private const int StreamCopyBufferSize = 81920;

        internal void MarkRequiresSavePreflight() {
            _requiresSavePreflight = true;
            if (_pendingDirectCellValueSheets.Count > 0) {
                _pendingDirectCellValueRequiresSavePreflight = true;
            }
            MarkPackageDirty();
        }

        internal void MarkPackageDirty() {
            InvalidateWorksheetMetadataSnapshots();
            _propertiesOnlySourceBytes = null;
            bool preserveMaterializedDirectModel = _preserveMaterializedDirectDataSetFastSaveModelForNextDirtyMark
                || _materializedDirectDataSetFastSaveModelPreservationDepth > 0;
            if (!preserveMaterializedDirectModel && !_materializingDeferredDataSetImport) {
                // A chart can retain rows in the direct-save model while adding its drawing.
                // Persist those rows into the worksheet before a later mutation invalidates that model.
                MaterializeDirectDataSetFastSaveModelIfNeeded();
                _materializedDirectDataSetFastSaveModel = null;
                _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
            }

            if (IsPackageDirtyWithoutPendingSaveCandidate) {
                _preserveMaterializedDirectDataSetFastSaveModelForNextDirtyMark = false;
                return;
            }

            _packageDirty = true;
            _unchangedPackageBytes = null;
            ReleaseReadSnapshotOnEdit();
            bool preserveDirectCandidate = _preserveDirectDataSetSaveCandidateForNextDirtyMark
                || _directDataSetSaveCandidatePreservationDepth > 0;
            try {
                if (_directDataSetSaveCandidate?.IsDeferred == true
                    && !_materializingDeferredDataSetImport
                    && !preserveDirectCandidate) {
                    MaterializeDeferredDataSetImport();
                } else if (!preserveDirectCandidate) {
                    ClearDirectDataSetSaveCandidate();
                }
            } finally {
                _preserveDirectDataSetSaveCandidateForNextDirtyMark = false;
                _preserveMaterializedDirectDataSetFastSaveModelForNextDirtyMark = false;
            }
        }

        /// <summary>Application properties live in their own part, so they rule out replacing the core properties alone.</summary>
        internal void MarkApplicationPropertiesDirty() {
            _packagePropertiesDirty = true;
            MarkPackageDirty();
        }

        internal void MarkPackagePropertiesDirty() {
            byte[]? source = _unchangedPackageBytes ?? _propertiesOnlySourceBytes;
            _packagePropertiesDirty = true;
            MarkPackageDirty();
            _propertiesOnlySourceBytes = source;
        }

        internal bool IsPackageDirty => _packageDirty;

        internal bool IsPackageDirtyWithoutPendingSaveCandidate
            => _packageDirty
                && _unchangedPackageBytes == null
                && _directDataSetSaveCandidate == null
                && !_preserveDirectDataSetSaveCandidateForNextDirtyMark
                && _directDataSetSaveCandidatePreservationDepth == 0;

        internal bool HasPackagePropertiesDirty => _packagePropertiesDirty;

        internal bool IsMaterializingDeferredDataSetImport => _materializingDeferredDataSetImport;

        internal bool CanDeferDirectCellValuesAppendCandidate
            => _spreadSheetDocument != null && _sourceStream != null;

        internal bool IsPreservingDirectDataSetExternalCellMutation
            => _directDataSetExternalCellMutationPreservationDepth > 0;

        internal bool HasDirectDataSetFastSaveState
            => _materializedDirectDataSetFastSaveModel != null
               || _directDataSetSaveCandidate?.IsValid == true;

        /// <summary>Rows written to the worksheet are also kept in a direct-save model that a later edit must drop.</summary>
        internal bool HasMaterializedDirectDataSetFastSaveModel => _materializedDirectDataSetFastSaveModel != null;

        internal void PreserveDirectDataSetSaveCandidateForNextDirtyMark() {
            _preserveDirectDataSetSaveCandidateForNextDirtyMark = true;
        }

        internal IDisposable PreserveDirectDataSetSaveCandidateDuringDirtyMarks() {
            _directDataSetSaveCandidatePreservationDepth++;
            return new DirectDataSetSaveCandidatePreservationScope(this);
        }

        internal IDisposable PreserveDirectDataSetFastSaveStateDuringDirtyMarks() {
            _directDataSetSaveCandidatePreservationDepth++;
            _materializedDirectDataSetFastSaveModelPreservationDepth++;
            return new DirectDataSetFastSaveStatePreservationScope(this);
        }

        internal IDisposable? PreserveDirectDataSetFastSaveStateForExternalCellMutation(ExcelSheet sheet, int row, int column) {
            var model = _materializedDirectDataSetFastSaveModel;
            bool hasMaterializedModel = model != null;
            if (sheet == null || !ReferenceEquals(sheet.Document, this) || row <= 0 || column <= 0) {
                return null;
            }

            if (model == null) {
                var candidate = _directDataSetSaveCandidate;
                if (candidate == null || !candidate.IsValid) {
                    return null;
                }

                model = candidate.Model;
            }

            for (int i = 0; i < model.Sheets.Count; i++) {
                var sheetModel = model.Sheets[i];
                if (!string.Equals(sheetModel.SheetName, sheet.Name, StringComparison.Ordinal)) {
                    continue;
                }

                int lastDirectRow = sheetModel.Table.RowCount + (sheetModel.IncludeHeaders ? 1 : 0);
                if (row > lastDirectRow || column > sheetModel.Table.ColumnCount) {
                    _directDataSetMetadataSourceSheet = sheet;
                    _directDataSetSaveCandidatePreservationDepth++;
                    _materializedDirectDataSetFastSaveModelPreservationDepth++;
                    _directDataSetExternalCellMutationPreservationDepth++;
                    return new DirectDataSetExternalCellMutationPreservationScope(this);
                }

                if (hasMaterializedModel) {
                    _materializedDirectDataSetFastSaveModel = null;
                    _materializedDirectDataSetFastSaveModelHasMaterializedWorksheet = false;
                } else {
                    ClearDirectDataSetSaveCandidate();
                }

                _materializingDeferredDataSetImport = true;
                try {
                    MaterializeDirectDataSetModel(model);
                } finally {
                    _materializingDeferredDataSetImport = false;
                }

                return null;
            }

            return null;
        }

        private sealed class DirectDataSetSaveCandidatePreservationScope : IDisposable {
            private ExcelDocument? _document;

            internal DirectDataSetSaveCandidatePreservationScope(ExcelDocument document) {
                _document = document;
            }

            public void Dispose() {
                var document = _document;
                if (document == null) {
                    return;
                }

                _document = null;
                if (document._directDataSetSaveCandidatePreservationDepth > 0) {
                    document._directDataSetSaveCandidatePreservationDepth--;
                }
            }
        }

        private sealed class DirectDataSetFastSaveStatePreservationScope : IDisposable {
            private ExcelDocument? _document;

            internal DirectDataSetFastSaveStatePreservationScope(ExcelDocument document) {
                _document = document;
            }

            public void Dispose() {
                var document = _document;
                if (document == null) {
                    return;
                }

                _document = null;
                if (document._directDataSetSaveCandidatePreservationDepth > 0) {
                    document._directDataSetSaveCandidatePreservationDepth--;
                }

                if (document._materializedDirectDataSetFastSaveModelPreservationDepth > 0) {
                    document._materializedDirectDataSetFastSaveModelPreservationDepth--;
                }
            }
        }

        private sealed class DirectDataSetExternalCellMutationPreservationScope : IDisposable {
            private ExcelDocument? _document;

            internal DirectDataSetExternalCellMutationPreservationScope(ExcelDocument document) {
                _document = document;
            }

            public void Dispose() {
                var document = _document;
                if (document == null) {
                    return;
                }

                _document = null;
                if (document._directDataSetSaveCandidatePreservationDepth > 0) {
                    document._directDataSetSaveCandidatePreservationDepth--;
                }

                if (document._materializedDirectDataSetFastSaveModelPreservationDepth > 0) {
                    document._materializedDirectDataSetFastSaveModelPreservationDepth--;
                }

                if (document._directDataSetExternalCellMutationPreservationDepth > 0) {
                    document._directDataSetExternalCellMutationPreservationDepth--;
                }
            }
        }
    }
}
