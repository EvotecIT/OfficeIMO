using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.Utilities;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.Core.Internal;
using System.Xml;
using System.Text;
using System.Diagnostics;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Represents an Excel document and provides methods for creating,
    /// loading and saving spreadsheets.
    /// </summary>
    public sealed partial class ExcelDocument : IDisposable, IAsyncDisposable {
        private ExcelDocument() { }

        private const int StreamBufferSize = 4096;
        private OfficeCopyOnWriteStream? _packageCopyOnWriteStream;

        /// <summary>The grid loader applies neither a part size limit nor markup-compatibility processing, as the streaming readers do not.</summary>
        internal bool AllowsWorksheetGridLoader => _readSnapshotAllowed && FileOpenAccess != FileAccess.Read;
        private static readonly Lazy<byte[]> DefaultThemeBytes = new(CreateDefaultThemeBytes);
        // Allocated only when an operation actually needs a serialized apply stage.
        // Publication must be atomic because the first operation may itself be concurrent.
        internal ReaderWriterLockSlim? _lock;
        internal List<uint> id = new List<uint>() { 0 };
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
        private OfficeDocumentPersistenceMode _persistenceMode = OfficeDocumentPersistenceMode.Explicit;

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

        /// <summary>Page details of the file this workbook was converted from.</summary>
        internal ExcelSourceLayout? SourceLayout { get; set; }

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
            bool changed = false;

            ExcelPartRef workbook = ExcelPartRef.Workbook(this);
            if (workbook.Theme.IsNone) {
                workbook.AddNewPart(ExcelPartKind.Theme).Feed(DefaultThemeBytes.Value);
                changed = true;
            }

            return EnsureOwnedWorkbookStyles(workbook, _defaultFontTheme) || changed;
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
                _cachedSheets.Add(new ExcelSheet(this, OpenWorkbookPartOrNone, sheet.SheetEntryMarkup));
                _cachedSheetElements.Add(new CachedSheetElement(sheet.SheetEntryMarkup));
                MarkPackageDirty();
                return;
            }

            MarkSheetCacheDirty();
        }

        /// <summary>
        /// True when the workbook holds the same sheet elements, in the same order and with the same sheet and
        /// relationship ids, as the cache was built from. Sheets added, removed, replaced, reordered or re-pointed
        /// internally fail this check.
        /// </summary>
        private bool SheetCacheMatchesWorkbook()
        {
            if (_cachedSheets == null) return true;
            int index = 0;
            foreach (OfficeXmlNode sheet in ReadSheetElements()) {
                if (index >= _cachedSheetElements.Count) return false;
                CachedSheetElement cached = _cachedSheetElements[index];
                if (!sheet.Equals(cached.Element)
                    || ReadSheetId(sheet) != cached.SheetId
                    || !string.Equals(ReadSheetRelationshipId(sheet), cached.RelationshipId, StringComparison.Ordinal)) return false;
                index++;
            }

            return index == _cachedSheetElements.Count;
        }

        private readonly struct CachedSheetElement
        {
            internal CachedSheetElement(OfficeXmlNode element)
            {
                Element = element;
                SheetId = ReadSheetId(element);
                RelationshipId = ReadSheetRelationshipId(element);
            }

            internal OfficeXmlNode Element { get; }
            internal uint? SheetId { get; }
            internal string? RelationshipId { get; }
        }

        /// <summary>The <c>sheet</c> entries of the open package's workbook, in order.</summary>
        private List<OfficeXmlNode> ReadSheetElements()
        {
            var elements = new List<OfficeXmlNode>();
            ExcelPartRef workbook = OpenWorkbookPartOrNone;
            if (workbook.IsNone) return elements;
            OfficeXmlNode sheets = workbook.Root.Child(OfficeXmlNamespaces.SpreadsheetML, "sheets");
            if (sheets.IsNone) return elements;
            foreach (OfficeXmlNode sheet in sheets.Children(OfficeXmlNamespaces.SpreadsheetML, "sheet")) elements.Add(sheet);
            return elements;
        }

        // A sheetId that is not an unsigned integer reads as absent, like a missing one.
        private static uint? ReadSheetId(OfficeXmlNode sheet) =>
            sheet.Attribute("sheetId") is { } text
            && uint.TryParse(text.Trim(), System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out uint value)
                ? value
                : null;

        /// <summary>
        /// The relationship id of a sheet entry, or null for an entry without a part. Excel writes an empty id for such a sheet,
        /// for example an Excel 5.0/95 Visual Basic module.
        /// </summary>
        private static string? ReadSheetRelationshipId(OfficeXmlNode sheet) =>
            sheet.Attribute(OfficeXmlNamespaces.Relationships, "id") is { Length: > 0 } relationshipId ? relationshipId : null;

        private void UpdateSheetIdCache(List<OfficeXmlNode> elements)
        {
            id.Clear();
            id.Add(0);
            var seen = new HashSet<uint> { 0 };
            foreach (OfficeXmlNode s in elements) {
                if (ReadSheetId(s) is uint sheetId && seen.Add(sheetId)) {
                    id.Add(sheetId);
                }
            }
        }

        private List<ExcelSheet> MaterializeSheets(List<OfficeXmlNode> elements)
        {
            List<ExcelSheet> listExcel = new List<ExcelSheet>(elements.Count);
            ExcelPartRef workbook = OpenWorkbookPartOrNone;
            foreach (OfficeXmlNode s in elements) {
                // An entry without a part stays in the workbook, because defined names count sheets by position.
                string? relationshipId = ReadSheetRelationshipId(s);
                if (relationshipId == null || workbook.IsNone) continue;
                ExcelPartRef sheetPart = workbook.GetPartById(relationshipId);
                // A relationship id that resolves to no part fails here, as the workbook is malformed.
                if (!sheetPart.Exists) {
                    throw new InvalidDataException($"The workbook sheet relationship '{relationshipId}' does not resolve to a part.");
                }
                if (sheetPart.Kind != ExcelPartKind.Worksheet) continue;
                if (string.IsNullOrEmpty(s.Attribute("name"))) throw OfficeInvalidFile.Package("The workbook contains a sheet without a name.");

                listExcel.Add(new ExcelSheet(this, workbook, s));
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
                    // The sheet elements are bound into this list when the package opens.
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
                if (_disposed) throw new ObjectDisposedException(nameof(ExcelDocument));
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
        private ExcelFinishedPackage? _unchangedPackageValue;
        private ExcelFinishedPackage? _propertiesOnlySource;
        private ExcelFinishedPackage? _packageBaselineValue;

        /// <summary>The package as last loaded or saved, while nothing has changed since.</summary>
        private ExcelFinishedPackage? _unchangedPackage {
            get {
                ApplyDeferredContentTypes();
                return Volatile.Read(ref _unchangedPackageValue);
            }
            set {
                Volatile.Write(ref _unchangedPackageValue, value);
                _propertiesOnlySource = null;
                if (value == null) return;
                ExcelFinishedPackage? previous = _packageBaselineValue;
                Volatile.Write(ref _packageBaselineValue, value);
                if (previous != null && !ReferenceEquals(previous, value)
                    && !ReferenceEquals(previous, Volatile.Read(ref _ownedWorkbookSnapshot))) previous.Release();
            }
        }

        /// <summary>The bytes of <see cref="_unchangedPackage"/>.</summary>
        private byte[]? _unchangedPackageBytes {
            get {
                ApplyDeferredContentTypes();
                return ReadPackage(ref _unchangedPackageValue);
            }
            set => _unchangedPackage = value == null ? null : new ExcelFinishedPackage(value);
        }

        /// <summary>The package an edited document last matched.</summary>
        private byte[]? _packageBaselineBytes {
            get {
                ApplyDeferredContentTypes();
                return ReadPackage(ref _packageBaselineValue);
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
            _propertiesOnlySource = null;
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
            ExcelFinishedPackage? source = _unchangedPackage ?? _propertiesOnlySource;
            _packagePropertiesDirty = true;
            MarkPackageDirty();
            _propertiesOnlySource = source;
        }

        internal bool IsPackageDirty => _packageDirty;

        internal bool IsPackageDirtyWithoutPendingSaveCandidate
            => _packageDirty
                // The field, not the property: a deferred content-types correction does not change whether it is set.
                && _unchangedPackageValue == null
                && _directDataSetSaveCandidate == null
                && !_preserveDirectDataSetSaveCandidateForNextDirtyMark
                && _directDataSetSaveCandidatePreservationDepth == 0;

        internal bool HasPackagePropertiesDirty => _packagePropertiesDirty;

        internal bool IsMaterializingDeferredDataSetImport => _materializingDeferredDataSetImport;

        internal bool CanDeferDirectCellValuesAppendCandidate
            => HasMaterializedWorkbook() && _sourceStream != null;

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

                int lastDirectRow = sheetModel.Table.RowCount + (sheetModel.IncludeHeaderRow ? 1 : 0);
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
