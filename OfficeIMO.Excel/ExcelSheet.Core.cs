using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Excel.OpenXml;
using OfficeIMO.OpenXml.Internal;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using OfficeIMO.Drawing;
using System.Globalization;

namespace OfficeIMO.Excel {
    /// <summary>
    /// Represents a single worksheet within an <see cref="ExcelDocument"/>.
    /// </summary>
    public partial class ExcelSheet : IDisposable {
        private Sheet? _sheetValue;
        private Sheet _sheet {
            get => _sheetValue ?? BindDeferredSheet()._sheetValue!;
            set => _sheetValue = value;
        }
        internal Sheet SheetElement => _sheet;

        /// <summary>
        /// Gets or sets the worksheet name.
        /// </summary>
        public string Name {
            get {
                if (_sheetValue == null && _deferredEntry != null) return _deferredEntry.Name;
                return _sheet.Name?.Value ?? string.Empty;
            }
            set {
                _excelDocument.RenameWorksheet(this, value, ExcelSheetNameValidationMode.Strict);
            }
        }
        private UInt32Value? _idValue;
        private UInt32Value _id {
            get => _idValue ?? BindDeferredSheet()._idValue!;
            set => _idValue = value;
        }
        private WorksheetPart _worksheetPart {
            get {
                _excelDocument.FlushPendingPackageEditsIfAny();
                return _worksheetPartValue ?? BindDeferredSheet()._worksheetPartValue!;
            }
            set => _worksheetPartValue = value;
        }

        private WorksheetPart? _worksheetPartValue;
        /// <summary>The worksheet part as an identity, without flushing pending package edits.</summary>
        private WorksheetPart BoundWorksheetPart => _worksheetPartValue ?? BindDeferredSheet()._worksheetPartValue!;
        private ExcelPartRef BoundWorksheetMetadataPart => ExcelPartRef.FromSdk(BoundWorksheetPart);
        internal WorksheetPart WorksheetPart {
            get {
                CaptureOriginalDynamicSpillFingerprintIfSafe();
                if (!_excelDocument.IsMaterializingDeferredDataSetImport) {
                    MaterializeDeferredDataSetImportIfNeeded();
                }
                // Callers of the part may read its note drawing stream.
                CommitCommentVmlChanges();
                return _worksheetPart;
            }
        }
        internal WorksheetPart DeferredMetadataWorksheetPart => _worksheetPart;
        private SpreadsheetDocument _spreadSheetDocument {
            get {
                _excelDocument.FlushPendingPackageEditsIfAny();
                return _spreadSheetDocumentValue ?? BindDeferredSheet()._spreadSheetDocumentValue!;
            }
            set => _spreadSheetDocumentValue = value;
        }

        private SpreadsheetDocument? _spreadSheetDocumentValue;
        private readonly ExcelDocument _excelDocument;
        private bool _hasWorksheetMutations;
        private ExcelGridRow? _lastAccessedRow;
        private int _lastAccessedRowIndex;
        private ExcelGridRow? _rowElementCursor;
        private ExcelGridCell? _lastAccessedCell;
        private int _lastAccessedCellRowIndex;
        private int _lastAccessedCellColumnIndex;
        private ExcelWorksheetGrid? _sheetDataCache;
        private string?[]? _cellReferenceColumnNameCache;
        private int _lastCellReferenceRowIndex;
        private string? _lastCellReferenceRowText;
        private SharedStringCache? _cellTextSharedStringCache;
        private object _findFirstCacheLock => Persistence.ReadCaches.FindFirstLock;
        private ref string? _findFirstCacheText => ref Persistence.ReadCaches.FindFirstText;
        private ref string? _findFirstCacheAddress => ref Persistence.ReadCaches.FindFirstAddress;
        private ref bool _findFirstCacheHasValue => ref Persistence.ReadCaches.FindFirstHasValue;
        private static int _instancesCreated;

        internal static int InstancesCreatedForTests => Volatile.Read(ref _instancesCreated);

        internal static void ResetInstanceCountForTests() => Interlocked.Exchange(ref _instancesCreated, 0);

        /// <summary>
        /// Override execution policy for this sheet. Null = inherit from document.
        /// </summary>
        public ExcelExecutionPolicy? ExecutionOverride { get; set; }

        /// <summary>
        /// Gets the effective execution policy for this sheet.
        /// </summary>
        internal ExcelExecutionPolicy EffectiveExecution => ExecutionOverride ?? _excelDocument.Execution;

        /// <summary>
        /// Returns the used range of this worksheet as an A1 string by leveraging the read bridge.
        /// </summary>
        internal string GetUsedRangeA1() {
            if (_excelDocument.TryGetDirectTabularSaveCandidateRange(this, out string pendingRange)) {
                return pendingRange;
            }

            using var reader = _excelDocument.CreateUsedRangeReader(this);
            var sh = reader.GetSheet(this.Name);
            return sh.GetUsedRangeA1();
        }

        /// <summary>
        /// Initializes a worksheet from an existing <see cref="Sheet"/> element.
        /// </summary>
        /// <param name="excelDocument">Parent document.</param>
        /// <param name="spreadSheetDocument">Open XML spreadsheet document.</param>
        /// <param name="sheet">Underlying sheet element.</param>
        internal ExcelSheet(ExcelDocument excelDocument, SpreadsheetDocument spreadSheetDocument, Sheet sheet)
            : this(excelDocument, spreadSheetDocument, sheet, registerSheetWrapper: true) {
        }

        internal ExcelSheet(
            ExcelDocument excelDocument,
            SpreadsheetDocument spreadSheetDocument,
            Sheet sheet,
            bool registerSheetWrapper) {
            _excelDocument = excelDocument;
            _sheet = sheet;
            _spreadSheetDocument = spreadSheetDocument;

            var workbookPart = spreadSheetDocument.WorkbookPart ?? throw new InvalidOperationException("WorkbookPart is null");
            _worksheetPart = (WorksheetPart)workbookPart.GetPartById(sheet.Id!);
            _hasWorksheetMutations = excelDocument.IsPackageDirty && _worksheetPart.IsRootElementLoaded;
            _requiresSavePreparation |= _hasWorksheetMutations;
            _id = sheet.SheetId!;
            if (registerSheetWrapper) {
                excelDocument.RegisterSheetWrapper(this);
            }
            Interlocked.Increment(ref _instancesCreated);
        }

        /// <summary>
        /// Creates a new worksheet and appends it to the workbook.
        /// </summary>
        /// <param name="excelDocument">Parent document.</param>
        /// <param name="workbookpart">Workbook part to add the worksheet to.</param>
        /// <param name="spreadSheetDocument">Open XML spreadsheet document.</param>
        /// <param name="name">Worksheet name.</param>
        internal ExcelSheet(ExcelDocument excelDocument, WorkbookPart workbookpart, SpreadsheetDocument spreadSheetDocument, string name) {
            _excelDocument = excelDocument;
            _spreadSheetDocument = spreadSheetDocument;
            _hasWorksheetMutations = true;

            UInt32Value id = excelDocument.id.Max(v => v.Value) + 1;
            if (name == "") {
                name = "Sheet1";
            }

            // Add a WorksheetPart to the WorkbookPart.
            WorksheetPart worksheetPart = workbookpart.AddNewPart<WorksheetPart>();
            worksheetPart.Worksheet = new Worksheet(CreateDefaultSheetViews(), new SheetData());

            // Add Sheets to the Workbook.
            var spWorkbookPart = spreadSheetDocument.WorkbookPart ?? throw new InvalidOperationException("WorkbookPart is null");
            var workbook = spWorkbookPart.Workbook ??= new Workbook();
            Sheets sheets;
            if (workbook.Sheets != null) {
                sheets = workbook.Sheets;
            } else {
                sheets = workbook.AppendChild(new Sheets());
            }

            // Append a new worksheet and associate it with the workbook.
            Sheet sheet = new Sheet() {
                Id = spreadSheetDocument.WorkbookPart.GetIdOfPart(worksheetPart),
                SheetId = id,
                Name = name
            };
            sheets.Append(sheet);

            this._sheet = sheet;
            this._id = sheet.SheetId!;
            this._worksheetPart = worksheetPart;
            _sheetDataCache = GridAttachment.Grid = new ExcelWorksheetGrid(new OfficeXmlNamespaces.Table()) {
                Metadata = OfficeXmlNode.FromSdk(worksheetPart.Worksheet)
            };
            _requiresSavePreparation = true;

            excelDocument.id.Add(id);
            excelDocument.RegisterSheetWrapper(this);
            Interlocked.Increment(ref _instancesCreated);
        }

        private ExcelGridCell GetCell(int row, int column) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(row);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(column);

            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            ExcelGridRow rowElement = GetOrCreateRowForCell(grid, row, out bool created);
            if (!created && NormalizeReadRuleRow(rowElement)) _lastAccessedCell = null;
            bool append = created || rowElement.IsAfterLastCell(column);
            if (!append) {
                ExcelGridCell? existing = TryGetCellInRow(rowElement, row, column);
                if (existing != null) return existing;

                int compact = rowElement.FindCompactCell(column);
                if (compact >= 0) {
                    ExcelGridCell promoted = rowElement.PromoteCompactCell(compact, row);
                    CacheLastAccessedCell(rowElement, row, column, promoted);
                    return promoted;
                }
            }

            OfficeXmlNode node = rowElement.Markup.CreateElement(OfficeXmlNamespaces.SpreadsheetML, "c");
            node.SetAttribute("r", BuildCellReference(row, column));
            uint inherited = ResolveInheritedCellStyle(grid, created ? null : rowElement, column);
            if (inherited != 0U) node.SetUInt32Attribute("s", inherited);
            ExcelGridCell added = rowElement.AddMarkupCell(node, append ? null : rowElement.FindFollowingMarkupCell(column));
            CacheLastAccessedCell(rowElement, row, column, added);
            return added;
        }

        private ExcelGridRow GetOrCreateRowForCell(ExcelWorksheetGrid grid, int row, out bool created) {
            if (_lastAccessedRowIndex == row && _lastAccessedRow is { } cached && cached.Markup.Parent == grid.Root) {
                created = false;
                return cached;
            }

            ExcelGridRow result = grid.GetOrCreateRow(row, out created);
            CacheLastAccessedRow(result, row);
            return result;
        }

        /// <summary>Resolves the existing row-before-column inheritance using numeric style indices.</summary>
        private static uint ResolveInheritedCellStyle(ExcelWorksheetGrid grid, ExcelGridRow? row, int column) {
            if (row != null && row.Markup.BooleanAttribute("customFormat") == true && row.StyleIndex is uint rowStyle) {
                return rowStyle;
            }

            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode sheetData = grid.Metadata.Child(spreadsheet, "sheetData");
            for (OfficeXmlNode columns = sheetData.Exists ? sheetData.PreviousSibling : grid.Metadata.LastChild;
                    columns.Exists; columns = columns.PreviousSibling) {
                if (!columns.Is(spreadsheet, "cols")) continue;
                foreach (OfficeXmlNode definition in columns.Children(spreadsheet, "col")) {
                    if (definition.UInt32Attribute("min") is uint minimum && minimum <= (uint)column
                        && definition.UInt32Attribute("max") is uint maximum && (uint)column <= maximum) {
                        return definition.UInt32Attribute("style") ?? 0U;
                    }
                }
            }
            return 0U;
        }

        private ExcelGridCell? TryGetCell(int row, int column) {
            ExcelGridRow? rowElement = TryGetRowElement(row, column);
            if (rowElement == null) return null;
            ExcelGridCell? markup = TryGetCellInRow(rowElement, row, column);
            if (markup != null) return markup;
            int index = rowElement.FindCompactCell(column);
            if (index < 0) return null;

            ExcelGridCell promoted = rowElement.PromoteCompactCell(index, row);
            CacheLastAccessedCell(rowElement, row, column, promoted);
            return promoted;
        }

        /// <summary>Reads a plain cell without materializing its markup.</summary>
        private ExcelGridCell? FindSnapshotCell(int row, int column, out ExcelStoredCell? compact) =>
            FindSnapshotCell(TryGetRowElement(row, column), row, column, out compact);

        private ExcelGridCell? FindSnapshotCell(ExcelGridRow? rowElement, int row, int column, out ExcelStoredCell? compact) {
            compact = null;
            if (rowElement == null) return null;
            int index = rowElement.FindCompactCell(column);
            if (index >= 0) {
                compact = rowElement.CompactCellAt(index);
                return null;
            }
            return TryGetCellInRow(rowElement, row, column);
        }

        private ExcelGridCell? TryGetDomCell(int row, int column) {
            ExcelGridRow? rowElement = TryGetRowElement(row, column);
            return rowElement == null ? null : TryGetCellInRow(rowElement, row, column);
        }

        private bool TryGetStoredCell(int row, int column, out ExcelGridRow storedRow, out int index) {
            storedRow = TryGetRowElement(row, column)!;
            index = storedRow == null ? -1 : storedRow.FindCompactCell(column);
            return index >= 0;
        }

        private ExcelGridRow? TryGetRowElement(int row, int column) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(row);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(column);

            ExcelWorksheetGrid grid = GetOrCreateSheetData();
            if (_lastAccessedRowIndex == row && _lastAccessedRow is { } cached && cached.Markup.Parent == grid.Root) {
                return cached;
            }

            ExcelGridRow? result = grid.FindRow(row);
            if (result != null) CacheLastAccessedRow(result, row);
            return result;
        }

        private ExcelGridCell? TryGetCellInRow(ExcelGridRow rowElement, int row, int column) {
            if (_lastAccessedCellRowIndex == row && _lastAccessedCellColumnIndex == column &&
                _lastAccessedCell is { } cached && ReferenceEquals(cached.Row, rowElement)) {
                return cached;
            }

            ExcelGridCell? result = rowElement.FindMarkupCell(column);
            if (result != null) CacheLastAccessedCell(rowElement, row, column, result);
            return result;
        }

        private void CacheLastAccessedRow(ExcelGridRow rowElement, int row) {
            _lastAccessedRow = rowElement;
            _lastAccessedRowIndex = row;
        }

        private void CacheLastAccessedCell(ExcelGridRow rowElement, int row, int column, ExcelGridCell cell) {
            CacheLastAccessedRow(rowElement, row);
            _lastAccessedCell = cell;
            _lastAccessedCellRowIndex = row;
            _lastAccessedCellColumnIndex = column;
        }

        internal ExcelWorksheetGrid GetOrCreateSheetData() {
            _excelDocument.FlushPendingPackageEditsIfAny();
            if (_sheetDataCache != null && _worksheetGridAttachment?.Grid is { } replacement
                && !ReferenceEquals(_sheetDataCache, replacement)) {
                _sheetDataCache = replacement;
                _lastAccessedRow = null;
                _lastAccessedCell = null;
            }
            if (_sheetDataCache == null) LoadWorksheetRoot();
            return _sheetDataCache!;
        }

        internal ExcelWorksheetGrid GetWorksheetGridIncludingPendingCells() {
            MaterializeDeferredDataSetImportIfNeeded();
            return GetOrCreateSheetData();
        }

        private ExcelGridRow GetOrCreateRowElement(ExcelWorksheetGrid grid, int rowIndex) {
            ExcelGridRow row = grid.GetOrCreateRow(rowIndex, out _);
            _rowElementCursor = row;
            return row;
        }

        private static string GetColumnName(int columnIndex) {
            return ExcelA1.ColumnIndexToLetters(columnIndex);
        }

        private string BuildCellReference(int row, int column) {
            string columnName = GetCachedColumnName(column);
            return columnName + GetCachedRowText(row);
        }

        private string GetCachedRowText(int rowIndex) {
            if (_lastCellReferenceRowText != null && _lastCellReferenceRowIndex == rowIndex) {
                return _lastCellReferenceRowText;
            }

            string rowText = InvariantNumberText.Get(rowIndex);
            _lastCellReferenceRowIndex = rowIndex;
            _lastCellReferenceRowText = rowText;
            return rowText;
        }

        private string GetCachedColumnName(int columnIndex) {
            const int MaxCachedColumn = 256;
            if ((uint)(columnIndex - 1) >= MaxCachedColumn) {
                return ExcelA1.ColumnIndexToLetters(columnIndex);
            }

            var cache = _cellReferenceColumnNameCache;
            if (cache == null) {
                cache = new string?[MaxCachedColumn];
                _cellReferenceColumnNameCache = cache;
            }

            string? columnName = cache[columnIndex - 1];
            if (columnName == null) {
                columnName = ExcelA1.ColumnIndexToLetters(columnIndex);
                cache[columnIndex - 1] = columnName;
            }

            return columnName;
        }

        /// <summary>
        /// The letters-only column scan, or 0 when it never reaches a character after the letters, as for a reference
        /// without row digits. Those references take the read rule instead.
        /// </summary>
        internal static int GetRowQualifiedColumnIndex(string cellReference) {
            int columnIndex = 0;
            for (int i = 0; i < cellReference.Length; i++) {
                char ch = cellReference[i];
                if (ch >= 'A' && ch <= 'Z') {
                    columnIndex = (columnIndex * 26) + (ch - 'A' + 1);
                    continue;
                }

                if (ch >= 'a' && ch <= 'z') {
                    columnIndex = (columnIndex * 26) + (ch - 'a' + 1);
                    continue;
                }

                if (columnIndex > 0) {
                    return columnIndex;
                }
            }
            return 0;
        }

        /// <summary>
        /// The implicit column a cell would take after its previous sibling, which the letters-only scan resolved, or
        /// which is the last accessed cell of this row.
        /// </summary>
        private static int GetWriteColumnIndex(ExcelGridCell cell, ref int nextImplicitColumn, out bool implicitColumn) {
            string? reference = cell.Reference;
            int columnIndex = string.IsNullOrEmpty(reference) ? 0 : ExcelA1.ParseColumnIndexFromCellReferenceFast(reference);
            implicitColumn = columnIndex <= 0;
            if (implicitColumn) columnIndex = nextImplicitColumn;
            nextImplicitColumn = columnIndex + 1;
            return columnIndex;
        }

        private static int GetColumnIndex(string cellReference) {
            int columnIndex = 0;
            for (int i = 0; i < cellReference.Length; i++) {
                char ch = cellReference[i];
                if (ch >= 'A' && ch <= 'Z') {
                    columnIndex = (columnIndex * 26) + (ch - 'A' + 1);
                    continue;
                }

                if (ch >= 'a' && ch <= 'z') {
                    columnIndex = (columnIndex * 26) + (ch - 'a' + 1);
                    continue;
                }

                if (columnIndex > 0) {
                    break;
                }
            }
            return columnIndex;
        }

        private static int GetRowIndex(string cellReference) {
            int rowIndex = 0;
            for (int i = 0; i < cellReference.Length; i++) {
                char ch = cellReference[i];
                if (ch >= '0' && ch <= '9') {
                    rowIndex = (rowIndex * 10) + (ch - '0');
                }
            }

            return rowIndex;
        }

        // Exposed as internal so other components in the same assembly (e.g., ExcelReportBuilder)
        // can reuse the shared-string/inline-string resolution logic when they already have
        // a Cell reference. Prefer using public TryGetCellText(row,col, out text) when possible.
        internal string GetCellText(ExcelGridCell cell, SharedStringCache? sharedStrings = null) {
            string? value = cell.ValueText;
            ExcelCellValueType? type = cell.ValueType;
            if (type == ExcelCellValueType.SharedString) {
                return TryParseCellTextSharedStringIndex(value, out int index)
                    ? (sharedStrings ?? BuildCellTextSharedStringSnapshot()).Get(index) ?? string.Empty
                    : string.Empty;
            }
            if (type == ExcelCellValueType.InlineString) return ReadInlineCellText(cell.InlineString);

            string resolved = ResolveRichValueError(cell, value) ?? string.Empty;
            return type == ExcelCellValueType.String ? Utilities.ExcelSanitizer.DecodeXString(resolved) : resolved;
        }

        internal string GetCellText(ExcelWorksheetScan.CellValueView cell, SharedStringCache? sharedStrings = null) {
            if (cell.Cell != null) return GetCellText(cell.Cell, sharedStrings);
            string? value = cell.ValueText;
            if (cell.ValueType == ExcelCellValueType.SharedString) {
                return TryParseCellTextSharedStringIndex(value, out int index)
                    ? (sharedStrings ?? BuildCellTextSharedStringSnapshot()).Get(index) ?? string.Empty
                    : string.Empty;
            }
            return cell.ValueType == ExcelCellValueType.String
                ? Utilities.ExcelSanitizer.DecodeXString(value ?? string.Empty) : value ?? string.Empty;
        }

        private static string ReadInlineCellText(OfficeXmlNode inline) {
            const int spreadsheet = OfficeXmlNamespaces.SpreadsheetML;
            OfficeXmlNode text = inline.Child(spreadsheet, "t");
            if (text.Exists) return Utilities.ExcelSanitizer.DecodeXString(text.InnerText);

            var result = new StringBuilder();
            foreach (OfficeXmlNode run in inline.Children(spreadsheet, "r")) {
                OfficeXmlNode runText = run.Child(spreadsheet, "t");
                if (runText.Exists) result.Append(Utilities.ExcelSanitizer.DecodeXString(runText.InnerText));
            }
            return result.ToString();
        }

        internal SharedStringCache BuildCellTextSharedStringSnapshot() {
            if (_formulaCalculationContext is { IsDisposed: false } context) {
                return context.GetSharedStrings(() => SharedStringCache.Build(_spreadSheetDocument), _excelDocument.CaptureFormulaInputMutationVersion());
            }
            if (_spreadSheetDocument.FileOpenAccess != FileAccess.Read) {
                return SharedStringCache.Build(_spreadSheetDocument);
            }

            var cache = Volatile.Read(ref _cellTextSharedStringCache);
            if (cache != null) {
                return cache;
            }

            cache = SharedStringCache.Build(_spreadSheetDocument);
            var existing = Interlocked.CompareExchange(ref _cellTextSharedStringCache, cache, null);
            return existing ?? cache;
        }

        private void ClearCellTextSharedStringCache() {
            if (Volatile.Read(ref _cellTextSharedStringCache) != null) {
                Volatile.Write(ref _cellTextSharedStringCache, null);
            }

            ClearFindFirstCache();
        }

        private bool TryGetFindFirstCache(string text, out string? address) {
            lock (_findFirstCacheLock) {
                if (_findFirstCacheHasValue && string.Equals(_findFirstCacheText, text, StringComparison.Ordinal)) {
                    address = _findFirstCacheAddress;
                    return true;
                }
            }

            address = null;
            return false;
        }

        private void SetFindFirstCache(string text, string? address) {
            lock (_findFirstCacheLock) {
                _findFirstCacheText = text;
                _findFirstCacheAddress = address;
                _findFirstCacheHasValue = true;
            }
        }

        private void ClearFindFirstCache() {
            if (!Volatile.Read(ref _findFirstCacheHasValue)) {
                return;
            }

            lock (_findFirstCacheLock) {
                _findFirstCacheText = null;
                _findFirstCacheAddress = null;
                _findFirstCacheHasValue = false;
            }
        }

        internal static bool TryParseCellTextSharedStringIndex(string? text, out int index) {
            index = 0;
            if (string.IsNullOrEmpty(text)) {
                return false;
            }

            int parsed = 0;
            for (int i = 0; i < text!.Length; i++) {
                int digit = text[i] - '0';
                if ((uint)digit > 9U || parsed > (int.MaxValue - digit) / 10) {
                    return int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out index);
                }

                parsed = (parsed * 10) + digit;
            }

            index = parsed;
            return true;
        }

        private OfficeFontInfo? GetWorkbookDefaultFontInfo() {
            try {
                return _excelDocument.GetWorkbookDefaultFontInfo();
            } catch {
                // ignore
            }
            return null;
        }

        private static OfficeFontStyle GetOfficeFontStyle(bool bold, bool italic, bool underline) {
            var style = OfficeFontStyle.Regular;
            if (bold) style |= OfficeFontStyle.Bold;
            if (italic) style |= OfficeFontStyle.Italic;
            if (underline) style |= OfficeFontStyle.Underline;
            return style;
        }

        /// <summary>
        /// Releases resources held by this worksheet.
        /// </summary>
        public void Dispose() {
            // No local lock to dispose anymore - using document's lock
        }

    }
}
