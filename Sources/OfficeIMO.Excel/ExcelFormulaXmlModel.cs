using System.Globalization;
using System.Text;
using OfficeIMO.Core.Internal;
using OfficeIMO.Core.Internal.OpenXml;

namespace OfficeIMO.Excel {
    /// <summary>What a write to a cell read from the workbook's XML changed.</summary>
    internal enum ExcelXmlFormulaChange : byte {
        Value,
        Calculate,
        InlineString,
        ValueMetadata,
    }

    /// <summary>
    /// What the worksheet XML says about one cell, with the changes recorded since applied: its value, type, style and
    /// column in 24 bytes. A sheet model keeps these in one array, in document order, so reading a sheet allocates no
    /// object per plain cell. A formula, and anything else beyond a plain value, is kept by the cell's
    /// <see cref="ExcelXmlFormulaCellRecord"/>, which takes the place of the value text.
    /// </summary>
    internal struct ExcelXmlFormulaCellData {
        private const uint ColumnMask = 0x3FFF, NumberFlag = 1U << 14, StyleFlag = 1U << 15, TypeFlag = 1U << 16;
        private const int TypeShift = 17;
        private const uint TypeMask = 7U << TypeShift;

        // A number whose text is its invariant spelling is kept as the number and spelled when asked for.
        private double _number;
        // The value text, or the record that holds it.
        private object? _content;
        private uint _style;
        private uint _packed;

        internal ExcelXmlFormulaCellData(int column) {
            _number = 0D;
            _content = null;
            _style = 0U;
            _packed = (uint)(column - 1);
        }

        internal readonly int Column => (int)(_packed & ColumnMask) + 1;

        /// <summary>The cell's record, or null while it is a plain value nothing asked a handle for.</summary>
        internal readonly ExcelXmlFormulaCellRecord? Record => _content as ExcelXmlFormulaCellRecord;

        internal string? Value {
            readonly get {
                if (Has(NumberFlag)) return InvariantNumberText.Get(_number);
                object? content = _content;
                return content is ExcelXmlFormulaCellRecord record ? record.StoredText : (string?)content;
            }
            set {
                Set(NumberFlag, false);
                if (_content is ExcelXmlFormulaCellRecord record) record.StoredText = value;
                else _content = value;
            }
        }

        internal readonly bool HasValue {
            get {
                if (Has(NumberFlag)) return true;
                object? content = _content;
                return content is ExcelXmlFormulaCellRecord record ? record.StoredText != null : content != null;
            }
        }

        internal uint? Style {
            readonly get => Has(StyleFlag) ? _style : null;
            set {
                Set(StyleFlag, value.HasValue);
                _style = value.GetValueOrDefault();
            }
        }

        internal ExcelCellValueType? Type {
            readonly get => Has(TypeFlag) ? (ExcelCellValueType)((_packed & TypeMask) >> TypeShift) : null;
            set {
                Set(TypeFlag, value.HasValue);
                _packed = _packed & ~TypeMask | (uint)value.GetValueOrDefault() << TypeShift;
            }
        }

        /// <summary>Gets the number behind <see cref="Value"/> when the value is kept as one.</summary>
        internal readonly bool TryGetNumber(out double number) {
            number = _number;
            return Has(NumberFlag);
        }

        /// <summary>Sets the value to a number written as its shortest text.</summary>
        internal void SetNumber(double number) {
            if (double.IsNaN(number) || double.IsInfinity(number) || BitConverter.DoubleToInt64Bits(number) == long.MinValue) {
                Value = number.ToString("R", CultureInfo.InvariantCulture);
                return;
            }
            Value = null;
            _number = number;
            Set(NumberFlag, true);
        }

        /// <summary>The cell's one record, made on the first request. Readers on several threads get the same one.</summary>
        internal ExcelXmlFormulaCellRecord GetOrAddRecord(ExcelXmlFormulaSheetModel model, int index, int row) {
            object? content = _content;
            if (content is ExcelXmlFormulaCellRecord existing) return existing;
            var record = new ExcelXmlFormulaCellRecord(model, index, row) { StoredText = (string?)content };
            return Interlocked.CompareExchange(ref _content, record, content) as ExcelXmlFormulaCellRecord ?? record;
        }

        private readonly bool Has(uint flag) => (_packed & flag) != 0;

        private void Set(uint flag, bool value) => _packed = value ? _packed | flag : _packed & ~flag;
    }

    /// <summary>
    /// A cell read from the worksheet XML the workbook loaded, with the changes recorded since applied. Its writes are
    /// recorded as changes too, so the owned save writes them and a later package opening replays them. The cell's
    /// value lives in its sheet model; a model gives one handle per cell, so handles of one cell are the same object.
    /// </summary>
    internal sealed class ExcelXmlFormulaCellRecord : ExcelFormulaCellRecord {
        /// <summary>What only some cells have.</summary>
        internal sealed class Details {
            internal string? FormulaText, FormulaRange, InlineText, ShapeFormula, Shape;
            internal uint? Shared, ValueMeta, CellMeta;
            internal bool Formula, Inline, Children, CellMetaPresent;
            internal bool? Calculate;
            internal ExcelFormulaKind Kind;
        }

        private readonly ExcelXmlFormulaSheetModel _model;
        private readonly int _index;
        // Every cell the model reads has the canonical reference of its position.
        private string? _reference;
        private Details? _details;

        internal ExcelXmlFormulaCellRecord(ExcelXmlFormulaSheetModel model, int index, int row) {
            _model = model;
            _index = index;
            Row = row;
        }

        /// <summary>The value text while the value is not kept as a number.</summary>
        internal string? StoredText { get; set; }

        /// <summary>The parts of the cell beyond a plain value, added when the cell has any.</summary>
        internal Details More => _details ??= new Details();

        private ref ExcelXmlFormulaCellData Data => ref _model.CellData(_index);

        internal int Row { get; }
        internal int Column => Data.Column;
        internal bool? Calculate { get => _details?.Calculate; set { if (value != Calculate) More.Calculate = value; } }
        internal string? Value => Data.Value;
        internal ExcelCellValueType? Type => Data.Type;

        internal override object Identity => this;
        internal override bool HasFormula => _details is { Formula: true };
        internal override string? FormulaText => _details?.FormulaText;
        internal override ExcelFormulaKind FormulaKind => _details?.Kind ?? ExcelFormulaKind.Normal;
        internal override uint? SharedIndex => _details?.Shared;
        internal override string? FormulaReference => _details?.FormulaRange;
        internal override bool? CalculateCell => _details?.Calculate;
        internal override string? Reference => _reference ??= ExcelA1.CellReference(Row, Column);
        internal override string? ValueText => Data.Value;
        internal override bool HasValue => Data.HasValue;
        internal override ExcelCellValueType? ValueType => Data.Type;
        internal override uint? ValueMetaIndex => _details?.ValueMeta;
        internal override uint? CellMetaIndex => _details?.CellMeta;
        internal override bool HasCellMetaIndex => _details is { CellMetaPresent: true };
        internal override uint? StyleIndex => Data.Style;
        internal override bool HasInlineString => _details is { Inline: true };
        internal override string InlineText => _details is { Inline: true, InlineText: { } text } ? text : string.Empty;
        internal override bool HasChildren => _details is { } details && (details.Children || details.Formula || details.Inline) || Data.HasValue;

        internal override bool TryGetPosition(out int row, out int column) {
            row = Row;
            column = Data.Column;
            return true;
        }

        // A workbook read from its XML has no cell metadata, so it has no rich values.
        internal override string? ResolveRichValueError(string? fallback) => fallback;

        /// <summary>Sets or removes the inline string without recording a change.</summary>
        internal void StoreInlineText(string? text) {
            if (text == null && _details == null) return;
            More.Inline = text != null;
            More.InlineText = text;
        }

        internal override void SetCalculateCell(bool? calculate) {
            if (Calculate == calculate) return;
            Calculate = calculate;
            _model.Record(this, ExcelXmlFormulaChange.Calculate);
        }

        internal override void SetValue(string? text, ExcelCellValueType? type) {
            ref ExcelXmlFormulaCellData data = ref Data;
            if (string.Equals(data.Value, text, StringComparison.Ordinal) && data.Type == type) return;
            data.Value = text;
            data.Type = type;
            _model.Record(this, ExcelXmlFormulaChange.Value);
        }

        internal override void SetNumber(double number) {
            // Negative zero is stored as zero.
            if (number == 0D) number = 0D;
            ref ExcelXmlFormulaCellData data = ref Data;
            if (data.Type == ExcelCellValueType.Number && data.HasValue) {
                if (data.TryGetNumber(out double current)) {
                    if (BitConverter.DoubleToInt64Bits(current) == BitConverter.DoubleToInt64Bits(number)) return;
                } else if (string.Equals(data.Value, InvariantNumberText.Get(number), StringComparison.Ordinal)) {
                    // The stored text is this number's spelling, so the next pass compares the number.
                    data.SetNumber(number);
                    return;
                }
            }
            data.SetNumber(number);
            data.Type = ExcelCellValueType.Number;
            _model.Record(this, ExcelXmlFormulaChange.Value);
        }

        /// <summary>The relative shape of the cell's formula, encoded once: the cell keeps its place while the record lives.</summary>
        internal string GetShape(ExcelFormulaSyntaxCache syntaxCache, string formula, int row, int column) {
            Details details = More;
            if (ReferenceEquals(details.ShapeFormula, formula)) return details.Shape!;
            details.Shape = syntaxCache.GetShape(formula, row, column);
            details.ShapeFormula = formula;
            return details.Shape;
        }

        internal override void ClearInlineString() {
            if (!HasInlineString) return;
            StoreInlineText(null);
            _model.Record(this, ExcelXmlFormulaChange.InlineString);
        }

        internal override void ClearValueMetaIndex() {
            if (ValueMetaIndex == null) return;
            More.ValueMeta = null;
            _model.Record(this, ExcelXmlFormulaChange.ValueMetadata);
        }

        internal override void SetFormulaReference(string reference) =>
            _model.InModel(this, "Formula range change").SetFormulaReference(reference);

        internal override void SetOwnFormula(string text) =>
            _model.InModel(this, "Shared formula materialization").SetOwnFormula(text);
    }

    /// <summary>
    /// A worksheet read with the owned XML reader from the package the workbook loaded, with the workbook's recorded
    /// changes applied in order. It reads the part once; later changes apply on top as they are recorded.
    /// </summary>
    internal sealed partial class ExcelXmlFormulaSheetModel : ExcelFormulaSheetModel {
        private readonly ExcelDocument _document;
        private readonly ExcelSheet _sheet;
        private readonly ExcelDeferredSheet _entry;
        private readonly ExcelXmlFormulaWorkbookModel _workbook;
        // The cells in document order, then the ones added since. Each stored row knows its first cell, so a cell is found
        // through its row; the dictionary finds the added cells, and every cell of a sheet that is not in order.
        private ExcelXmlFormulaCellData[] _data = Array.Empty<ExcelXmlFormulaCellData>();
        private int _count;
        private int[] _rowNumbers = Array.Empty<int>();
        private int[] _rowStarts = Array.Empty<int>();
        private int _rowCount;
        private int _storedCount;
        private bool _inOrder = true;
        private Dictionary<long, int>? _cells;
        private readonly List<int> _addedRows = new();
        private readonly List<int> _formulas = new();
        private readonly List<string> _merged = new();
        private Dictionary<ExcelFormulaCell, (int Row, int Column)>? _coordinates;
        private List<ExcelFormulaTable>? _tables;
        private readonly OfficeCharBuffer _text = new(256);
        private ExcelDeferredCellStore? _appliedStore;
        private int _applied;

        private ExcelXmlFormulaSheetModel(ExcelDocument document, ExcelSheet sheet, ExcelDeferredSheet entry, ExcelXmlFormulaWorkbookModel workbook, byte[] packageBytes) {
            _document = document;
            _sheet = sheet;
            _entry = entry;
            _workbook = workbook;
            PackageBytes = packageBytes;
            PartUri = new Uri(entry.PartName, UriKind.Relative);
        }

        /// <summary>The package bytes the sheet was read from; a save or a package opening replaces them.</summary>
        internal byte[] PackageBytes { get; }

        internal override Uri PartUri { get; }

        internal bool SheetRequestsFullCalculation { get; private set; }

        internal override bool HasPivotTables => _workbook.HasPivotTables(_entry);

        /// <summary>Reads the worksheet, or returns null when its markup needs the model.</summary>
        internal static ExcelXmlFormulaSheetModel? TryRead(ExcelDocument document, ExcelSheet sheet, ExcelDeferredSheet entry, ExcelXmlFormulaWorkbookModel workbook) {
            var model = new ExcelXmlFormulaSheetModel(document, sheet, entry, workbook, workbook.PackageBytes);
            return model.TryParse() ? model : null;
        }

        private static long Key(int row, int column) => ((long)row << 15) | (uint)column;

        /// <summary>Whether every recorded change is applied already, so <see cref="TrySync"/> has nothing to do; needs no lock.</summary>
        internal bool IsSynced {
            get {
                int applied = Volatile.Read(ref _applied);
                ExcelDeferredCellStore? store = _entry.Cells;
                return ReferenceEquals(store, _appliedStore) && (store == null || applied == store.Count);
            }
        }

        /// <summary>Applies the changes recorded since the last call; false when the sheet must be read again.</summary>
        internal bool TrySync() {
            ExcelDeferredCellStore? store = _entry.Cells;
            if (store == null) {
                // The recorded changes went into a save, which replaced the package bytes, or were never made.
                return _appliedStore == null;
            }
            if (!ReferenceEquals(store, _appliedStore)) {
                if (_appliedStore != null) return false;
                _appliedStore = store;
                _applied = 0;
            }
            if (store.Count < _applied) return false;
            for (; _applied < store.Count; Volatile.Write(ref _applied, _applied + 1)) Apply(store[_applied]);
            return true;
        }

        private void Apply(in ExcelDeferredCellEdit edit) {
            if (edit.Kind == ExcelDeferredCellKind.Style) return;
            int index = GetOrCreateIndex(edit.Row, edit.Column);
            ref ExcelXmlFormulaCellData cell = ref CellData(index);
            cell.Record?.StoreInlineText(null);
            switch (edit.Kind) {
                case ExcelDeferredCellKind.Text:
                    cell.Type = ExcelCellValueType.InlineString;
                    cell.Value = null;
                    cell.GetOrAddRecord(this, index, edit.Row).StoreInlineText(edit.Text ?? string.Empty);
                    break;
                case ExcelDeferredCellKind.Number:
                    cell.Type = ExcelCellValueType.Number;
                    cell.SetNumber(edit.Number);
                    break;
                case ExcelDeferredCellKind.Integer:
                    cell.Type = ExcelCellValueType.Number;
                    if (Math.Abs(edit.Number) < 1E15) cell.SetNumber((long)edit.Number);
                    else cell.Value = ((long)edit.Number).ToString(CultureInfo.InvariantCulture);
                    break;
                case ExcelDeferredCellKind.Decimal:
                    cell.Type = ExcelCellValueType.Number;
                    cell.Value = edit.Text;
                    break;
                case ExcelDeferredCellKind.Boolean:
                    cell.Type = ExcelCellValueType.Boolean;
                    cell.Value = edit.Number != 0D ? "1" : "0";
                    break;
                case ExcelDeferredCellKind.Date:
                    cell.Type = ExcelCellValueType.Number;
                    cell.SetNumber(ExcelDateSystemConverter.ToSerial(edit.Date, _document.DateSystem));
                    break;
                case ExcelDeferredCellKind.FormulaResult:
                    cell.Type = edit.FormulaResultType;
                    cell.Value = edit.FormulaResultText;
                    if (cell.Record is { } record) record.Calculate = edit.FormulaResultCalculate;
                    else if (edit.FormulaResultCalculate != null) cell.GetOrAddRecord(this, index, edit.Row).Calculate = edit.FormulaResultCalculate;
                    break;
            }
        }

        private ExcelXmlFormulaCellRecord GetOrCreateRecord(int row, int column) => Handle(GetOrCreateIndex(row, column), row);

        private int GetOrCreateIndex(int row, int column) {
            int index = FindIndex(row, column);
            if (index < 0) {
                index = AddCell(new ExcelXmlFormulaCellData(column));
                (_cells ??= new Dictionary<long, int>()).Add(Key(row, column), index);
                _addedRows.Add(row);
                _coordinates = null;
            }
            return index;
        }

        /// <summary>The entry of the cell at the position, or -1.</summary>
        private int FindIndex(int row, int column) {
            if (_inOrder) {
                int position = FindRow(row);
                if (position >= 0) {
                    int low = _rowStarts[position];
                    // Columns are distinct and ascending, so a cell is at most as far along as its column.
                    int high = Math.Min(EndOfRow(position) - 1, low + column - _data[low].Column);
                    while (low <= high) {
                        // The last candidate is the cell itself in a row without gaps.
                        int found = _data[high].Column;
                        if (found == column) return high;
                        if (found < column) break;
                        int middle = low + (high - low) / 2;
                        if (_data[middle].Column > column) high = middle - 1;
                        else {
                            low = middle;
                            high--;
                        }
                    }
                }
            }
            return _cells != null && _cells.TryGetValue(Key(row, column), out int index) ? index : -1;
        }

        private int FindRow(int row) {
            if (_rowCount == 0 || row < _rowNumbers[0]) return -1;
            int position = Math.Min(_rowCount - 1, row - _rowNumbers[0]);
            if (_rowNumbers[position] == row) return position;
            return Array.BinarySearch(_rowNumbers, 0, position + 1, row);
        }

        /// <summary>Finishes the stored cells; a last row without cells is left out like the others.</summary>
        private void EndRows() {
            _storedCount = _count;
            if (_rowCount > 0 && _rowStarts[_rowCount - 1] == _count) _rowCount--;
        }

        private int EndOfRow(int position) => position + 1 < _rowCount ? _rowStarts[position + 1] : _storedCount;

        /// <summary>The row of the cell at <paramref name="index"/>, looked for from the stored row at <paramref name="position"/> on.</summary>
        private int RowOf(int index, ref int position) {
            if (index >= _storedCount) return _addedRows[index - _storedCount];
            while (EndOfRow(position) <= index) position++;
            return _rowNumbers[position];
        }

        /// <summary>Starts a stored row; rows without cells are left out.</summary>
        private void StartRow(int row) {
            if (_rowCount > 0 && _rowStarts[_rowCount - 1] == _count) _rowCount--;
            if (_rowCount == _rowNumbers.Length) {
                int capacity = Math.Max(16, _rowCount * 2);
                Array.Resize(ref _rowNumbers, capacity);
                Array.Resize(ref _rowStarts, capacity);
            }
            _rowNumbers[_rowCount] = row;
            _rowStarts[_rowCount++] = _count;
        }

        /// <summary>Finds the cells through a dictionary from here on, because a row or a cell is out of order.</summary>
        private void LeaveOrder() {
            if (!_inOrder) return;
            _inOrder = false;
            _storedCount = _count;
            _cells = new Dictionary<long, int>(Math.Max(16, _count));
            int position = 0;
            for (int index = 0; index < _count; index++) _cells.Add(Key(RowOf(index, ref position), _data[index].Column), index);
        }

        /// <summary>The entry of the cell at <paramref name="index"/>; a reference to it lasts until the next cell is added.</summary>
        internal ref ExcelXmlFormulaCellData CellData(int index) => ref _data[index];

        private ExcelXmlFormulaCellRecord Handle(int index, int row) => _data[index].GetOrAddRecord(this, index, row);

        private int AddCell(in ExcelXmlFormulaCellData cell) {
            if (_count == _data.Length) Reserve(Math.Max(16, _count * 2));
            _data[_count] = cell;
            return _count++;
        }

        private void Reserve(int capacity) {
            if (capacity > _data.Length) Array.Resize(ref _data, capacity);
        }

        /// <summary>Records a write for the owned save, or sends it to the model when the workbook has opened one.</summary>
        internal void Record(ExcelXmlFormulaCellRecord cell, ExcelXmlFormulaChange change) {
            if (_document.RecordDeferredFormulaResult(_sheet, _entry, cell, change, out ExcelDeferredCellStore store, out int before, out int after)) {
                // The change is in the store already applied to this record. The cursor moves past it only when every
                // change ahead of it was applied, so a change recorded meanwhile by another writer is still applied.
                if ((ReferenceEquals(store, _appliedStore) && _applied == before) || (_appliedStore == null && before == 0)) {
                    _appliedStore = store;
                    _applied = after;
                }
                return;
            }
            // The model holds the cell now: only what changed goes to it, so a value the model wrote meanwhile (a
            // rich error, say) is not overwritten with this record's older one.
            ExcelFormulaCellRecord target = InModel(cell, null);
            switch (change) {
                case ExcelXmlFormulaChange.Value: target.SetValue(cell.Value, cell.Type); break;
                case ExcelXmlFormulaChange.Calculate: if (target.HasFormula) target.SetCalculateCell(cell.Calculate); break;
                case ExcelXmlFormulaChange.InlineString: target.ClearInlineString(); break;
                case ExcelXmlFormulaChange.ValueMetadata: target.ClearValueMetaIndex(); break;
            }
        }

        /// <summary>The same cell in the model the workbook opens for a change its XML cannot record.</summary>
        internal ExcelFormulaCellRecord InModel(ExcelXmlFormulaCellRecord cell, string? reason) {
            if (reason != null) _document.OpenDeferredPackage(reason + " on worksheet '" + _entry.Name + "'");
            ExcelSheet sheet = _document.FindSheetForFormulas(_entry.Name)
                ?? throw new InvalidOperationException("The worksheet '" + _entry.Name + "' is no longer part of the workbook.");
            return sheet.FormulaModel.GetOrCreate(cell.Row, cell.Column);
        }

        internal override ExcelFormulaCellRecord? Find(int row, int column) {
            int index = FindIndex(row, column);
            return index >= 0 ? Handle(index, row) : null;
        }

        internal override ExcelFormulaCellRecord GetOrCreate(int row, int column) => GetOrCreateRecord(row, column);

        internal override void RemoveIfEmpty(ExcelFormulaCellRecord cell) {
            // A spilled value is never cleared here: dynamic arrays need cell metadata, which this model never reads.
        }

        internal override IEnumerable<ExcelFormulaCellRecord> FormulaCells() {
            foreach (int index in _formulas) yield return _data[index].Record!;
        }

        internal override IEnumerable<ExcelFormulaCellRecord> Cells() {
            int position = 0;
            for (int index = 0; index < _count; index++) yield return Handle(index, RowOf(index, ref position));
        }

        internal override IReadOnlyDictionary<ExcelFormulaCell, (int Row, int Column)> EffectiveCoordinates() {
            Dictionary<ExcelFormulaCell, (int Row, int Column)>? coordinates = _coordinates;
            if (coordinates != null) return coordinates;
            coordinates = new Dictionary<ExcelFormulaCell, (int Row, int Column)>(_count);
            foreach (ExcelFormulaCellRecord record in Cells())
                if (record.TryGetPosition(out int row, out int column)) coordinates[new ExcelFormulaCell(record)] = (row, column);
            return _coordinates = coordinates;
        }

        internal override IEnumerable<string> MergedRanges() => _merged;

        internal override IReadOnlyList<ExcelFormulaTable> Tables() => _tables ??= _workbook.ReadTables(_entry);

        internal override bool HasTableHeaders => Tables().Count != 0;

        internal override bool IsTableHeader(int top, int left, int bottom, int right) => ExcelFormulaTables.HeaderIntersects(Tables(), top, left, bottom, right);

        // Every operand a formula reads asks whether it is a formula first, so a plain cell gets no handle for that.
        internal override ExcelFormulaCellRecord? FindFormula(int row, int column) {
            int index = FindIndex(row, column);
            return index >= 0 && _data[index].Record is { HasFormula: true } record ? record : null;
        }

        internal override (int Rows, int Columns) MeasureContent() {
            int rows = 0, columns = 0, position = 0;
            for (int index = 0; index < _count; index++) {
                ref ExcelXmlFormulaCellData cell = ref _data[index];
                if (!cell.HasValue && (cell.Record is not { } record || !new ExcelFormulaCell(record).HasContent)) continue;
                rows = Math.Max(rows, RowOf(index, ref position));
                columns = Math.Max(columns, cell.Column);
            }
            return (rows, columns);
        }

        internal override ExcelCellData ReadValue(int row, int column) =>
            ExcelFormulaValues.Read(Find(row, column), _workbook.SharedString);

        internal override bool TryReadPlainValue(int row, int column, out ExcelSheet.FormulaArgumentValue value) {
            value = default;
            int cellIndex = FindIndex(row, column);
            if (cellIndex < 0) return false;
            ref ExcelXmlFormulaCellData cell = ref _data[cellIndex];
            if (cell.Record is { } record && (record.HasFormula || record.HasInlineString)) return false;
            if (cell.Type is null or ExcelCellValueType.Number) {
                if (cell.TryGetNumber(out double number)) {
                    value = ExcelSheet.FormulaArgumentValue.FromNumber(number, sourceCellKind: ExcelCellDataKind.Number);
                    return true;
                }
                string? text = cell.Value;
                if (!OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double parsed)) return false;
                value = new ExcelSheet.FormulaArgumentValue(parsed, text, sourceCellKind: ExcelCellDataKind.Number);
                return true;
            }
            if (cell.Type != ExcelCellValueType.SharedString) return false;
            int index;
            if (cell.TryGetNumber(out double stored)) {
                if (!(stored >= 0D && stored <= int.MaxValue) || stored != Math.Floor(stored)) return false;
                index = (int)stored;
            } else if (cell.Value is not { Length: > 0 } shared
                || !int.TryParse(shared, NumberStyles.None, CultureInfo.InvariantCulture, out index)) return false;
            value = new ExcelSheet.FormulaArgumentValue(null, _workbook.SharedString(index) ?? string.Empty, sourceCellKind: ExcelCellDataKind.Text);
            return true;
        }

        private bool TryParse() {
            try {
                using var source = ExcelDocument.OpenSnapshot(PackageBytes);
                using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
                if (!package.PartExists(_entry.PartName)) return false;
                using Stream content = package.OpenPartOnce(_entry.PartName, out long length);
                OfficeXmlPullReader reader = OfficeXmlPullReader.OpenRows(content, length, package.Namespaces);
                try {
                    if (!Parse(reader, length)) return false;
                } finally {
                    reader.ReleaseRows();
                }
                EndRows();
                return true;
            } catch (Exception exception) when (exception is InvalidDataException or System.Xml.XmlException or IOException
                or FormatException or OverflowException) {
                return false;
            }
        }

        private bool Parse(OfficeXmlPullReader reader, long length) {
            int previousRow = 0;
            bool root = false;
            while (reader.Read()) {
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (reader.Depth == 1) {
                    if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "worksheet")) return false;
                    root = true;
                    continue;
                }
                if (reader.Depth != 2 || reader.NamespaceId != OfficeXmlNamespaces.SpreadsheetML) continue;
                if (reader.LocalNameEquals("dimension")) {
                    // The dimension sizes the cell array; a sparse sheet's wide dimension is capped by its size.
                    if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "ref", out string dimension)
                        && ExcelA1.TryParseRange(dimension, out int top, out int left, out int bottom, out int right)) {
                        long cells = Math.Min((long)(bottom - top + 1) * (right - left + 1), Math.Min(length / 24, 1 << 20));
                        if (cells > 16 && _count == 0) Reserve((int)cells);
                    }
                } else if (reader.LocalNameEquals("sheetCalcPr")) {
                    SheetRequestsFullCalculation = reader.TryGetAttribute(OfficeXmlNamespaces.None, "fullCalcOnLoad", out string full)
                        && full is "1" or "true";
                } else if (reader.LocalNameEquals("sheetData")) {
                    if (reader.IsEmptyElement) continue;
                    while (true) {
                        if (reader.NeedsRows) reader.NextRows();
                        if (!reader.Read()) break;
                        if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == 2) break;
                        if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 3) continue;
                        if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "row")) {
                            reader.SkipElement();
                            continue;
                        }
                        // The model places an unnumbered row by its cells and writes results into the elements it
                        // finds; such a sheet calculates through the model.
                        if (!TryReadRowNumber(reader, out int rowNumber)) return false;
                        if (rowNumber <= previousRow) LeaveOrder();
                        previousRow = rowNumber;
                        StartRow(rowNumber);
                        if (!reader.IsEmptyElement && !ParseRow(reader, rowNumber)) return false;
                    }
                } else if (reader.LocalNameEquals("mergeCells")) {
                    if (reader.IsEmptyElement) continue;
                    while (reader.Read()) {
                        if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == 2) break;
                        if (reader.NodeKind == OfficeXmlNodeKind.StartElement && reader.Depth == 3
                            && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "mergeCell")) {
                            _merged.Add(reader.TryGetAttribute(OfficeXmlNamespaces.None, "ref", out string merged) ? merged : string.Empty);
                        }
                    }
                }
            }
            return root;
        }

        private bool ParseRow(OfficeXmlPullReader reader, int rowNumber) {
            int previousColumn = 0;
            // An unprefixed cell or value then has the row's namespace.
            bool unprefixed = reader.ElementPrefix.Length == 0;
            while (true) {
                if (unprefixed && _inOrder) ReadPlainCells(reader, rowNumber, ref previousColumn);
                if (!reader.Read()) break;
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == 3) return true;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 4) continue;
                if (!reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "c")) {
                    reader.SkipElement();
                    continue;
                }
                int column = previousColumn + 1;
                int row = rowNumber;
                bool canonical = false;
                uint? style = null, cellMeta = null, valueMeta = null;
                ExcelCellValueType? type = null;
                bool cellMetaPresent = false;
                byte[] data = reader.Data;
                // The attributes are read from their bytes; only a reference that is not canonical becomes a string.
                for (int index = 0; index < reader.AttributeCount; index++) {
                    if (reader.GetAttributeNamespace(index, out _) != OfficeXmlNamespaces.None) continue;
                    reader.GetAttributeRawValue(index, out int start, out int length);
                    switch (reader.GetAttributeLocalName(index)) {
                        case "r":
                            if (TryParseCanonicalReference(data, start, length, out int explicitRow, out int explicitColumn)) {
                                row = explicitRow;
                                column = explicitColumn;
                                canonical = true;
                            } else {
                                // A reference written another way is placed differently by the model and the save.
                                return false;
                            }
                            break;
                        case "s":
                            if (TryParseUInt(reader, index, start, length, out uint parsedStyle)) style = parsedStyle;
                            break;
                        case "t":
                            type = Array.IndexOf(data, (byte)'&', start, length) >= 0 ? ParseType(reader.GetAttributeValue(index)) : ParseType(data, start, length);
                            break;
                        case "cm":
                            cellMetaPresent = true;
                            if (TryParseUInt(reader, index, start, length, out uint parsedCellMeta)) cellMeta = parsedCellMeta;
                            break;
                        case "vm":
                            if (TryParseUInt(reader, index, start, length, out uint parsedValueMeta)) valueMeta = parsedValueMeta;
                            break;
                    }
                }
                // A cell without a reference is placed by its position, which the model finds differently.
                if (!canonical || row != rowNumber) return false;
                if (column <= previousColumn) LeaveOrder();
                previousColumn = column;
                // A lookup by reference finds the first of several cells at one position.
                if (!_inOrder && _cells!.ContainsKey(Key(row, column))) {
                    reader.SkipElement();
                    continue;
                }
                int cellIndex = AddCell(new ExcelXmlFormulaCellData(column) { Style = style, Type = type });
                if (cellMetaPresent || valueMeta != null) {
                    ExcelXmlFormulaCellRecord.Details details = Handle(cellIndex, row).More;
                    details.CellMetaPresent = cellMetaPresent;
                    details.CellMeta = cellMeta;
                    details.ValueMeta = valueMeta;
                }
                if (!reader.IsEmptyElement) ParseCellChildren(reader, cellIndex, row);
                if (!_inOrder) _cells!.Add(Key(row, column), cellIndex);
                if (_data[cellIndex].Record is { HasFormula: true }) _formulas.Add(cellIndex);
            }
            return false;
        }

        private void ParseCellChildren(OfficeXmlPullReader reader, int cellIndex, int row) {
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == 4) return;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement || reader.Depth != 5) continue;
                if (reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "v")) {
                    ReadValue(reader, ref _data[cellIndex]);
                    continue;
                }
                ExcelXmlFormulaCellRecord.Details cell = Handle(cellIndex, row).More;
                if (reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "f")) {
                    if (cell.Formula) {
                        reader.SkipElement();
                        continue;
                    }
                    cell.Formula = true;
                    if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "t", out string kind)) {
                        cell.Kind = kind switch {
                            "shared" => ExcelFormulaKind.Shared,
                            "array" => ExcelFormulaKind.Array,
                            "dataTable" => ExcelFormulaKind.DataTable,
                            _ => ExcelFormulaKind.Normal,
                        };
                    }
                    if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "si", out string shared)
                        && uint.TryParse(shared, NumberStyles.None, CultureInfo.InvariantCulture, out uint sharedIndex)) cell.Shared = sharedIndex;
                    if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "ref", out string range)) cell.FormulaRange = range;
                    if (reader.TryGetAttribute(OfficeXmlNamespaces.None, "ca", out string calculate)) cell.Calculate = ParseBoolean(calculate);
                    cell.FormulaText = ReadElementText(reader);
                } else if (reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "is")) {
                    cell.Inline = true;
                    cell.InlineText = ReadInlineText(reader);
                } else {
                    cell.Children = true;
                    reader.SkipElement();
                }
            }
        }

        // The first value counts. A plain number that fills the element is read from its bytes and kept as the number.
        private void ReadValue(OfficeXmlPullReader reader, ref ExcelXmlFormulaCellData cell) {
            if (!reader.IsEmptyElement && !cell.HasValue) {
                ReadOnlySpan<byte> content = reader.Remaining;
                if (ExcelCanonicalNumber.TryReadPrefix(content, 0, out double number, out int end)
                    && end + 1 < content.Length && content[end] == (byte)'<' && content[end + 1] == (byte)'/') {
                    cell.SetNumber(number);
                    reader.SkipElement();
                    return;
                }
            }
            string text = ReadElementText(reader);
            if (!cell.HasValue) cell.Value = text;
        }

        private string ReadElementText(OfficeXmlPullReader reader) {
            if (reader.IsEmptyElement) return string.Empty;
            int depth = reader.Depth;
            _text.Clear();
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) break;
                if (reader.NodeKind == OfficeXmlNodeKind.Text) reader.AppendText(_text);
            }
            return _text.Length == 0 ? string.Empty : _text.ToString();
        }

        // The cell's own text element, or else its runs' text, as cell reads take it.
        private string ReadInlineText(OfficeXmlPullReader reader) {
            if (reader.IsEmptyElement) return string.Empty;
            int depth = reader.Depth;
            string? direct = null;
            StringBuilder runs = new StringBuilder();
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) break;
                if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                if (reader.Depth == depth + 1 && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "t")) {
                    string text = ReadElementText(reader);
                    direct ??= text;
                } else if (reader.Depth == depth + 2 && reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "t")) {
                    runs.Append(Utilities.ExcelSanitizer.DecodeXString(ReadElementText(reader)));
                } else if (reader.Depth == depth + 1 && !reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "r")) {
                    reader.SkipElement();
                }
            }
            return direct != null ? Utilities.ExcelSanitizer.DecodeXString(direct) : runs.ToString();
        }

        // A value written with character references is decoded first.
        private static bool TryParseUInt(OfficeXmlPullReader reader, int index, int start, int length, out uint value) =>
            TryParseUInt(reader.Data, start, length, out value)
            || Array.IndexOf(reader.Data, (byte)'&', start, length) >= 0
                && uint.TryParse(reader.GetAttributeValue(index), NumberStyles.None, CultureInfo.InvariantCulture, out value);

        private static bool TryParseUInt(byte[] data, int start, int length, out uint value) {
            value = 0U;
            if (length == 0 || length > 10) return false;
            ulong parsed = 0UL;
            for (int index = start; index < start + length; index++) {
                int digit = data[index] - (byte)'0';
                if ((uint)digit > 9U) return false;
                parsed = parsed * 10UL + (uint)digit;
            }
            if (parsed > uint.MaxValue) return false;
            value = (uint)parsed;
            return true;
        }

        // Upper-case column letters, then a row number without a leading zero.
        private static bool TryParseCanonicalReference(byte[] data, int start, int length, out int row, out int column) {
            row = column = 0;
            int index = start, end = start + length;
            while (index < end && data[index] >= (byte)'A' && data[index] <= (byte)'Z' && index - start < 3) {
                column = column * 26 + data[index] - (byte)'A' + 1;
                index++;
            }
            if (index == start || index == end || data[index] == (byte)'0' || end - index > 7) return false;
            for (; index < end; index++) {
                int digit = data[index] - (byte)'0';
                if ((uint)digit > 9U) return false;
                row = row * 10 + digit;
            }
            return row <= ExcelA1.MaxRows && column <= ExcelA1.MaxColumns;
        }

        private static ExcelCellValueType ParseType(byte[] data, int start, int length) {
            if (length == 1) {
                switch (data[start]) {
                    case (byte)'b': return ExcelCellValueType.Boolean;
                    case (byte)'n': return ExcelCellValueType.Number;
                    case (byte)'e': return ExcelCellValueType.Error;
                    case (byte)'s': return ExcelCellValueType.SharedString;
                    case (byte)'d': return ExcelCellValueType.Date;
                }
            } else if (length == 9 && Encoding.ASCII.GetString(data, start, length) == "inlineStr") {
                return ExcelCellValueType.InlineString;
            }
            return ExcelCellValueType.String;
        }

        private static ExcelCellValueType ParseType(string type) => type switch {
            "b" => ExcelCellValueType.Boolean,
            "n" => ExcelCellValueType.Number,
            "e" => ExcelCellValueType.Error,
            "s" => ExcelCellValueType.SharedString,
            "inlineStr" => ExcelCellValueType.InlineString,
            "d" => ExcelCellValueType.Date,
            _ => ExcelCellValueType.String,
        };

        private static bool? ParseBoolean(string value) => value switch {
            "1" or "true" => true,
            "0" or "false" => false,
            _ => null,
        };
    }

    /// <summary>The workbook-level parts formulas read from the package the workbook loaded.</summary>
    internal sealed class ExcelXmlFormulaWorkbookModel : ExcelFormulaWorkbookModel {
        private const string PivotTableRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "pivotTable";
        private const string SharedStringsRelationshipType = OfficeXmlNamespaces.TransitionalRelationshipTypePrefix + "sharedStrings";
        private readonly ExcelDocument _document;
        private readonly ExcelDeferredWorkbook _workbook;
        private readonly object _gate = new();
        private List<ExcelFormulaDefinedName>? _definedNames;
        private bool _fullCalculation;
        private SharedStringCache? _sharedStrings;
        private bool _workbookRead;

        internal ExcelXmlFormulaWorkbookModel(ExcelDocument document, ExcelDeferredWorkbook workbook, byte[] packageBytes) {
            _document = document;
            _workbook = workbook;
            PackageBytes = packageBytes;
        }

        internal byte[] PackageBytes { get; }

        internal ExcelDeferredWorkbook Workbook => _workbook;

        internal override bool HasCellMetadata => false;

        internal override ExcelCellMetadataIndex? CellMetadata => null;

        internal override List<ExcelFormulaSheetEntry> SheetEntries() {
            var entries = new List<ExcelFormulaSheetEntry>(_workbook.Sheets.Count);
            foreach (ExcelDeferredSheet sheet in _workbook.Sheets) entries.Add(new ExcelFormulaSheetEntry(sheet.Name, sheet.IsWorksheet, sheet));
            return entries;
        }

        internal override List<ExcelFormulaDefinedName> DefinedNames() {
            ReadWorkbook();
            return new List<ExcelFormulaDefinedName>(_definedNames!);
        }

        // An entry read before the workbook changed models is found again by its name.
        internal override ExcelSheet CreateSheet(ExcelFormulaSheetEntry entry) => entry.Element is ExcelDeferredSheet sheet
            ? new ExcelSheet(_document, sheet)
            : _document.FindSheetForFormulas(entry.Name ?? string.Empty) ?? throw new InvalidOperationException("The worksheet '" + entry.Name + "' is no longer part of the workbook.");

        /// <summary>Reads the workbook part and the shared strings; false when either needs the model.</summary>
        internal bool TryReadParts() {
            try {
                ReadWorkbook();
                SharedStringCache strings = ReadSharedStrings();
                _ = strings.Count;
                _sharedStrings = strings;
                return true;
            } catch (Exception exception) when (exception is InvalidDataException or System.Xml.XmlException or IOException
                or FormatException or OverflowException or XlsxTabularFastPathNotSupportedException or InvalidOperationException) {
                return false;
            }
        }

        internal override IEnumerable<(ExcelFormulaSheetEntry Sheet, ExcelFormulaTable Table)> Tables() {
            foreach (ExcelDeferredSheet sheet in _workbook.Sheets) {
                if (!sheet.IsWorksheet) continue;
                var entry = new ExcelFormulaSheetEntry(sheet.Name, true, sheet);
                foreach (ExcelFormulaTable table in ReadTables(sheet)) yield return (entry, table);
            }
        }

        internal override bool RequestsFullCalculation(ExcelSheet sheet) {
            ReadWorkbook();
            return _fullCalculation && !sheet.Document.RequestedCalculationForStaleResults || sheet.FormulaModel is ExcelXmlFormulaSheetModel { SheetRequestsFullCalculation: true };
        }

        internal string? SharedString(int index) {
            SharedStringCache? strings = _sharedStrings;
            if (strings == null) {
                lock (_gate) strings = _sharedStrings ??= ReadSharedStrings();
            }
            return strings.Get(index);
        }

        private SharedStringCache ReadSharedStrings() {
            using var source = ExcelDocument.OpenSnapshot(PackageBytes);
            using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
            string? part = package.GetRelatedPartName(_workbook.WorkbookPartName, SharedStringsRelationshipType);
            if (part == null || !package.PartExists(part)) return SharedStringCache.Empty(new ExcelReaderOptions());
            OfficePooledBytes bytes = package.ReadPart(part);
            int length = bytes.Length;
            byte[] copy;
            using (bytes) {
                copy = System.Buffers.ArrayPool<byte>.Shared.Rent(length);
                Buffer.BlockCopy(bytes.Array, 0, copy, 0, length);
            }
            // A plain ASCII table is indexed in place and decodes only the strings the formulas read.
            return SharedStringCache.BuildKeepingUnmarkedWhitespace(() => new OpenXmlPooledPartStream(copy, length), new ExcelReaderOptions());
        }

        internal bool HasPivotTables(ExcelDeferredSheet sheet) {
            using var source = ExcelDocument.OpenSnapshot(PackageBytes);
            using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
            foreach (OfficeOpcRelationship relationship in package.GetRelationships(sheet.PartName)) {
                if (string.Equals(relationship.Type, PivotTableRelationshipType, StringComparison.Ordinal)) return true;
            }
            return false;
        }

        private void ReadWorkbook() {
            if (_workbookRead) return;
            lock (_gate) {
                if (_workbookRead) return;
                var names = new List<ExcelFormulaDefinedName>();
                using (var source = ExcelDocument.OpenSnapshot(PackageBytes))
                using (OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true)) {
                    OfficeXmlPullReader reader = package.OpenXml(_workbook.WorkbookPartName, out OfficePooledBytes content, processMarkupCompatibility: false);
                    using (content) {
                        bool inNames = false, namesSeen = false;
                        while (reader.Read()) {
                            if (reader.NodeKind != OfficeXmlNodeKind.StartElement) continue;
                            if (reader.Depth == 2) {
                                inNames = false;
                                if (reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "definedNames") && !namesSeen) {
                                    inNames = namesSeen = true;
                                } else if (reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "calcPr")) {
                                    _fullCalculation = IsTrue(reader, "fullCalcOnLoad") || IsTrue(reader, "forceFullCalc");
                                }
                                continue;
                            }
                            if (reader.Depth != 3 || !inNames || !reader.IsElement(OfficeXmlNamespaces.SpreadsheetML, "definedName")) continue;
                            string? name = reader.TryGetAttribute(OfficeXmlNamespaces.None, "name", out string nameText) ? nameText : null;
                            uint? localSheetId = reader.TryGetAttribute(OfficeXmlNamespaces.None, "localSheetId", out string local)
                                && uint.TryParse(local, NumberStyles.None, CultureInfo.InvariantCulture, out uint parsedLocal) ? parsedLocal : null;
                            string text = ReadText(reader);
                            names.Add(new ExcelFormulaDefinedName(name, text, localSheetId));
                        }
                    }
                }
                _definedNames = names;
                _workbookRead = true;
            }
        }

        private static bool IsTrue(OfficeXmlPullReader reader, string attribute) =>
            reader.TryGetAttribute(OfficeXmlNamespaces.None, attribute, out string value) && value is "1" or "true";

        private static string ReadText(OfficeXmlPullReader reader) {
            if (reader.IsEmptyElement) return string.Empty;
            int depth = reader.Depth;
            var builder = new StringBuilder();
            while (reader.Read()) {
                if (reader.NodeKind == OfficeXmlNodeKind.EndElement && reader.Depth == depth) break;
                if (reader.NodeKind == OfficeXmlNodeKind.Text) builder.Append(reader.GetText());
            }
            return builder.ToString();
        }

        /// <summary>
        /// The tables of a worksheet, read from its table parts. When the workbook-wide read fails, only this worksheet's
        /// parts are read, so a damaged part elsewhere hides no tables here and a damaged part here throws.
        /// </summary>
        internal List<ExcelFormulaTable> ReadTables(ExcelDeferredSheet sheet) {
            List<ExcelTablePart>? tables = _document.TryGetDeferredTableParts(sheet);
            if (tables == null) {
                using var source = ExcelDocument.OpenSnapshot(PackageBytes);
                using OfficeOpcPackage package = OfficeOpcPackage.Open(source, leaveOpen: true);
                tables = ExcelTablePart.ReadSheetTables(package, sheet.PartName);
            }
            return tables.ConvertAll(table => table.ToFormulaTable());
        }
    }

    /// <summary>Table helpers shared by the formula models.</summary>
    internal static class ExcelFormulaTables {
        /// <summary>Whether the range covers a cell of the header row of a table that has one.</summary>
        internal static bool HeaderIntersects(IReadOnlyList<ExcelFormulaTable> tables, int top, int left, int bottom, int right) {
            foreach (ExcelFormulaTable table in tables) {
                if (table.HeaderRowCount == 0U
                    || !ExcelA1.TryParseRange(table.Reference ?? string.Empty, out int headerRow, out int firstColumn, out _, out int lastColumn)) continue;
                if (headerRow >= top && headerRow <= bottom && firstColumn <= right && lastColumn >= left) return true;
            }
            return false;
        }
    }

    /// <summary>Cell values as cell reads give them, from any model's cell record.</summary>
    internal static class ExcelFormulaValues {
        internal static ExcelCellData Read(ExcelFormulaCellRecord? cell, Func<int, string?> sharedString) {
            if (cell == null) return new ExcelCellData(ExcelCellDataKind.Blank, null);
            string? cached = cell.ResolveRichValueError(cell.ValueText);
            ExcelCellValueType? type = cell.ValueType;
            if (cell.HasFormula) {
                object? formulaValue = cached;
                if (cached != null) {
                    if (type == ExcelCellValueType.Boolean) {
                        formulaValue = cached == "1" || string.Equals(cached, "true", StringComparison.OrdinalIgnoreCase);
                    } else if (type is ExcelCellValueType.String or ExcelCellValueType.SharedString or ExcelCellValueType.InlineString) {
                        formulaValue = Text(cell, sharedString);
                        // Some producers and the binary formats store a text result as an index into the shared strings.
                        if (type == ExcelCellValueType.SharedString) cached = (string)formulaValue;
                    } else if (type != ExcelCellValueType.Error
                        && OfficeRoundTripText.TryParse(cached, NumberStyles.Float, CultureInfo.InvariantCulture, out double cachedNumber)) {
                        formulaValue = cachedNumber;
                    }
                }
                return ExcelCellData.ForFormula(formulaValue, type, cell.FormulaText, cached);
            }

            if (cell.ValueText == null && !cell.HasInlineString) return new ExcelCellData(ExcelCellDataKind.Blank, null);
            if (type == ExcelCellValueType.Boolean) {
                return new ExcelCellData(ExcelCellDataKind.Boolean, cached == "1" || string.Equals(cached, "true", StringComparison.OrdinalIgnoreCase), cachedText: cached);
            }
            if (type == ExcelCellValueType.Error) return new ExcelCellData(ExcelCellDataKind.Error, cached, cachedText: cached);

            string text = Text(cell, sharedString);
            if (type is ExcelCellValueType.String or ExcelCellValueType.SharedString or ExcelCellValueType.InlineString) {
                return new ExcelCellData(ExcelCellDataKind.Text, text, cachedText: text);
            }
            if (OfficeRoundTripText.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)) {
                return new ExcelCellData(ExcelCellDataKind.Number, number, cachedText: text);
            }
            return string.IsNullOrEmpty(text)
                ? new ExcelCellData(ExcelCellDataKind.Blank, null)
                : new ExcelCellData(ExcelCellDataKind.Text, text, cachedText: text);
        }

        /// <summary>The cell's text: its shared string, its inline string, or its value as written.</summary>
        internal static string Text(ExcelFormulaCellRecord cell, Func<int, string?> sharedString) {
            ExcelCellValueType? type = cell.ValueType;
            if (type == ExcelCellValueType.SharedString) {
                string? raw = cell.ValueText;
                return !string.IsNullOrEmpty(raw) && int.TryParse(raw, NumberStyles.None, CultureInfo.InvariantCulture, out int index)
                    ? sharedString(index) ?? string.Empty : string.Empty;
            }
            if (type == ExcelCellValueType.InlineString) return cell.InlineText;
            string text = cell.ResolveRichValueError(cell.ValueText) ?? string.Empty;
            return type == ExcelCellValueType.String ? Utilities.ExcelSanitizer.DecodeXString(text) : text;
        }
    }
}
