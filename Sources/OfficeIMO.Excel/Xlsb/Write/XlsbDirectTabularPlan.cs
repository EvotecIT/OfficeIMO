using System.Buffers;

namespace OfficeIMO.Excel.Xlsb.Write {
    /// <summary>
    /// Captures a bounded native cell snapshot before writing a ZIP destination.
    /// The snapshot prevents a second read of mutable input during emission and
    /// lets the worksheet stream without retaining its complete BIFF12 payload.
    /// </summary>
    internal sealed partial class XlsbDirectTabularPlan : IDisposable {
        private const int MaximumCellSlots = 1_048_576;
        internal const byte DateKind = 5;
        private readonly int _cellSlots;
        private int _initialTextCapacity;
        private byte[] _kinds = Array.Empty<byte>();
        private ulong[] _payloads = Array.Empty<ulong>();
        private string?[]? _texts;
        private int _textCount;

        private XlsbDirectTabularPlan(int rowCount, int columnCount, bool sharedStrings, double[]? dateColumnWidths) {
            DateColumnWidths = dateColumnWidths;
            RowCount = rowCount;
            ColumnCount = columnCount;
            UsesSharedStrings = sharedStrings;
            _cellSlots = checked(rowCount * columnCount);
        }

        internal int RowCount { get; }
        internal int ColumnCount { get; }
        internal bool UsesSharedStrings { get; }
        internal double[]? DateColumnWidths { get; }
        internal uint DateStyle { get; private set; }
        internal byte KindAt(int slot) => _kinds[slot];
        internal ulong PayloadAt(int slot) => _payloads[slot];
        internal string TextAt(int slot) => _texts![checked((int)_payloads[slot])]!;

        /// <summary>Large tables retain the existing staged worksheet route.</summary>
        internal static bool CanCapture(ExcelDirectTabularSource source) =>
            ((long)source.Rows.RowCount + (source.IncludeHeaderRow ? 1 : 0)) * source.Rows.ColumnCount <= MaximumCellSlots;

        internal static bool TryCreate(
            ExcelDateSystem dateSystem,
            ExcelSheet sheet,
            ExcelDirectTabularSource source,
            XlsbSharedStringTable? sharedStrings,
            CancellationToken cancellationToken,
            out XlsbDirectTabularPlan plan) {
            ExcelCellValueBuffer? bufferedCells = ExcelDocument.GetBufferedTabularCells(source.Rows);
            return bufferedCells != null && !source.IncludeHeaderRow && source.PreserveMissingValues
                ? TryCreateBuffered(dateSystem, sheet, source, bufferedCells, sharedStrings, cancellationToken, out plan)
                : TryCreateObjectRows(dateSystem, sheet, source, sharedStrings, cancellationToken, out plan);
        }

        /// <summary>Captures scalar values already held by a new workbook's owned worksheet.</summary>
        internal static bool TryCreateOwned(
            ExcelDateSystem dateSystem,
            ExcelDirectTabularSource source,
            ExcelCellValueBuffer cells,
            XlsbSharedStringTable? sharedStrings,
            CancellationToken cancellationToken,
            out XlsbDirectTabularPlan plan) =>
            TryCreateBuffered(dateSystem, sheet: null, source, cells, sharedStrings, cancellationToken, out plan);

        private static bool TryCreateObjectRows(
            ExcelDateSystem dateSystem,
            ExcelSheet sheet,
            ExcelDirectTabularSource source,
            XlsbSharedStringTable? sharedStrings,
            CancellationToken cancellationToken,
            out XlsbDirectTabularPlan plan) {
            IExcelSheetTabularRowSource rows = source.Rows;
            int rowOffset = source.IncludeHeaderRow ? 1 : 0;
            var candidate = CreateCandidate(source, sharedStrings);
            bool captured = false;
            try {
                candidate.InitializeStorage(source, sharedStrings, cancellationToken);
                if (source.IncludeHeaderRow) {
                    for (int column = 0; column < rows.ColumnCount; column++) {
                        candidate.CaptureText(column, rows.GetColumnName(column), sharedStrings);
                    }
                }
                object?[]? flatValues = rows.TryGetFlatValues(out object?[] values, out int flatColumnCount)
                    && flatColumnCount == rows.ColumnCount
                    && values.Length == checked(rows.RowCount * rows.ColumnCount)
                        ? values
                        : null;
                ExcelTabularCellValues? typedCells = flatValues == null ? ExcelDocument.GetTypedTabularCells(rows) : null;
                if (typedCells != null && (typedCells.ColumnCount != rows.ColumnCount || typedCells.RowCount != rows.RowCount)) typedCells = null;
                uint? dateStyle = null;
                for (int row = 0; row < rows.RowCount; row++) {
                    if ((row & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                    object?[]? bufferedRow = flatValues == null
                        && typedCells == null
                        && rows.TryGetBufferedRow(row, out object?[]? valuesRow)
                        && valuesRow?.Length == rows.ColumnCount
                            ? valuesRow
                            : null;
                    int rowStart = checked((row + rowOffset) * rows.ColumnCount);
                    for (int column = 0; column < rows.ColumnCount; column++) {
                        int slot = rowStart + column;
                        int sourceIndex = row * rows.ColumnCount + column;
                        bool isDate;
                        DateTime date = default;
                        ExcelDirectTabularValue value = default;
                        if (typedCells != null) {
                            isDate = typedCells.GetKind(sourceIndex) == ExcelBufferedCellKind.DateTime;
                            if (isDate) date = typedCells.GetDateTime(sourceIndex);
                            else value = typedCells.Normalize(sourceIndex, source.PreserveMissingValues);
                        } else {
                            object? rawValue = flatValues != null ? flatValues[sourceIndex]
                                : bufferedRow != null ? bufferedRow[column] : rows.GetValue(row, column);
                            isDate = rawValue is DateTime;
                            if (isDate) date = (DateTime)rawValue!;
                            else value = ExcelDirectTabularValue.Normalize(rawValue, source.PreserveMissingValues);
                        }
                        if (isDate) {
                            double serial = ExcelDateSystemConverter.ToSerial(date, dateSystem);
                            dateStyle ??= sheet.GetOrCreateDirectTabularDateStyle(source.UseCellValueNumberFormats);
                            candidate._kinds[slot] = DateKind;
                            candidate._payloads[slot] = unchecked((ulong)BitConverter.DoubleToInt64Bits(serial));
                            continue;
                        }
                        if (value.Kind == ExcelDirectTabularValueKind.Unsupported) {
                            plan = null!;
                            return false;
                        }
                        candidate._kinds[slot] = (byte)value.Kind;
                        switch (value.Kind) {
                            case ExcelDirectTabularValueKind.Text:
                                candidate.CaptureText(slot, value.Text ?? string.Empty, sharedStrings);
                                break;
                            case ExcelDirectTabularValueKind.Number:
                                candidate._payloads[slot] = unchecked((ulong)BitConverter.DoubleToInt64Bits(value.Number));
                                break;
                            case ExcelDirectTabularValueKind.Boolean:
                                candidate._payloads[slot] = value.Boolean ? 1UL : 0UL;
                                break;
                        }
                    }
                }
                cancellationToken.ThrowIfCancellationRequested();
                candidate.DateStyle = dateStyle ?? 0U;
                plan = candidate;
                captured = true;
                return true;
            } finally {
                if (!captured) candidate.Dispose();
            }
        }

        private static XlsbDirectTabularPlan CreateCandidate(
            ExcelDirectTabularSource source, XlsbSharedStringTable? sharedStrings) {
            int totalRows = checked(source.Rows.RowCount + (source.IncludeHeaderRow ? 1 : 0));
            if (totalRows > 1_048_576 || source.Rows.ColumnCount > 16_384) {
                throw new NotSupportedException("Native XLSB saving supports 1,048,576 rows and 16,384 columns per worksheet.");
            }
            if (!CanCapture(source)) throw new ArgumentOutOfRangeException(nameof(source));
            return new XlsbDirectTabularPlan(totalRows, source.Rows.ColumnCount, sharedStrings != null, source.DateColumnWidths);
        }

        private void InitializeStorage(ExcelDirectTabularSource source,
            XlsbSharedStringTable? sharedStrings, CancellationToken cancellationToken) {
            if (sharedStrings == null) _initialTextCapacity = EstimateInitialTextCapacity(source, cancellationToken);
            if (_cellSlots != 0) {
                _kinds = ArrayPool<byte>.Shared.Rent(_cellSlots);
                _payloads = ArrayPool<ulong>.Shared.Rent(_cellSlots);
            }
        }

        private int EstimateInitialTextCapacity(ExcelDirectTabularSource source, CancellationToken cancellationToken) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!source.PreserveMissingValues) return _cellSlots;
            int textColumns = 0;
            for (int column = 0; column < ColumnCount; column++) {
                if ((column & 1023) == 0) cancellationToken.ThrowIfCancellationRequested();
                Type? columnType = source.Rows.GetColumnType(column);
                if (columnType == null) return _cellSlots;
                columnType = Nullable.GetUnderlyingType(columnType) ?? columnType;
                TypeCode typeCode = Type.GetTypeCode(columnType);
                if (typeCode == TypeCode.String) textColumns++;
                else if (typeCode == TypeCode.Object) return _cellSlots;
            }
            cancellationToken.ThrowIfCancellationRequested();
            // Metadata only guides the first rent. Capture still uses actual
            // values and grows when a mutable source exceeds this estimate.
            return checked((source.IncludeHeaderRow ? ColumnCount : 0) + source.Rows.RowCount * textColumns);
        }

        private void CaptureText(int slot, string text, XlsbSharedStringTable? sharedStrings) {
            CoerceValueHelper.ValidateSharedStringLength(text, nameof(text));
            _kinds[slot] = (byte)ExcelDirectTabularValueKind.Text;
            if (sharedStrings != null) {
                _payloads[slot] = checked((ulong)sharedStrings.GetOrAdd(text));
            } else {
                if (_texts == null || _textCount == _texts.Length) GrowTextBuffer();
                // Inline text needs no numeric payload, so its slot can address a
                // compact reference array instead of reserving one per cell.
                _payloads[slot] = checked((ulong)_textCount);
                _texts![_textCount++] = text;
            }
        }

        private void GrowTextBuffer() {
            int capacity = _texts == null ? Math.Min(Math.Max(1, _initialTextCapacity), _cellSlots)
                : Math.Min(checked(_texts.Length * 2), _cellSlots);
            string?[] expanded = ArrayPool<string?>.Shared.Rent(capacity);
            if (_texts != null) {
                Array.Copy(_texts, expanded, _textCount);
                ArrayPool<string?>.Shared.Return(_texts, clearArray: true);
            }
            _texts = expanded;
        }

        public void Dispose() {
            byte[] kinds = _kinds;
            ulong[] payloads = _payloads;
            string?[]? texts = _texts;
            _kinds = Array.Empty<byte>();
            _payloads = Array.Empty<ulong>();
            _texts = null;
            _textCount = 0;
            if (kinds.Length != 0) ArrayPool<byte>.Shared.Return(kinds, clearArray: true);
            if (payloads.Length != 0) ArrayPool<ulong>.Shared.Return(payloads, clearArray: true);
            if (texts != null) ArrayPool<string?>.Shared.Return(texts, clearArray: true);
        }
    }
}
