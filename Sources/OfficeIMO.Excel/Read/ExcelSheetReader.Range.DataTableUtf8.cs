using System.Data;
using System.Diagnostics.CodeAnalysis;

namespace OfficeIMO.Excel {
    internal sealed partial class ExcelSheetReader {
        // Rows held back to infer the column types from. A later value of another type moves all rows back into a buffer.
        private const int DataTableTypeSampleRows = 256;

        /// <summary>
        /// Reads the used range in one pass over the UTF-8 worksheet source the data readers use. Returns null when the
        /// used range needs a scan of its own or the source declines the worksheet; the XML reader takes those.
        /// </summary>
        internal DataTable? TryReadUsedRangeAsDataTable(bool headersInFirstRow, CancellationToken ct) {
            if (!CanUseXmlFastReader() || HasWorksheetTableParts()) return null;
            if (!TryCreateEnumerateCellsUtf8Source(ct, out ExcelUtf8RangeRowSource? source, out int firstRow, out int lastRow,
                    out int firstOrdinal, out int lastOrdinal, out _)) return null;
            using (source) {
                long cells = (long)(lastRow - firstRow + 1) * (lastOrdinal - firstOrdinal + 1);
                if (cells > _opt.MaxRangeCells || cells > int.MaxValue) return null;
                return TryBuildDataTableUtf8(source!, firstRow, lastRow, firstOrdinal, lastOrdinal, headersInFirstRow,
                    requireCellsAtEveryEdge: source!.BoundsAreDeclared, (int)cells, ct);
            }
        }

        private DataTable? TryReadRangeAsDataTableUtf8(int r1, int c1, int r2, int cols, bool headersInFirstRow, int workload, CancellationToken ct) {
            if (!CanUseXmlFastReader()) return null;
            ExcelUtf8RangeRowSource? source;
            try {
                if (!TryCreateUtf8SourceToWorksheetEnd(r1, c1, r2, cols, ct, out source)) return null;
            } catch (Exception exception) when (IsDeclinedByUtf8Source(exception)) {
                // Indexing checks the whole worksheet. The XML reader needs only the requested cells to be sound.
                return null;
            }
            using (source) {
                return TryBuildDataTableUtf8(source!, r1, r2, 0, cols - 1, headersInFirstRow, requireCellsAtEveryEdge: false, workload, ct);
            }
        }

        [UnconditionalSuppressMessage("Trimming", "IL2062", Justification = "Inferred worksheet column types are normalized to OfficeIMO's closed scalar set and are used only as DataColumn conversion tokens.")]
        private DataTable? TryBuildDataTableUtf8(ExcelUtf8RangeRowSource source, int firstRow, int lastRow, int firstOrdinal, int lastOrdinal,
            bool headersInFirstRow, bool requireCellsAtEveryEdge, int workload, CancellationToken ct) {
            int cols = lastOrdinal - firstOrdinal + 1;
            var builder = new DataTableBuilder(this, cols,
                // The declared height can be far above the rows; the table then grows with them.
                requireCellsAtEveryEdge ? 0 : lastRow - firstRow + (headersInFirstRow ? 0 : 1), ct);
            // Blank rows wait for a later row with cells, so an oversized dimension adds no empty tail.
            int blankRows = 0;
            // A declared dimension may be larger than the cells. It is the used range when a cell stands at every edge.
            bool top = false, left = false, right = false, bottom = false;
            try {
                for (int row = firstRow; row <= lastRow; row++) {
                    if (((row - firstRow) & 1023) == 0) ct.ThrowIfCancellationRequested();
                    object?[]? values = null;
                    if (source.SelectRow(row, ct, ct)) {
                        values = builder.RentRow();
                        bool any = false;
                        for (int column = 0; column < cols; column++) {
                            if (!source.IsCellPresent(firstOrdinal + column)) {
                                values[column] = null;
                                continue;
                            }
                            any = true;
                            source.ReadValue(firstOrdinal + column, XmlDataReaderTargetKind.None,
                                out _, out _, out _, out _, out _, out _, out values[column]);
                        }
                        if (any) {
                            top |= row == firstRow;
                            bottom |= row == lastRow;
                            left |= source.IsCellPresent(firstOrdinal);
                            right |= source.IsCellPresent(lastOrdinal);
                        }
                    }
                    if (row == firstRow && headersInFirstRow) builder.SetHeaders(values);
                    else if (values == null) blankRows++;
                    else {
                        for (; blankRows > 0; blankRows--) builder.Add(null);
                        if (!builder.Add(values)) return null;
                    }
                }
                // Cells after the last declared row and errors found behind the rows are reported here.
                source.CompleteStreaming(ct);
            } catch (Exception exception) when (IsDeclinedByUtf8Source(exception)) {
                // The XML reader reports a damaged worksheet the way it always has.
                return null;
            }
            if (requireCellsAtEveryEdge && !(top && left && right && bottom)) return null;
            for (; blankRows > 0; blankRows--) builder.Add(null);
            _opt.Execution.ReportDecision("ReadRangeAsDataTable", workload, ExcelExecutionMode.Sequential);
            return builder.Complete();
        }

        /// <summary>Infers the column types from the first rows and adds the following rows without keeping them.</summary>
        private sealed class DataTableBuilder {
            private readonly ExcelSheetReader _owner;
            private readonly int _cols;
            private readonly int _rowCount;
            private readonly CancellationToken _ct;
            private int _rowsUntilCancellationCheck = 1024;
            private readonly Type?[] _types;
            private object?[]? _headers;
            private List<object?[]?>? _buffered = new();
            private int _sampleRows = DataTableTypeSampleRows;
            private DataTable? _table;
            private object?[]? _row;
            private object[]? _blankRow;
            private bool _sawNegativeZero;

            internal DataTableBuilder(ExcelSheetReader owner, int cols, int rowCount, CancellationToken ct) {
                _owner = owner;
                _cols = cols;
                _rowCount = rowCount;
                _ct = ct;
                _types = new Type?[cols];
                if (!owner._opt.InferDataTableColumnTypes) {
                    for (int column = 0; column < cols; column++) _types[column] = typeof(object);
                }
            }

            /// <summary>An array for one row. Rows go to the table by value, so it is reused once the types are known.</summary>
            internal object?[] RentRow() => _table != null && _row != null ? _row : _row = new object?[_cols];

            internal void SetHeaders(object?[]? values) {
                _headers = values ?? new object?[_cols];
                _row = null;
            }

            /// <summary>Returns false when the rows already added can't be taken back exactly.</summary>
            internal bool Add(object?[]? values) {
                if (values != null) {
                    bool typesChanged = false;
                    for (int column = 0; column < _cols; column++) {
                        object? value = values[column];
                        if (value == null) continue;
                        if (value is double number && number == 0d && BitConverter.DoubleToInt64Bits(number) != 0) _sawNegativeZero = true;
                        Type? type = _types[column];
                        if (type == typeof(object) || value.GetType() == type) continue;
                        _types[column] = MergeDataTableColumnType(type, value);
                        typesChanged = true;
                    }
                    if (typesChanged && _table != null && !TakeRowsBack()) return false;
                }

                if (_table != null) {
                    AddToTable(values);
                    return true;
                }
                _buffered!.Add(values);
                if (_buffered.Count >= _sampleRows) CreateTable();
                return true;
            }

            internal DataTable Complete() {
                if (_table == null) CreateTable();
                _table!.EndLoadData();
                return _table;
            }

            private bool TakeRowsBack() {
                // Typed columns store -0 as 0, so a column that becomes an object column has to be read again.
                if (_sawNegativeZero) return false;
                DataTable table = _table!;
                _buffered = new List<object?[]?>(table.Rows.Count + 1);
                foreach (DataRow row in table.Rows) {
                    CheckCancellation();
                    _buffered.Add(row.ItemArray);
                }
                _sampleRows = int.MaxValue;
                _table = null;
                // The row that is being added came from the shared array and now stays in the buffer.
                _row = null;
                table.Dispose();
                return true;
            }

            [UnconditionalSuppressMessage("Trimming", "IL2062", Justification = "Inferred worksheet column types are normalized to OfficeIMO's closed scalar set and are used only as DataColumn conversion tokens.")]
            private void CreateTable() {
                ExcelReaderOptions options = _owner._opt;
                var table = new DataTable(_owner._sheetName);
                string[]? headers = _headers == null ? null : ExcelHeaderNameHelper.BuildUniqueHeaders(_cols,
                    column => ExcelCellValueText.FormatHeader(_headers[column], options.Culture), options.NormalizeHeaders);
                for (int column = 0; column < _cols; column++) {
                    table.Columns.Add(headers?[column] ?? $"Column{column + 1}", _types[column] ?? typeof(object));
                }
                table.MinimumCapacity = Math.Max(table.MinimumCapacity, _rowCount);
                table.BeginLoadData();
                _table = table;
                foreach (object?[]? row in _buffered!) AddToTable(row);
                _buffered = null;
                _row = null;
            }

            private void CheckCancellation() {
                if (--_rowsUntilCancellationCheck > 0) return;
                _rowsUntilCancellationCheck = 1024;
                _ct.ThrowIfCancellationRequested();
            }

            private void AddToTable(object?[]? values) {
                CheckCancellation();
                if (values == null) {
                    _table!.Rows.Add(_blankRow ??= CreateDbNullRow(_cols));
                    return;
                }
                for (int column = 0; column < values.Length; column++) values[column] ??= DBNull.Value;
                _table!.Rows.Add(values);
            }
        }
    }
}
