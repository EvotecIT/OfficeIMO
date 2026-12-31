namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>
        /// The worksheet cell behind each exported cell. A large sheet has millions of cells but every exported row and column
        /// comes from one worksheet row and column, so only those numbers are kept and addresses are made when asked for.
        /// </summary>
        private sealed class SheetCellReferences {
            private readonly int[] _rows, _columns;
            private Dictionary<(int Row, int Column), (int Row, int Column)>? _moved;

            internal SheetCellReferences(int[] rows, int[] columns) {
                _rows = rows;
                _columns = columns;
            }

            internal int RowCount => _rows.Length;
            internal int ColumnCount => _columns.Length;

            internal int SourceRow(int row) => _rows[row];
            internal int SourceColumn(int column) => _columns[column];

            internal (int Row, int Column) SourceCell(int row, int column) =>
                _moved != null && _moved.TryGetValue((row, column), out (int Row, int Column) cell) ? cell : (_rows[row], _columns[column]);

            /// <summary>The A1 address of the worksheet cell.</summary>
            internal string this[int row, int column] {
                get {
                    (int sourceRow, int sourceColumn) = SourceCell(row, column);
                    return ExcelA1.CellReference(sourceRow, sourceColumn);
                }
            }

            /// <summary>Gives one exported cell a worksheet cell outside its own row and column, such as the start of a mirrored merge.</summary>
            internal void SetSourceCell(int row, int column, (int Row, int Column) cell) => (_moved ??= new())[(row, column)] = cell;

            internal SheetCellReferences Select(IReadOnlyList<int> rows, IReadOnlyList<int> columns) =>
                new(rows.Select(row => _rows[row]).ToArray(), columns.Select(column => _columns[column]).ToArray());

            internal SheetCellReferences ReverseColumns() => new(_rows, _columns.AsEnumerable().Reverse().ToArray());

            internal static SheetCellReferences? PrependRows(SheetCellReferences? top, SheetCellReferences? body) =>
                top == null || body == null ? body ?? top : new(top._rows.Concat(body._rows).ToArray(), body._columns);

            internal static SheetCellReferences? JoinColumns(SheetCellReferences? left, SheetCellReferences? right) =>
                left == null || right == null ? right ?? left : new(right._rows, left._columns.Concat(right._columns).ToArray());
        }

        /// <summary>The worksheet cells that the exported ranges of a sheet cover.</summary>
        private sealed class ExportedCellSet {
            private readonly List<(HashSet<int> Rows, HashSet<int> Columns)> _ranges = new();

            internal void Add(SheetCellReferences references, int exportedRows) => _ranges.Add((
                new HashSet<int>(Enumerable.Range(0, Math.Min(exportedRows, references.RowCount)).Select(references.SourceRow)),
                new HashSet<int>(Enumerable.Range(0, references.ColumnCount).Select(references.SourceColumn))));

            internal bool Contains(int row, int column) => _ranges.Exists(range => range.Rows.Contains(row) && range.Columns.Contains(column));
        }

        private static SheetCellReferences? ReadCellReferenceData(string normalizedRange, int rowCount, int columnCount, VisibilityLayoutData? visibility = null) =>
            rowCount == 0 || columnCount == 0 || !ExcelA1.TryParseRange(normalizedRange, out int firstRow, out int firstColumn, out _, out _)
                ? null
                : new SheetCellReferences(
                    Enumerable.Range(0, rowCount).Select(row => firstRow + (visibility?.RowOffsets[row] ?? row)).ToArray(),
                    Enumerable.Range(0, columnCount).Select(column => firstColumn + (visibility?.ColumnOffsets[column] ?? column)).ToArray());
    }
}
