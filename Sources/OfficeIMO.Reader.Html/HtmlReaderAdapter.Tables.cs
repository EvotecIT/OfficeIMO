using OfficeIMO.Html;

namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    // The largest column span HTML allows, and the widest row spans may build. A span beyond that counts as one column.
    private const int MaxHtmlColumnSpan = 1_000;
    private const int MaxHtmlSpannedColumns = 16_384;

    // Above this size, columns that exist only inside spans are left out, so a few attributes cannot allocate a huge grid.
    private const long MaxHtmlSparseGridCells = 1_000_000;

    // The covered positions a table may pass over while its cells are placed.
    private const long MaxHtmlCoveredPositions = 16_000_000;

    private static ReaderTable MapHtmlTable(HtmlLogicalNode table, string? path, int blockIndex, string anchor, int tableIndex, int maxRows, List<string> warnings) {
        List<HtmlTableRow> rows = GetHtmlTableGrid(table, out bool isPacked);
        int columnCount = rows.Count == 0 ? 0 : rows.Max(static row => row.ColumnCount);
        bool hasHeaderRow = rows.Count > 0 && IsHtmlHeaderRow(rows[0]);
        IReadOnlyList<string> columns = hasHeaderRow
            ? BuildHtmlTableRow(rows[0], columnCount, true)
            : Enumerable.Range(1, columnCount)
                .Select(index => "Column " + index.ToString(CultureInfo.InvariantCulture))
                .ToArray();
        int dataStart = hasHeaderRow ? 1 : 0;
        int totalRows = Math.Max(0, rows.Count - dataStart);
        int emittedRows = maxRows > 0 ? Math.Min(totalRows, maxRows) : totalRows;
        string name = "HTML table " + (tableIndex + 1).ToString(CultureInfo.InvariantCulture);
        long maxCells = GetMaxHtmlGridCells(rows);
        if (isPacked) {
            warnings.Add(name + " would need more than " + maxCells.ToString("N0", CultureInfo.InvariantCulture)
                + " cells with the positions that its merged cells cover. Its values are listed from the first column instead.");
        }
        if (columnCount > 0 && maxCells / columnCount - 1 < emittedRows) {
            emittedRows = (int)Math.Max(0, maxCells / columnCount - 1);
            warnings.Add(name + " was truncated. Rows after " + emittedRows.ToString("N0", CultureInfo.InvariantCulture) + " of "
                + totalRows.ToString("N0", CultureInfo.InvariantCulture) + " were not read, because with " + columnCount.ToString("N0", CultureInfo.InvariantCulture)
                + " columns the table would need more than " + maxCells.ToString("N0", CultureInfo.InvariantCulture) + " cells.");
        }
        IReadOnlyList<IReadOnlyList<string>> values = rows.Skip(dataStart).Take(emittedRows).Select(row => BuildHtmlTableRow(row, columnCount, false)).ToArray();
        return new ReaderTable {
            Title = table.Children.FirstOrDefault(child => child.Kind == HtmlLogicalNodeKind.TableCaption)?.Text ?? name,
            Kind = "html-table",
            Location = BuildHtmlLocation(path, blockIndex, "table", anchor, tableIndex),
            Columns = columns,
            GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, column => hasHeaderRow
                && rows[0].Cells.Any(cell => cell.Column == column && !string.IsNullOrWhiteSpace(GetHtmlCellText(cell.Cell)))),
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, values),
            Rows = values,
            MergedCells = ReaderTableMergedCells.Create(rows.Take(dataStart + emittedRows).SelectMany(static (row, index) =>
                row.Cells.Select(cell => (index, cell.Column, cell.RowSpan, cell.ColumnSpan))), dataStart, columns, values),
            TotalRowCount = totalRows,
            Truncated = emittedRows < totalRows
        };
    }

    /// <summary>
    /// Gives the chunks the tables of the rich projection in place of those parsed back from Markdown, whose cells carry
    /// Markdown markup and would count as different tables.
    /// </summary>
    internal static void ShareHtmlTables(IEnumerable<ReaderChunk> chunks, IReadOnlyList<ReaderTable> tables) {
        ReaderChunk[] holders = chunks.Where(static chunk => chunk.Tables != null).ToArray();
        if (holders.Length == 0) return;
        // Both list the tables in document order. Markdown can lack some, such as a table inside a table, so tables of the
        // same size are paired then, and a table without a pair stays with the pair before it.
        bool sameTables = holders.Sum(static chunk => chunk.Tables!.Count) == tables.Count;
        var shared = holders.Select(static _ => new List<ReaderTable>()).ToArray();
        int next = 0, last = 0;
        for (int index = 0; index < holders.Length; index++) {
            foreach (ReaderTable parsed in holders[index].Tables!) {
                int match = next;
                while (!sameTables && match < tables.Count && !HasSameSize(tables[match], parsed)) match++;
                if (match >= tables.Count) continue;
                while (next < match) shared[last].Add(tables[next++]);
                shared[index].Add(tables[next++]);
                last = index;
            }
        }
        while (next < tables.Count) shared[last].Add(tables[next++]);
        for (int index = 0; index < holders.Length; index++) {
            holders[index].Tables = shared[index].Count > 0 ? shared[index].ToArray() : null;
        }
    }

    // Markdown writes an empty header above a table without one.
    private static bool HasSameSize(ReaderTable table, ReaderTable parsed) =>
        table.Columns.Count == parsed.Columns.Count && table.TotalRowCount == parsed.TotalRowCount;

    // Positions covered by a merged cell stay empty, as in tables read from Word and Excel.
    private static IReadOnlyList<string> BuildHtmlTableRow(HtmlTableRow row, int columnCount, bool fallbacks) {
        var values = new string[columnCount];
        for (int index = 0; index < columnCount; index++) {
            values[index] = fallbacks ? "Column " + (index + 1).ToString(CultureInfo.InvariantCulture) : string.Empty;
        }
        foreach ((int column, HtmlLogicalNode cell, _, _) in row.Cells) {
            string value = GetHtmlCellText(cell);
            if (!string.IsNullOrWhiteSpace(value)) values[column] = value;
        }
        return values;
    }

    private static bool IsHtmlHeaderRow(HtmlTableRow row) {
        bool leadingHeaders = true;
        bool hasDataCell = row.Cells.Any(static cell => !IsHtmlColumnHeaderCell(cell.Cell));
        foreach ((_, HtmlLogicalNode cell, _, _) in row.Cells) {
            if (!IsHtmlColumnHeaderCell(cell)) {
                leadingHeaders = false;
                continue;
            }
            // Without a declared scope, a header before data cells names its row: <th>Name</th><td>Ada</td>.
            if (!leadingHeaders || !hasDataCell || row.IsInTableHead
                || cell.Attributes.TryGetValue("role", out string? role) && ContainsHtmlToken(role, "columnheader")
                || cell.Attributes.TryGetValue("scope", out string? scope) && scope.Trim().StartsWith("col", StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }
        return false;
    }

    private static bool IsHtmlColumnHeaderCell(HtmlLogicalNode cell) {
        if (cell.Attributes.TryGetValue("role", out string? role)) {
            if (ContainsHtmlToken(role, "columnheader")) return true;
            if (ContainsHtmlToken(role, "rowheader")) return false;
        }
        return string.Equals(cell.Name, "th", StringComparison.OrdinalIgnoreCase)
            && !(cell.Attributes.TryGetValue("scope", out string? scope) && scope.Trim().StartsWith("row", StringComparison.OrdinalIgnoreCase));
    }

    /// <summary>Places cells in the columns they occupy once row and column spans are applied.</summary>
    private static List<HtmlTableRow> GetHtmlTableGrid(HtmlLogicalNode table, out bool isPacked) {
        isPacked = false;
        List<(HtmlLogicalNode Row, HtmlLogicalNode Group)> source = GetHtmlTableRows(table).ToList();
        var rows = new List<HtmlTableRow>(source.Count);
        // For each column, the first row that no earlier cell covers.
        var freeFrom = new List<int>();
        int groupEnd = 0;
        long coveredPositions = 0;
        for (int rowIndex = 0; rowIndex < source.Count; rowIndex++) {
            (HtmlLogicalNode row, HtmlLogicalNode group) = source[rowIndex];
            if (rowIndex >= groupEnd) {
                // A row span ends with its thead, tbody or tfoot.
                groupEnd = rowIndex + 1;
                while (groupEnd < source.Count && ReferenceEquals(source[groupEnd].Group, group)) groupEnd++;
            }
            var cells = new List<(int Column, HtmlLogicalNode Cell, int RowSpan, int ColumnSpan)>();
            int column = 0;
            foreach (HtmlLogicalNode cell in row.Children) {
                if (cell.Kind != HtmlLogicalNodeKind.TableCell) continue;
                while (column < freeFrom.Count && freeFrom[column] > rowIndex) {
                    column++;
                    coveredPositions++;
                }
                if (coveredPositions > MaxHtmlCoveredPositions) {
                    isPacked = true;
                    return PackHtmlTableRows(source);
                }
                int columnSpan = Math.Min(MaxHtmlColumnSpan, ReadHtmlSpan(cell, "colspan"));
                if (columnSpan == 0 || column + columnSpan > MaxHtmlSpannedColumns) columnSpan = 1;
                int rowSpan = ReadHtmlSpan(cell, "rowspan");
                int end = rowSpan == 0 ? groupEnd : Math.Min(groupEnd, rowIndex + rowSpan);
                cells.Add((column, cell, end - rowIndex, columnSpan));
                for (int covered = column; covered < column + columnSpan; covered++) {
                    if (covered < freeFrom.Count) freeFrom[covered] = Math.Max(freeFrom[covered], end);
                    else freeFrom.Add(end);
                }
                column += columnSpan;
            }
            rows.Add(new HtmlTableRow(cells, column, string.Equals(group.Name, "thead", StringComparison.OrdinalIgnoreCase)));
        }
        if (GetHtmlGridCells(rows) <= MaxHtmlSparseGridCells) return rows;
        rows = RemoveHtmlSpanOnlyColumns(rows);
        if (GetHtmlGridCells(rows) <= GetMaxHtmlGridCells(rows)) return rows;
        List<HtmlTableRow> packed = PackHtmlTableRows(source);
        isPacked = GetHtmlGridCells(packed) < GetHtmlGridCells(rows);
        return isPacked ? packed : rows;
    }

    private static long GetHtmlGridCells(List<HtmlTableRow> rows) =>
        rows.Count == 0 ? 0 : (long)rows.Max(static row => row.ColumnCount) * rows.Count;

    /// <summary>The grid may exceed the fixed limit only as far as the table has cells to fill it.</summary>
    private static long GetMaxHtmlGridCells(List<HtmlTableRow> rows) =>
        Math.Max(MaxHtmlSparseGridCells, 4 * rows.Sum(static row => (long)row.Cells.Count));

    /// <summary>Lists the cells of each row from the first column, without the positions that merged cells cover.</summary>
    private static List<HtmlTableRow> PackHtmlTableRows(List<(HtmlLogicalNode Row, HtmlLogicalNode Group)> source) => source.Select(static item => {
        (int, HtmlLogicalNode, int, int)[] cells = item.Row.Children.Where(static cell => cell.Kind == HtmlLogicalNodeKind.TableCell)
            .Select(static (cell, index) => (index, cell, 1, 1)).ToArray();
        return new HtmlTableRow(cells, cells.Length, string.Equals(item.Group.Name, "thead", StringComparison.OrdinalIgnoreCase));
    }).ToList();

    private static List<HtmlTableRow> RemoveHtmlSpanOnlyColumns(List<HtmlTableRow> rows) {
        int[] columns = rows.SelectMany(static row => row.Cells).Select(static cell => cell.Column).Distinct()
            .OrderBy(static column => column).ToArray();
        // A span keeps the columns left of those it covered.
        return rows.Select(row => new HtmlTableRow(row.Cells.Select(cell => {
            int column = Array.BinarySearch(columns, cell.Column);
            int end = Array.BinarySearch(columns, cell.Column + cell.ColumnSpan);
            return (column, cell.Cell, cell.RowSpan, (end < 0 ? ~end : end) - column);
        }).ToArray(), columns.Length, row.IsInTableHead)).ToList();
    }

    /// <summary>Reads a span: 1 when absent or invalid, 0 for a row span that reaches the end of its row group.</summary>
    private static int ReadHtmlSpan(HtmlLogicalNode cell, string attribute) =>
        cell.Attributes.TryGetValue(attribute, out string? value) && HtmlIntegerSemantics.TryParseInteger(value, out int span) && span >= 0
            ? Math.Min(span, 65_534)
            : 1;

    private static IEnumerable<(HtmlLogicalNode Row, HtmlLogicalNode Group)> GetHtmlTableRows(HtmlLogicalNode node) {
        foreach (HtmlLogicalNode child in node.Children) {
            if (child.Kind == HtmlLogicalNodeKind.Table) continue;
            if (child.Kind == HtmlLogicalNodeKind.TableRow) yield return (child, node);
            foreach (var row in GetHtmlTableRows(child)) yield return row;
        }
    }

    private sealed class HtmlTableRow {
        internal HtmlTableRow(IReadOnlyList<(int Column, HtmlLogicalNode Cell, int RowSpan, int ColumnSpan)> cells, int columnCount, bool isInTableHead) {
            Cells = cells;
            ColumnCount = columnCount;
            IsInTableHead = isInTableHead;
        }

        internal IReadOnlyList<(int Column, HtmlLogicalNode Cell, int RowSpan, int ColumnSpan)> Cells { get; }
        internal int ColumnCount { get; }
        internal bool IsInTableHead { get; }
    }
}
