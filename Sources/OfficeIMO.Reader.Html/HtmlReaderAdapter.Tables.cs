using OfficeIMO.Html;

namespace OfficeIMO.Reader.Html;

internal static partial class HtmlReaderAdapter {
    // The largest column span HTML allows, and the widest row spans may build. A span beyond that counts as one column.
    private const int MaxHtmlColumnSpan = 1_000;
    private const int MaxHtmlSpannedColumns = 16_384;

    // Above this size, columns that exist only inside spans are left out, so a few attributes cannot allocate a huge grid.
    private const long MaxHtmlSparseGridCells = 1_000_000;

    private static ReaderTable MapHtmlTable(HtmlLogicalNode table, string? path, int blockIndex, string anchor, int tableIndex, int maxRows) {
        List<HtmlTableRow> rows = GetHtmlTableGrid(table);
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
        IReadOnlyList<IReadOnlyList<string>> values = rows.Skip(dataStart).Take(emittedRows).Select(row => BuildHtmlTableRow(row, columnCount, false)).ToArray();
        return new ReaderTable {
            Title = table.Children.FirstOrDefault(child => child.Kind == HtmlLogicalNodeKind.TableCaption)?.Text ?? "HTML table " + (tableIndex + 1).ToString(CultureInfo.InvariantCulture),
            Kind = "html-table",
            Location = BuildHtmlLocation(path, blockIndex, "table", anchor, tableIndex),
            Columns = columns,
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, values),
            Rows = values,
            TotalRowCount = totalRows,
            Truncated = emittedRows < totalRows
        };
    }

    /// <summary>
    /// Gives the chunks the tables of the rich projection in place of those parsed back from Markdown, whose cells carry
    /// Markdown markup and would count as different tables.
    /// </summary>
    internal static void ShareHtmlTables(IEnumerable<ReaderChunk> chunks, IReadOnlyList<ReaderTable> tables) {
        foreach (ReaderChunk chunk in chunks) {
            if (chunk.Tables == null) continue;
            chunk.Tables = tables.Count > 0 ? tables : null;
            tables = Array.Empty<ReaderTable>();
        }
    }

    // Positions covered by a merged cell stay empty, as in tables read from Word and Excel.
    private static IReadOnlyList<string> BuildHtmlTableRow(HtmlTableRow row, int columnCount, bool fallbacks) {
        var values = new string[columnCount];
        for (int index = 0; index < columnCount; index++) {
            values[index] = fallbacks ? "Column " + (index + 1).ToString(CultureInfo.InvariantCulture) : string.Empty;
        }
        foreach ((int column, HtmlLogicalNode cell) in row.Cells) {
            string value = GetHtmlCellText(cell);
            if (!string.IsNullOrWhiteSpace(value)) values[column] = value;
        }
        return values;
    }

    private static bool IsHtmlHeaderRow(HtmlTableRow row) {
        bool leadingHeaders = true;
        bool hasDataCell = row.Cells.Any(static cell => !IsHtmlColumnHeaderCell(cell.Cell));
        foreach ((_, HtmlLogicalNode cell) in row.Cells) {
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
    private static List<HtmlTableRow> GetHtmlTableGrid(HtmlLogicalNode table) {
        List<(HtmlLogicalNode Row, HtmlLogicalNode Group)> source = GetHtmlTableRows(table).ToList();
        var rows = new List<HtmlTableRow>(source.Count);
        // For each column, the first row that no earlier cell covers.
        var freeFrom = new List<int>();
        int groupEnd = 0;
        for (int rowIndex = 0; rowIndex < source.Count; rowIndex++) {
            (HtmlLogicalNode row, HtmlLogicalNode group) = source[rowIndex];
            if (rowIndex >= groupEnd) {
                // A row span ends with its thead, tbody or tfoot.
                groupEnd = rowIndex + 1;
                while (groupEnd < source.Count && ReferenceEquals(source[groupEnd].Group, group)) groupEnd++;
            }
            var cells = new List<(int Column, HtmlLogicalNode Cell)>();
            int column = 0;
            foreach (HtmlLogicalNode cell in row.Children) {
                if (cell.Kind != HtmlLogicalNodeKind.TableCell) continue;
                while (column < freeFrom.Count && freeFrom[column] > rowIndex) column++;
                int columnSpan = Math.Min(MaxHtmlColumnSpan, ReadHtmlSpan(cell, "colspan"));
                if (columnSpan == 0 || column + columnSpan > MaxHtmlSpannedColumns) columnSpan = 1;
                int rowSpan = ReadHtmlSpan(cell, "rowspan");
                int end = rowSpan == 0 ? groupEnd : Math.Min(groupEnd, rowIndex + rowSpan);
                cells.Add((column, cell));
                for (int covered = column; covered < column + columnSpan; covered++) {
                    if (covered < freeFrom.Count) freeFrom[covered] = Math.Max(freeFrom[covered], end);
                    else freeFrom.Add(end);
                }
                column += columnSpan;
            }
            rows.Add(new HtmlTableRow(cells, column, string.Equals(group.Name, "thead", StringComparison.OrdinalIgnoreCase)));
        }
        return rows.Count > 0 && (long)rows.Max(static row => row.ColumnCount) * rows.Count > MaxHtmlSparseGridCells
            ? RemoveHtmlSpanOnlyColumns(rows)
            : rows;
    }

    private static List<HtmlTableRow> RemoveHtmlSpanOnlyColumns(List<HtmlTableRow> rows) {
        Dictionary<int, int> columns = rows.SelectMany(static row => row.Cells).Select(static cell => cell.Column).Distinct()
            .OrderBy(static column => column).Select(static (column, index) => (column, index))
            .ToDictionary(static item => item.column, static item => item.index);
        return rows.Select(row => new HtmlTableRow(
            row.Cells.Select(cell => (columns[cell.Column], cell.Cell)).ToArray(), columns.Count, row.IsInTableHead)).ToList();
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
        internal HtmlTableRow(IReadOnlyList<(int Column, HtmlLogicalNode Cell)> cells, int columnCount, bool isInTableHead) {
            Cells = cells;
            ColumnCount = columnCount;
            IsInTableHead = isInTableHead;
        }

        internal IReadOnlyList<(int Column, HtmlLogicalNode Cell)> Cells { get; }
        internal int ColumnCount { get; }
        internal bool IsInTableHead { get; }
    }
}
