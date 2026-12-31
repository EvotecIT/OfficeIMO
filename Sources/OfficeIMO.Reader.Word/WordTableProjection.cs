using System.Globalization;
using OfficeIMO.Reader;
using OfficeIMO.Word;

namespace OfficeIMO.Reader.Word;

internal static class WordTableProjection {
    private const int MaximumProjectedCells = 1_000_000;

    internal static ReaderTable Map(
        WordTableInfo table,
        ReaderLocation location,
        int tableIndex,
        int maxRows) {
        bool hasHeaderRow = table.RepeatHeaderRow && table.Rows.Count > 0;
        int dataStart = hasHeaderRow ? 1 : 0;
        int totalRowCount = Math.Max(0, table.Rows.Count - dataStart);
        int emittedRowCount = maxRows > 0 ? Math.Min(totalRowCount, maxRows) : totalRowCount;
        if (table.LogicalColumnCount > MaximumProjectedCells / (emittedRowCount + 1L))
            throw ReaderLimit.Exceeded("word.MaxProjectedCells", MaximumProjectedCells);

        int columnCount = (int)table.LogicalColumnCount;
        IReadOnlyList<string> columns = hasHeaderRow
            ? BuildRowValues(table.Rows[0], columnCount, useFallbacks: true)
            : BuildFallbackColumns(columnCount);
        IReadOnlyList<IReadOnlyList<string>> rows = table.Rows.Skip(dataStart).Take(emittedRowCount)
            .Select(row => BuildRowValues(row, columnCount, useFallbacks: false))
            .ToArray();
        string? title = !string.IsNullOrWhiteSpace(table.Title)
            ? table.Title
            : !string.IsNullOrWhiteSpace(table.Description)
                ? table.Description
                : "Word table " + (tableIndex + 1).ToString(CultureInfo.InvariantCulture);
        return new ReaderTable {
            Title = title,
            Kind = "word-table",
            Location = location,
            Columns = columns,
            GeneratedColumns = ReaderTable.FindGeneratedColumns(columns, column => hasHeaderRow
                && table.Rows[0].Cells.Any(cell => cell.LogicalColumnIndex == column && !string.IsNullOrWhiteSpace(CellText(cell)))),
            ColumnProfiles = ReaderTableProfiler.CreateProfiles(columns, rows),
            Rows = rows,
            MergedCells = ReaderTableMergedCells.Create(table.Rows.Take(dataStart + emittedRowCount).SelectMany(static (row, index) =>
                row.Cells.Select(cell => (index, (int)cell.LogicalColumnIndex, cell.RowSpan, cell.ColumnSpan))), dataStart, columns, rows),
            TotalRowCount = totalRowCount,
            Truncated = emittedRowCount < totalRowCount
        };
    }

    private static IReadOnlyList<string> BuildRowValues(
        WordTableRowInfo row,
        int columnCount,
        bool useFallbacks) {
        var values = new string[columnCount];
        for (int columnIndex = 0; columnIndex < columnCount; columnIndex++) {
            values[columnIndex] = useFallbacks ? ColumnLabel(columnIndex) : string.Empty;
        }
        foreach (WordTableCellInfo cell in row.Cells) {
            string value = CellText(cell);
            if (!string.IsNullOrWhiteSpace(value)) values[(int)cell.LogicalColumnIndex] = value;
        }
        return values;
    }

    private static IReadOnlyList<string> BuildFallbackColumns(int count) =>
        Enumerable.Range(0, count).Select(ColumnLabel).ToArray();

    private static string ColumnLabel(int columnIndex) =>
        "Column " + (columnIndex + 1).ToString(CultureInfo.InvariantCulture);

    internal static OfficeDocumentDiagnostic? DescribeFlattenedStructure(WordTableInfo table, ReaderLocation location) {
        bool horizontal = table.HasGridSpans || table.HasHorizontalMerges;
        bool vertical = table.HasVerticalMerges;
        bool nested = table.Rows.Any(row => row.Cells.Any(cell => cell.HasNestedTables));
        if (!horizontal && !vertical && !nested) return null;

        var features = new Dictionary<string, string>(StringComparer.Ordinal);
        if (horizontal) features.Add("horizontalSpans", "true");
        if (vertical) features.Add("verticalSpans", "true");
        if (nested) features.Add("nestedTables", "true");
        return new OfficeDocumentDiagnostic {
            Category = OfficeDocumentDiagnosticCategory.Content,
            Code = "word-table-structure-flattened",
            Message = nested
                ? "The Word table holds nested tables, whose text is joined into the cell around them."
                    + (horizontal || vertical ? " " + MergedCellsMessage : string.Empty)
                : MergedCellsMessage,
            IsRecoverable = true,
            Location = location,
            Attributes = features
        };
    }

    private const string MergedCellsMessage = "Rows, text and Markdown show the text of a merged Word cell at its first position and leave the others it covers empty. ReaderTable.MergedCells lists the merged cells.";

    private static string CellText(WordTableCellInfo cell) => string.Join(" ", cell.Content
        .Select(static block => block switch {
            WordParagraphInfo paragraph => paragraph.Text,
            WordTableInfo table => string.Join(Environment.NewLine, table.Rows.Select(row => string.Join(" | ", row.Cells.Select(CellText)))),
            _ => string.Empty
        })
        .Where(static text => !string.IsNullOrWhiteSpace(text)));
}
