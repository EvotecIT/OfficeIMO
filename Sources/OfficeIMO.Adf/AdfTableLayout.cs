using OfficeIMO.Markdown;

namespace OfficeIMO.Adf;

/// <summary>
/// Places the cells of an ADF table in their columns. Markdown text has no merged cells, so the text keeps an empty cell in each
/// covered column and <see cref="TryApply"/> restores the merged cells in the parsed Markdown model.
/// </summary>
internal sealed class AdfTableLayout {
    // A table nested in a table cell becomes text of that cell.
    internal bool IsNested { get; set; }
    /// <summary>The table as Markdown text, which identifies it among the parsed tables.</summary>
    internal string Text { get; set; } = string.Empty;

    private AdfTableLayout(string path, List<Cell>[] rows, int columnCount, int headerRowCount, bool hasMergedCells) {
        Path = path;
        Rows = rows;
        ColumnCount = columnCount;
        HeaderRowCount = headerRowCount;
        HasMergedCells = hasMergedCells;
    }

    internal string Path { get; }
    internal IReadOnlyList<IReadOnlyList<Cell>> Rows { get; }
    internal int ColumnCount { get; }
    /// <summary>The leading rows that hold header cells only, or 1 when the header can't be told from the body.</summary>
    internal int HeaderRowCount { get; }
    internal bool HasMergedCells { get; }
    internal bool NeedsModel => HasMergedCells || HeaderRowCount > 1;

    internal static AdfTableLayout Create(IReadOnlyList<AdfNode> sourceRows, string path, AdfProcessingOptions limits) {
        int headerRowCount = 0;
        while (headerRowCount < sourceRows.Count && sourceRows[headerRowCount].Content.All(static cell => cell.Type == "tableHeader")) headerRowCount++;
        if (headerRowCount == 0 || headerRowCount == sourceRows.Count) headerRowCount = 1;

        var rows = new List<Cell>[sourceRows.Count];
        // Per column, the first row below the cell that covers it, in the source and in the Markdown model.
        var sourceEnd = new List<int>();
        var modelEnd = new List<int>();
        bool merged = false;
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            limits.CancellationToken.ThrowIfCancellationRequested();
            // Merged cells can cover far more columns than the source has cells. Each takes at least three characters of a row.
            CheckSize(rowIndex + 1);
            var row = rows[rowIndex] = new List<Cell>();
            int column = 0;
            for (int index = 0; index < sourceRows[rowIndex].Content.Count; index++) {
                SkipCovered(row, rowIndex, ref column);
                AdfNode node = sourceRows[rowIndex].Content[index];
                int declaredColumns = Math.Max(1, node.GetInt32Attribute("colspan") ?? 1);
                int declaredRows = Math.Max(1, node.GetInt32Attribute("rowspan") ?? 1);
                int columnSpan = 1;
                while (columnSpan < declaredColumns && column + columnSpan < TableBlock.MaxEffectiveColumnCount
                    && (column + columnSpan >= sourceEnd.Count || sourceEnd[column + columnSpan] <= rowIndex)) columnSpan++;
                int sourceRowSpan = Math.Min(declaredRows, rows.Length - rowIndex);
                // The first header row stands alone in the Markdown model, and merged cells of the ones below it end with the header.
                int rowSpan = rowIndex == 0 ? 1 : rowIndex < headerRowCount ? Math.Min(sourceRowSpan, headerRowCount - rowIndex) : sourceRowSpan;
                merged |= columnSpan > 1 || rowSpan > 1;
                row.Add(new Cell(node, index, column, columnSpan, rowSpan, columnSpan < declaredColumns || rowSpan < declaredRows));
                for (int offset = 0; offset < columnSpan; offset++) {
                    while (sourceEnd.Count <= column + offset) {
                        sourceEnd.Add(0);
                        modelEnd.Add(0);
                    }
                    sourceEnd[column + offset] = rowIndex + sourceRowSpan;
                    modelEnd[column + offset] = rowIndex + rowSpan;
                }
                column += columnSpan;
            }
            while (column < sourceEnd.Count) {
                SkipCovered(row, rowIndex, ref column);
                if (column < sourceEnd.Count) row.Add(new Cell(null, -1, column++, 1, 1, false));
            }
        }

        // The last rows can add columns, which every row gets.
        CheckSize(rows.Length);
        return new AdfTableLayout(path, rows, sourceEnd.Count, headerRowCount, merged);

        void CheckSize(long rowCount) {
            if (rowCount * sourceEnd.Count * 3 > limits.MaxOutputCharacters) throw AdfGraphGuard.Limit("MaxOutputCharacters", limits.MaxOutputCharacters);
        }

        // A column that only the source covers gets an empty cell, so that the cells after it keep their columns.
        void SkipCovered(List<Cell> row, int rowIndex, ref int column) {
            for (; column < sourceEnd.Count && sourceEnd[column] > rowIndex; column++) {
                if (modelEnd[column] <= rowIndex) row.Add(new Cell(null, -1, column, 1, 1, false));
            }
        }
    }

    /// <summary>Stands for Markdown text from elsewhere, whose tables must not be taken for those of the document.</summary>
    internal static AdfTableLayout ForText(string path, string text) => new AdfTableLayout(path, Array.Empty<List<Cell>>(), 0, 1, false) { Text = text };

    /// <summary>The keys of the tables that <see cref="Text"/> is read as.</summary>
    internal IEnumerable<string> GetTableKeys(AdfProcessingOptions limits) =>
        MarkdownDocument.Parse(Text, new MarkdownLoadOptions { MaxInputCharacters = Math.Max(1, Text.Length), MaxNestingDepth = limits.MaxDepth })
            .DescendantsOfType<TableBlock>().Select(GetKey);

    /// <summary>The texts of all cells. Tables with the same key stand in the document in the order of their sources.</summary>
    internal static string GetKey(TableBlock table) {
        var key = new System.Text.StringBuilder();
        foreach (IReadOnlyList<string> row in table.Rows.Prepend(table.Headers)) {
            foreach (string text in row) key.Append(text).Append('\0');
            key.Append('\n');
        }
        return key.ToString();
    }

    /// <summary>Restores merged cells and header rows in the table parsed from this layout's text, unless its shape differs.</summary>
    internal bool TryApply(TableBlock table) {
        // The Markdown model places no cells beyond its column limit, so they stay in a plain table.
        if (ColumnCount > TableBlock.MaxEffectiveColumnCount || table.Headers.Count != ColumnCount || table.Rows.Count != Rows.Count - 1) return false;
        foreach (IReadOnlyList<string> texts in table.Rows) {
            if (texts.Count != ColumnCount) return false;
        }

        IReadOnlyList<TableCell> headerCells = table.HeaderCells;
        IReadOnlyList<IReadOnlyList<TableCell>> rowCells = table.RowCells;
        List<TableCell> headers = Select(Rows[0], headerCells);
        List<string> headerTexts = Rows[0].Select(cell => table.Headers[cell.Column]).ToList();
        var rows = new List<IReadOnlyList<TableCell>>();
        var rowTexts = new List<IReadOnlyList<string>>();
        for (int row = 1; row < Rows.Count; row++) {
            IReadOnlyList<string> texts = table.Rows[row - 1];
            rows.Add(Select(Rows[row], rowCells[row - 1]));
            rowTexts.Add(Rows[row].Select(cell => texts[cell.Column]).ToArray());
        }

        table.HeaderList.Clear();
        table.HeaderList.AddRange(headerTexts);
        table.RowList.Clear();
        table.RowList.AddRange(rowTexts);
        table.AdditionalHeaderRowCount = HeaderRowCount - 1;
        // A merged header has fewer cells than the table has columns.
        table.UseHeaderColumnCountForRendering = false;
        table.SetStructuredCells(headers, rows, table.ComputeContentSignature());
        return true;

        static List<TableCell> Select(IReadOnlyList<Cell> cells, IReadOnlyList<TableCell> source) {
            var selected = new List<TableCell>(cells.Count);
            foreach (Cell cell in cells) {
                TableCell target = source[cell.Column];
                target.ColumnSpan = cell.ColumnSpan;
                target.RowSpan = cell.RowSpan;
                selected.Add(target);
            }
            return selected;
        }
    }

    internal readonly struct Cell {
        internal Cell(AdfNode? node, int index, int column, int columnSpan, int rowSpan, bool isShortened) {
            Node = node;
            Index = index;
            Column = column;
            ColumnSpan = columnSpan;
            RowSpan = rowSpan;
            IsShortened = isShortened;
        }

        /// <summary>The source cell, or <see langword="null"/> for a column that needs an empty cell.</summary>
        internal AdfNode? Node { get; }
        /// <summary>The position of <see cref="Node"/> in its source row, or -1.</summary>
        internal int Index { get; }
        internal int Column { get; }
        internal int ColumnSpan { get; }
        internal int RowSpan { get; }
        /// <summary>Whether the Markdown model holds a smaller merged cell than the source.</summary>
        internal bool IsShortened { get; }
    }
}
