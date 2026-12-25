namespace OfficeIMO.Pdf;

public partial class PdfTableStyle {
    /// <summary>
    /// Whether the first column is drawn on the right. Column settings of such a style are already stored in drawing order,
    /// so column 0 is the leftmost column on the page.
    /// </summary>
    internal bool IsRightToLeft { get; private set; }

    /// <summary>Position of a drawn cell in reading order.</summary>
    internal int GetReadingOrder(int column) => IsRightToLeft ? -column : column;

    /// <summary>The column alignment as authored; Start when the column has none.</summary>
    internal OfficeAlignment GetLogicalAlignment(int column) =>
        _logicalAlignments != null && column < _logicalAlignments.Count ? _logicalAlignments[column] : OfficeAlignment.Start;

    /// <summary>
    /// Copies this style for a table of <paramref name="columns"/> columns whose first column is on the right.
    /// <paramref name="columnSpans"/> holds the span of every merged cell by its row and first logical column.
    /// </summary>
    internal PdfTableStyle ToRightToLeft(int columns, IReadOnlyDictionary<(int Row, int Column), int> columnSpans) {
        PdfTableStyle style = Clone();
        style.IsRightToLeft = true;
        style.CaptionAlignment = PdfDocument.MirrorLogical(_captionAlign);
        // Columns without an alignment start at the right edge of their cells. A list longer than the table keeps failing validation.
        style.Alignments = Enumerable.Range(0, Math.Max(columns, _logicalAlignments?.Count ?? 0))
            .Select(column => PdfDocument.MirrorLogical(GetLogicalAlignment(MirrorColumn(column, 1)))).ToList();
        style.VerticalAlignments = Reverse(VerticalAlignments, OfficeTextVerticalAlignment.Top);
        style.BodyColumnFills = Reverse(BodyColumnFills, null);
        style.ColumnWidths = Reverse(ColumnWidths, null);
        style.ColumnMinWidths = Reverse(ColumnMinWidths, null);
        style.ColumnMaxWidths = Reverse(ColumnMaxWidths, null);
        style.ColumnWidthWeights = Reverse(ColumnWidthWeights, 1D);
        style.AutoFitColumnPreferredWidthPoints = Reverse(AutoFitColumnPreferredWidthPoints, null);
        style.ImportedColumnWidthFractions = Reverse(ImportedColumnWidthFractions, null);
        if (StoredColumnWidths != null) style.StoredColumnWidths = Enumerable.Reverse(StoredColumnWidths).ToList();
        style.CellFills = MirrorCells(CellFills);
        style.CellDataBars = MirrorCells(CellDataBars);
        style.CellIcons = MirrorCells(CellIcons);
        style.CellBorders = MirrorCells(CellBorders);
        style.CellPaddings = MirrorCells(CellPaddings);
        style.CellHeaderScopes = MirrorCells(CellHeaderScopes);
        style.CellVerticalAlignments = MirrorCells(CellVerticalAlignments);
        style.AutoFitCellPreferredWidthPoints = MirrorCells(AutoFitCellPreferredWidthPoints);
        style.CellAlignments = MirrorCells(_logicalCellAlignments?.ToDictionary(item => item.Key, item => PdfDocument.MirrorLogical(item.Value)));
        if (DiagnosticCellAddress is { } address) {
            Dictionary<(int Row, int Column), int> drawn = columnSpans.ToDictionary(
                item => (item.Key.Row, MirrorColumn(item.Key.Column, item.Value)), item => item.Key.Column);
            style.DiagnosticCellAddress = (row, column) =>
                address(row, drawn.TryGetValue((row, column), out int logical) ? logical : MirrorColumn(column, 1));
        }
        return style;

        // A column outside the table stays where it is, so validation reports it as for any other table.
        int MirrorColumn(int column, int span) => column >= columns ? column : columns - column - span;

        List<T>? Reverse<T>(IReadOnlyList<T>? values, T missing) => values == null ? null
            : Enumerable.Range(0, Math.Max(columns, values.Count)).Select(column => {
                int source = MirrorColumn(column, 1);
                return source < values.Count ? values[source] : missing;
            }).ToList();

        Dictionary<(int Row, int Column), T>? MirrorCells<T>(IReadOnlyDictionary<(int Row, int Column), T>? cells) {
            if (cells == null) return null;
            var mirrored = new Dictionary<(int Row, int Column), T>(cells.Count);
            // The setting of a merged cell belongs to its first column; settings inside the merged area never replace it.
            foreach (var cell in cells.OrderBy(item => columnSpans.ContainsKey(item.Key) ? 1 : 0)) {
                int span = columnSpans.TryGetValue(cell.Key, out int merged) ? merged : 1;
                mirrored[(cell.Key.Row, MirrorColumn(cell.Key.Column, span))] = cell.Value;
            }
            return mirrored;
        }
    }
}
