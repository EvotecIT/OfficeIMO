namespace OfficeIMO.Pdf;

public partial class PdfTableStyle {
    /// <summary>
    /// Whether the first column is drawn on the right. Column settings of such a style are already stored in drawing order,
    /// so column 0 is the leftmost column on the page.
    /// </summary>
    internal bool IsRightToLeft { get; private set; }

    /// <summary>
    /// Copies this style as <see cref="ToRightToLeft"/> does for a Word table, whose alignments and cell margins name sides of the page
    /// while the left border of a cell is the one where it starts, on the right.
    /// </summary>
    internal PdfTableStyle ToWordRightToLeft(int columns, IReadOnlyDictionary<(int Row, int Column), int> columnSpans) {
        PdfTableStyle style = Clone();
        style.Alignments = Enumerable.Range(0, Math.Max(columns, Alignments?.Count ?? 0))
            .Select(column => Alignments != null && column < Alignments.Count ? Alignments[column] : OfficeAlignment.Left).ToList();
        if (_cellAlignments != null) style.CellAlignments = _cellAlignments.ToDictionary(item => item.Key, item => item.Value);
        if (CellBorders != null)
            style.CellBorders = CellBorders.ToDictionary(item => item.Key,
                item => item.Value.MirrorSides(columnSpans.TryGetValue(item.Key, out int span) ? span : 1));
        return style.ToRightToLeft(columns, columnSpans);
    }

    /// <summary>Position of a drawn cell in reading order.</summary>
    internal int GetReadingOrder(int column) => IsRightToLeft ? -column : column;

    /// <summary>The drawn column whose settings a cell uses: its first column in reading order.</summary>
    internal int GetSettingsColumn(int column, int columnSpan) => IsRightToLeft ? column + columnSpan - 1 : column;

    /// <summary>The cell alignments as authored, with Start and End.</summary>
    internal IReadOnlyDictionary<(int Row, int Column), OfficeAlignment>? LogicalCellAlignments => _logicalCellAlignments ?? _cellAlignments;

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
        // Settings inside a merged cell have no effect; only those of its first column count.
        var covered = new HashSet<(int Row, int Column)>(columnSpans.SelectMany(item =>
            Enumerable.Range(item.Key.Column + 1, item.Value - 1).Select(column => (item.Key.Row, column))));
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
        style.AutomaticColumnFit = AutomaticColumnFit?.ToRightToLeft(columns);
        style.CellFills = MirrorCells(CellFills);
        style.CellDataBars = MirrorCells(CellDataBars);
        style.CellIcons = MirrorCells(CellIcons);
        style.CellBorders = MirrorCells(CellBorders);
        style.CellPaddings = MirrorCells(CellPaddings);
        style.CellHeaderScopes = MirrorCells(CellHeaderScopes);
        style.CellVerticalAlignments = MirrorCells(CellVerticalAlignments);
        style.AutoFitCellPreferredWidthPoints = MirrorCells(AutoFitCellPreferredWidthPoints);
        style.CellAlignments = MirrorCells(LogicalCellAlignments?.ToDictionary(item => item.Key, item => PdfDocument.MirrorLogical(item.Value)));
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
            foreach (var cell in cells)
                if (!covered.Contains(cell.Key))
                    mirrored[(cell.Key.Row, MirrorColumn(cell.Key.Column, columnSpans.TryGetValue(cell.Key, out int span) ? span : 1))] = cell.Value;
            return mirrored;
        }
    }
}
