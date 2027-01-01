namespace OfficeIMO.Pdf;

internal sealed class TableBlock : IPdfBlock {
    public System.Collections.Generic.IReadOnlyList<string[]> Rows { get; }
    public System.Collections.Generic.IReadOnlyList<System.Collections.Generic.IReadOnlyList<PdfTableCell>> Cells { get; }
    public int ColumnCount { get; }
    public OfficeAlignment Alignment { get; }
    public PdfTableStyle? Style { get; }
    internal int CellBlockDepth { get; }
    // Writer-owned caches of this table's cell layouts and viewport row groups. Held on the table rather than in
    // a process-wide weak table, whose lookup takes a lock, on every row.
    internal object? WriterCellLayouts;
    internal object? WriterViewportRowGroups;

    public TableBlock(System.Collections.Generic.IEnumerable<string[]> rows, OfficeAlignment alignment, PdfTableStyle? style) {
        Guard.NotNull(rows, nameof(rows));
        alignment = Guard.LeftCenterRightAlign(alignment, nameof(alignment), "Table");
        Alignment = alignment; Style = style?.Clone();
        var cellSnapshot = new System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTableCell>>();
        foreach (var r in rows) {
            if (r is null) throw new System.ArgumentException("Table rows cannot contain null entries.", nameof(rows));
            var cells = new PdfTableCell[r.Length];
            for (int i = 0; i < r.Length; i++) {
                cells[i] = new PdfTableCell(r[i]);
            }

            cellSnapshot.Add(System.Array.AsReadOnly(cells));
        }

        Cells = cellSnapshot.AsReadOnly();
        CellBlockDepth = Cells.SelectMany(row => row).Select(cell => cell.BlockDepth).DefaultIfEmpty(0).Max();
        ValidateMergedCellGrid(Cells);
        ValidateCellNamedDestinationNames(Cells);
        Rows = CreateTextRows(Cells);
        ColumnCount = GetColumnCount(Cells);
    }

    public TableBlock(System.Collections.Generic.IEnumerable<PdfTableCell[]> rows, OfficeAlignment alignment, PdfTableStyle? style) {
        Guard.NotNull(rows, nameof(rows));
        alignment = Guard.LeftCenterRightAlign(alignment, nameof(alignment), "Table");
        Alignment = alignment; Style = style?.Clone();
        var cellSnapshot = new System.Collections.Generic.List<System.Collections.Generic.IReadOnlyList<PdfTableCell>>();
        foreach (var r in rows) {
            if (r is null) throw new System.ArgumentException("Table rows cannot contain null entries.", nameof(rows));
            var cells = new PdfTableCell[r.Length];
            for (int i = 0; i < r.Length; i++) {
                if (r[i] is null) throw new System.ArgumentException("Table cells cannot contain null entries.", nameof(rows));
                // Text-only cells are immutable. Image cells expose a mutable PdfImageStyle through
                // PdfTableCellImage.Style, so snapshot those before the caller can change the table.
                cells[i] = r[i].Images.Count == 0 && r[i].Blocks.Count == 0 ? r[i] : r[i].Clone();
            }

            cellSnapshot.Add(System.Array.AsReadOnly(cells));
        }

        Cells = cellSnapshot.AsReadOnly();
        CellBlockDepth = Cells.SelectMany(row => row).Select(cell => cell.BlockDepth).DefaultIfEmpty(0).Max();
        ValidateMergedCellGrid(Cells);
        ValidateCellNamedDestinationNames(Cells);
        Rows = CreateTextRows(Cells);
        ColumnCount = GetColumnCount(Cells);
    }

    /// <summary>Whether the first column is drawn on the right.</summary>
    internal bool IsRightToLeft => Style?.IsRightToLeft ?? _mirrorsDefaultStyle;

    // Set when the first column is drawn on the right and the style is the page default, which is only known during layout.
    private bool _mirrorsDefaultStyle;
    private System.Tuple<PdfTableStyle, PdfTableStyle>? _mirroredDefaultStyle;

    /// <summary>The style this table is laid out with: its own, or the default of the page it is on.</summary>
    internal PdfTableStyle GetLayoutStyle(PdfCreateOptions options) {
        if (Style != null) return Style;
        PdfTableStyle style = options.DefaultTableStyleSnapshot ?? PdfTableStyles.Light();
        if (!_mirrorsDefaultStyle) return style;
        System.Tuple<PdfTableStyle, PdfTableStyle>? mirrored = _mirroredDefaultStyle;
        if (mirrored == null || !ReferenceEquals(mirrored.Item1, style))
            _mirroredDefaultStyle = mirrored = System.Tuple.Create(style, MirrorStyle(style));
        return mirrored.Item2;
    }

    /// <summary>The same rows with the first column drawn on the right. Rows and cells keep their logical order.</summary>
    internal TableBlock ToRightToLeft() =>
        new(Cells.Select(row => row.ToArray()), Alignment, Style == null ? null : MirrorStyle(Style)) { _mirrorsDefaultStyle = Style == null };

    /// <summary>The rows of a Word table with the first column drawn on the right.</summary>
    internal TableBlock ToWordRightToLeft(OfficeAlignment alignment) =>
        new(Cells.Select(row => row.ToArray()), alignment, Style == null ? null : MirrorStyle(Style, wordTable: true)) { _mirrorsDefaultStyle = Style == null };

    private PdfTableStyle MirrorStyle(PdfTableStyle style, bool wordTable = false) {
        var spans = new System.Collections.Generic.Dictionary<(int Row, int Column), int>();
        var occupied = new int[ColumnCount];
        for (int row = 0; row < Cells.Count; row++) {
            int column = 0;
            foreach (PdfTableCell cell in Cells[row]) {
                while (column < ColumnCount && occupied[column] > 0) column++;
                if (cell.ColumnSpan > 1) spans[(row, column)] = cell.ColumnSpan;
                for (int covered = 0; covered < cell.ColumnSpan; covered++, column++)
                    occupied[column] = System.Math.Max(occupied[column], cell.RowSpan);
            }
            for (int index = 0; index < occupied.Length; index++) if (occupied[index] > 0) occupied[index]--;
        }
        return wordTable ? style.ToWordRightToLeft(ColumnCount, spans) : style.ToRightToLeft(ColumnCount, spans);
    }

    internal TableBlock Clone() {
        return new TableBlock(Cells.Select(row => row.ToArray()), Alignment, Style) { _mirrorsDefaultStyle = _mirrorsDefaultStyle };
    }

    private static System.Collections.ObjectModel.ReadOnlyCollection<string[]> CreateTextRows(System.Collections.Generic.IReadOnlyList<System.Collections.Generic.IReadOnlyList<PdfTableCell>> rows) {
        var snapshot = new System.Collections.Generic.List<string[]>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            var texts = new string[row.Count];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                texts[cellIndex] = row[cellIndex].Text;
            }

            snapshot.Add(texts);
        }

        return snapshot.AsReadOnly();
    }

    private static void ValidateMergedCellGrid(System.Collections.Generic.IReadOnlyList<System.Collections.Generic.IReadOnlyList<PdfTableCell>> rows) {
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                PdfTableCell cell = row[cellIndex];
                if (cell.RowSpan > rows.Count - rowIndex) {
                    throw new System.ArgumentException("Table cell row span cannot extend beyond the available table rows.", nameof(rows));
                }
            }
        }
    }

    private static void ValidateCellNamedDestinationNames(System.Collections.Generic.IReadOnlyList<System.Collections.Generic.IReadOnlyList<PdfTableCell>> rows) {
        var names = new System.Collections.Generic.HashSet<string>(System.StringComparer.Ordinal);
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            var row = rows[rowIndex];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                string? name = row[cellIndex].NamedDestinationName;
                if (string.IsNullOrWhiteSpace(name)) {
                    continue;
                }

                if (!names.Add(name!)) {
                    throw new System.ArgumentException("Table cell named destinations must be unique.", nameof(rows));
                }
            }
        }
    }

    internal static int GetColumnCount(System.Collections.Generic.IReadOnlyList<System.Collections.Generic.IReadOnlyList<PdfTableCell>> rows) {
        int columnCount = 0;
        var activeRowSpans = new System.Collections.Generic.List<int>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            int column = 0;
            var row = rows[rowIndex];
            for (int cellIndex = 0; cellIndex < row.Count; cellIndex++) {
                while (column < activeRowSpans.Count && activeRowSpans[column] > 0) {
                    column++;
                }

                PdfTableCell cell = row[cellIndex];
                int lastColumn = column + cell.ColumnSpan;
                while (activeRowSpans.Count < lastColumn) {
                    activeRowSpans.Add(0);
                }

                for (int c = column; c < lastColumn; c++) {
                    activeRowSpans[c] = System.Math.Max(activeRowSpans[c], cell.RowSpan);
                }

                column = lastColumn;
            }

            columnCount = System.Math.Max(columnCount, activeRowSpans.Count);
            for (int c = 0; c < activeRowSpans.Count; c++) {
                if (activeRowSpans[c] > 0) {
                    activeRowSpans[c]--;
                }
            }
        }

        return columnCount;
    }
}
