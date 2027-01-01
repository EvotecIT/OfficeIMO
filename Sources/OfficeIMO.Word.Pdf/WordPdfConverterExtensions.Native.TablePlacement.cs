using System.Linq;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Resolves Word's inline grid origin after effective cell margins and borders are known.</summary>
    private static void ApplyNativeInlineTablePlacement(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults, bool containedTable = false) {
        if (layout.Rows.Count == 0 || layout.Rows[0].Count == 0) return;
        if (layout.SkippedColumns > 0)
            style.HorizontalOffset += OfficeLength.Points(GetNativeSkippedStart(table,
                ReadNativeGridEdges(table.Node()) is var grid && layout.SkippedColumns < grid.Length &&
                GetNativeGridEdgePoints(grid[layout.SkippedColumns]) is > 0D and double stored ? stored : 18D, defaults));
        if (IsNativeFloatingTablePosition(GetNativeTablePosition(table))) {
            ApplyNativeLegacyFloatingTableHang(table, layout, style, containedTable);
            KeepNativeCellTextInsideBorders(layout, style);
            return;
        }
        if (style.CellSpacing.ToPoints() > 0D || style.BorderFrame?.Border != null) {
            ApplyNativeLegacySpacedTableHang(table, layout, style, defaults, containedTable);
            return;
        }

        // Body legacy placement translates its text margin into a page grid.
        // A contained table already receives its physical cell content frame.
        if (!containedTable) ApplyNativeLegacyTableDefaultIndent(table, layout, style, defaults);
        int firstColumn = GetNativeTableRowStartColumn(layout, 0);
        global::OfficeIMO.OfficeAlignment alignment = MapNativeTableAlignment(ResolveNativeTableAlignment(table, defaults));
        double firstMargin = GetNativeTableCellHorizontalMargin(style, 0, firstColumn, right: false);
        if (!containedTable && !UsesModernNativeWordLayout(table.Document)) {
            // Legacy left/right alignment uses the leading margin of the first
            // cell as a grid translation; the authored grid widths stay intact.
            if (alignment == global::OfficeIMO.OfficeAlignment.Right) style.HorizontalOffset += global::OfficeIMO.OfficeLength.Points(firstMargin);
            else if (alignment != global::OfficeIMO.OfficeAlignment.Center) style.HorizontalOffset -= global::OfficeIMO.OfficeLength.Points(Math.Max(firstMargin,
                GetNativeTableCellBorderInset(style, 0, firstColumn, right: false)));
        } else if (alignment == global::OfficeIMO.OfficeAlignment.Right) {
            int lastColumn = firstColumn;
            int column = firstColumn;
            foreach (WordTableCell cell in layout.Rows[0]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                lastColumn = column;
                column += GetNativeCellColumnSpan(cell);
            }
            style.HorizontalOffset -= global::OfficeIMO.OfficeLength.Points(GetNativeTableCellBorderInset(style, 0, lastColumn, right: true));
        } else if (alignment != global::OfficeIMO.OfficeAlignment.Center) {
            style.HorizontalOffset += global::OfficeIMO.OfficeLength.Points(GetNativeTableCellBorderInset(style, 0, firstColumn, right: false));
        }

        KeepNativeCellTextInsideBorders(layout, style);
    }

    /// <summary>
    /// How far a table moves in for the columns at its start that no row uses: by their stored width, or a quarter of an inch
    /// where the grid gives them none. An indent of the table itself and any other placement take the place of that.
    /// </summary>
    private static double GetNativeSkippedStart(WordTable table, double stored, NativeTableStyleDefaults defaults) =>
        GetNativeTableLeftIndent(table.PropertiesNode().WChild("tblInd")).HasValue || IsNativeFloatingTablePosition(GetNativeTablePosition(table)) ||
        MapNativeTableAlignment(ResolveNativeTableAlignment(table, defaults)) != OfficeAlignment.Left ? 0D : stored;

    // Cell layout keeps zero/small margins inside the border paint.
    // Preserve larger authored margins rather than adding border width to them.
    private static void KeepNativeCellTextInsideBorders(TableLayout layout, PdfCore.PdfTableStyle style) {
        for (int row = 0; row < layout.Rows.Count; row++) {
            int column = GetNativeTableRowStartColumn(layout, row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                if (!IsNativeVerticalMergeContinuation(cell)) {
                    double left = GetNativeTableCellHorizontalMargin(style, row, column, right: false);
                    double right = GetNativeTableCellHorizontalMargin(style, row, column, right: true);
                    double leftInset = GetNativeTableCellBorderInset(style, row, column, right: false);
                    double rightInset = GetNativeTableCellBorderInset(style, row, column, right: true);
                    if (left < leftInset || right < rightInset) {
                        PdfCore.PdfCellPadding? padding = null;
                        if (style.CellPaddings?.TryGetValue((row, column), out padding) != true || padding == null)
                            style.SetCellPadding(row, column, padding = new());
                        padding.Left = global::OfficeIMO.OfficeLength.Points(Math.Max(left, leftInset));
                        padding.Right = global::OfficeIMO.OfficeLength.Points(Math.Max(right, rightInset));
                    }
                }
                column += GetNativeCellColumnSpan(cell);
            }
        }
    }

    /// <summary>
    /// Before Word 2013 layout, a floating table's position places the text of its first cell, so the
    /// grid starts one cell margin to the left. Centered and right-aligned tables keep their position.
    /// </summary>
    private static void ApplyNativeLegacyFloatingTableHang(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, bool containedTable) {
        if (containedTable || UsesModernNativeWordLayout(table.Document) ||
            MapNativeTableAlignment(ResolveNativeTablePositionAlignment(GetNativeTablePosition(table))) !=
                global::OfficeIMO.OfficeAlignment.Left) return;
        int firstColumn = GetNativeTableRowStartColumn(layout, 0);
        double border = GetNativeTableCellBorderInset(style, 0, firstColumn, right: false);
        double hang = Math.Max(GetNativeTableCellHorizontalMargin(style, 0, firstColumn, right: false), border);
        // The floating placement itself moves the grid clear of the outer border. In a section with several columns,
        // where the table stays in the flow, nothing does.
        if (style.Position != null) hang += border;
        style.HorizontalOffset -= global::OfficeIMO.OfficeLength.Points(hang);
    }

    /// <summary>
    /// Before Word 2013 layout, an indent places the text of the first cell. With cell spacing the grid starts to
    /// the left of it by the table border, the spacing, the cell border and the cell margin.
    /// </summary>
    private static void ApplyNativeLegacySpacedTableHang(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults, bool containedTable) {
        if (containedTable || !HangsNativeLegacySpacedTable(table, style, defaults)) return;
        double hang = GetNativeLegacySpacedTableHang(layout, style, right: false);
        if (HasNativeLegacyDefaultIndent(table, defaults)) style.IndentStart = global::OfficeIMO.OfficeLength.Points(hang);
        style.HorizontalOffset -= global::OfficeIMO.OfficeLength.Points(hang);
    }

    private static bool HangsNativeLegacySpacedTable(WordTable table, PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) =>
        style.Position == null && style.BorderFrame?.Border != null &&
        !UsesModernNativeWordLayout(table.Document) &&
        MapNativeTableAlignment(ResolveNativeTableAlignment(table, defaults)) == global::OfficeIMO.OfficeAlignment.Left;

    /// <summary>The table border, the spacing, the cell border and the cell margin between a spaced table's edge and its text.</summary>
    private static double GetNativeLegacySpacedTableHang(TableLayout layout, PdfCore.PdfTableStyle style, bool right) {
        int column = right ? GetNativeTableLastCellStartColumn(layout, 0) : GetNativeTableRowStartColumn(layout, 0);
        return (GetNativeFrameSide(style.BorderFrame!.Border!, top: null, right: right)?.PaintThickness ?? 0D) + style.CellSpacing.ToPoints() +
            GetNativeTableCellBorderInset(style, 0, column, right) + GetNativeTableCellHorizontalMargin(style, 0, column, right);
    }

    private static double GetNativeTableCellHorizontalMargin(PdfCore.PdfTableStyle style, int row, int column, bool right) {
        PdfCore.PdfCellPadding? padding = null;
        style.CellPaddings?.TryGetValue((row, column), out padding);
        return right ? padding?.Right?.ToPoints() ?? style.EffectiveCellPaddingRight
            : padding?.Left?.ToPoints() ?? style.EffectiveCellPaddingLeft;
    }

    // Word moves the cell in by half its border, in whole twentieths of a point and up from half of one.
    private static double GetNativeTableCellBorderInset(PdfCore.PdfTableStyle style, int row, int column, bool right) {
        double thickness = style.CellBorders?.TryGetValue((row, column), out PdfCore.PdfCellBorder? border) == true
            ? GetNativeFrameSide(border, top: null, right: right)?.PaintThickness ?? 0D
            : style.BorderColor.HasValue ? style.BorderWidth.ToPoints() : 0D;
        return Math.Round(thickness * 10D, MidpointRounding.AwayFromZero) / 20D;
    }

    // Word never lays a column out narrower than its cell margins: the margins
    // stay and the column grows to keep a minimal text area. A column must keep
    // at least this much text width beside its left and right margins.
    private const double NativeMinimumCellTextWidth = 1D;

    private static void ApplyNativeCellMarginMinimumWidths(TableLayout layout, PdfCore.PdfTableStyle style) {
        int columns = layout.ColumnWidths.Length;
        if (columns == 0) return;
        var required = new double[columns];
        foreach (var cell in EnumerateNativeTableCellPositions(layout)) {
            if (cell.ColumnSpan != 1 || cell.Column < 0 || cell.Column >= columns) continue;
            double margins = GetNativeTableCellHorizontalMargin(style, cell.Row, cell.Column, right: false) +
                GetNativeTableCellHorizontalMargin(style, cell.Row, cell.Column, right: true);
            required[cell.Column] = Math.Max(required[cell.Column], margins + NativeMinimumCellTextWidth);
        }
        List<OfficeLength?>? minimumWidths = style.ColumnMinWidths?.ToList();
        List<OfficeLength?>? maximumWidths = style.ColumnMaxWidths?.ToList();
        List<OfficeLength?>? columnWidths = style.ColumnWidths?.ToList();
        bool raised = false;
        for (int column = 0; column < columns; column++) {
            if (required[column] <= 0D) continue;
            raised = true;
            minimumWidths ??= new List<OfficeLength?>();
            while (minimumWidths.Count < columns) minimumWidths.Add(null);
            if ((minimumWidths[column]?.ToPoints() ?? 0D) < required[column])
                minimumWidths[column] = OfficeLength.Points(required[column]);
            if (maximumWidths != null && column < maximumWidths.Count &&
                maximumWidths[column] is OfficeLength maximum && maximum.ToPoints() < required[column])
                maximumWidths[column] = OfficeLength.Points(required[column]);
            if (columnWidths != null && column < columnWidths.Count &&
                columnWidths[column] is OfficeLength width && width.ToPoints() < required[column])
                columnWidths[column] = OfficeLength.Points(required[column]);
        }
        if (raised) {
            style.ColumnMinWidths = minimumWidths;
            style.ColumnMaxWidths = maximumWidths;
            style.ColumnWidths = columnWidths;
        }
        if (style.MaxWidth is OfficeLength maxWidth) {
            double minimumTotal = style.ColumnMinWidths?.Sum(width => width?.ToPoints() ?? 0D) ?? 0D;
            double gaps = Math.Max(0, columns - 1) * style.CellSpacing.ToPoints();
            if (maxWidth.ToPoints() < minimumTotal + gaps) style.MaxWidth = OfficeLength.Points(minimumTotal + gaps);
        }
    }
}
