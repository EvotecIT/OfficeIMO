namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>Measures outward cell paint after the shared border preparation has resolved paired strokes.</summary>
    internal static (double[] Tops, double[] Bottoms) MeasureTableCellBorderFlowOutsets(TableBlock table, PdfTableStyle? layoutStyle = null) {
        // Only layout knows the page's default style, which a table without a style of its own is drawn with.
        PdfTableStyle prepared = PreparePairedTableBorders(table, layoutStyle ?? table.Style!);
        int columns = GetTableColumnCount(table);
        var tops = new double[table.Rows.Count];
        var bottoms = new double[table.Rows.Count];
        for (int row = 0; row < table.Rows.Count; row++) {
            foreach (TableCellLayout cell in GetTableCellLayouts(table, row, columns)) {
                int end = Math.Min(table.Rows.Count - 1, row + cell.RowSpan - 1);
                if (prepared.CellBorders == null || !prepared.CellBorders.TryGetValue((row, cell.Column), out PdfCellBorder? border)) {
                    double defaultOutset = prepared.BorderColor.HasValue ? prepared.BorderWidth.ToPoints() / 2D : 0D;
                    tops[row] = Math.Max(tops[row], defaultOutset);
                    bottoms[end] = Math.Max(bottoms[end], defaultOutset);
                    continue;
                }
                if (border.PaintInsideFrame) continue;
                tops[row] = Math.Max(tops[row], Outset(border.Top, border.TopBorderSnapshot, border.HiddenTopColumnSegments, cell.ColumnSpan));
                bottoms[end] = Math.Max(bottoms[end], Outset(border.Bottom, border.BottomBorderSnapshot, border.HiddenBottomColumnSegments, cell.ColumnSpan));

                double Outset(bool enabled, PdfCellBorderSide? source, System.Collections.Generic.ISet<int>? hidden, int span) {
                    if (!enabled || hidden != null && Enumerable.Range(0, span).All(hidden.Contains)) return 0D;
                    PdfCellBorderSide? side = ResolveCellBorderSide(source, border);
                    return IsRenderableCellBorderSide(side) ? side!.Width.ToPoints() / 2D + GetCellBorderPairOutset(side) : 0D;
                }
            }
        }
        return (tops, bottoms);
    }

    /// <summary>The borders a cell is painted with on the current page.</summary>
    private static PdfCellBorder? GetTableCellBorder(PdfTableStyle style, int row, int column) {
        if (style.CellBorders == null || !style.CellBorders.TryGetValue((row, column), out PdfCellBorder? border)) return null;
        return style.BreakRow == row ? style.BreakBorders!.Open(border, row) : border;
    }

    /// <summary>Opens the frame of the table on a new page, or omits incoming paint clearance from a neighbour on the preceding page.</summary>
    private static PdfTableStyle PrepareTableBorderContinuation(TableBlock table, PdfTableStyle prepared, int rowIndex, int startLine) {
        bool repeatsHeader = GetTableRepeatHeaderRowCount(prepared) > 0 && rowIndex >= prepared.HeaderRowCount;
        bool splitBelowHeader = repeatsHeader && startLine > 0 && prepared.UsesWord2013TableLayout;
        if (prepared.BreakBorders != null && !splitBelowHeader) {
            return prepared.WithBreakRow(rowIndex > 0 && rowIndex < table.Rows.Count && !repeatsHeader ? rowIndex : null);
        }
        PdfTableStyle? authored = table.Style;
        if (authored?.CellPaddingFromBorderInterior != true || authored.Position != null || !authored.ConsumesVerticalFlow ||
            GetTableRepeatHeaderRowCount(authored) > 0 && !splitBelowHeader || rowIndex <= 0 || rowIndex >= table.Rows.Count)
            return prepared;
        if (splitBelowHeader) prepared = prepared.WithBreakRow(null);
        PdfTableStyle? result = null;
        foreach (TableCellLayout cell in GetTableCellLayouts(table, rowIndex, GetTableColumnCount(table))) {
            PdfCellBorder? border = null;
            prepared.CellBorders?.TryGetValue((rowIndex, cell.Column), out border);
            double top = (GetTableCellPaddingOverride(authored, rowIndex, cell.Column)?.Top?.ToPoints() ?? GetTableCellPaddingTop(authored)) +
                GetOwnTableCellVerticalBorderInset(prepared, border, true);
            if (Math.Abs(top - GetTableCellPaddingTop(prepared, rowIndex, cell.Column)) <= .001D) continue;
            result ??= prepared.Clone();
            if (!result.EditableCellPaddings.TryGetValue((rowIndex, cell.Column), out PdfCellPadding? padding))
                result.EditableCellPaddings[(rowIndex, cell.Column)] = padding = new();
            padding.Top = global::OfficeIMO.OfficeLength.Points(top);
        }
        return result ?? prepared;
    }
}
