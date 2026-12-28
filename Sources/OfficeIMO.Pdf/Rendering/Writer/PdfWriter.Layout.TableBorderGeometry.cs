namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private enum TableCellBorderEdge { Top, Right, Bottom, Left }

    private static void InsetCellBorderToFrame(PdfCellBorder border,
        ref double x, ref double y, ref double width, ref double height) {
        double left = Inset(border.Left, border.LeftBorderSnapshot);
        double right = Inset(border.Right, border.RightBorderSnapshot);
        double top = Inset(border.Top, border.TopBorderSnapshot) + border.PaintTopInset;
        double bottom = Inset(border.Bottom, border.BottomBorderSnapshot);
        x += left;
        y += bottom;
        width = Math.Max(0D, width - left - right);
        height = Math.Max(0D, height - top - bottom);

        double Inset(bool enabled, PdfCellBorderSide? side) {
            PdfCellBorderSide? resolved = enabled ? ResolveCellBorderSide(side, border) : null;
            return IsRenderableCellBorderSide(resolved) ? resolved!.Width.ToPoints() / 2D : 0D;
        }
    }

    private static double GetCellBorderPairOutset(PdfCellBorderSide? side) =>
        IsRenderableCellBorderSide(side) && side!.LineStyle == PdfCellBorderLineStyle.TwoLine
            ? side.CenteredPair ? side.PairGap / 2D : 0D : 0D;

    private static double GetCellBorderPairInset(PdfCellBorderSide? side) =>
        IsRenderableCellBorderSide(side) && side!.LineStyle == PdfCellBorderLineStyle.TwoLine
            ? side.PairGap - GetCellBorderPairOutset(side) : 0D;

    private static bool HasPairedCellBorder(PdfCellBorder border) =>
        HasPair(border.Top, ResolveCellBorderSide(border.TopBorderSnapshot, border)) ||
        HasPair(border.Right, ResolveCellBorderSide(border.RightBorderSnapshot, border)) ||
        HasPair(border.Bottom, ResolveCellBorderSide(border.BottomBorderSnapshot, border)) ||
        HasPair(border.Left, ResolveCellBorderSide(border.LeftBorderSnapshot, border));

    private static bool HasPair(bool enabled, PdfCellBorderSide? side) =>
        enabled && IsRenderableCellBorderSide(side) && side!.LineStyle == PdfCellBorderLineStyle.TwoLine;

    // The prepared snapshot reserves both authored and incoming paired paint.
    private static double GetTablePairedBorderClearance(PdfTableStyle style, int row, int column, TableCellBorderEdge edge) {
        if (style.CellBorders == null || !style.CellBorders.TryGetValue((row, column), out PdfCellBorder? border)) return 0D;
        if (edge is TableCellBorderEdge.Left or TableCellBorderEdge.Right && style.CellsNarrowerThanBorders?.Contains((row, column)) == true) return 0D;
        PdfCellBorderSide? side = edge switch {
            TableCellBorderEdge.Top => border.Top ? ResolveCellBorderSide(border.TopBorderSnapshot, border) : null,
            TableCellBorderEdge.Right => border.Right ? ResolveCellBorderSide(border.RightBorderSnapshot, border) : null,
            TableCellBorderEdge.Bottom => border.Bottom ? ResolveCellBorderSide(border.BottomBorderSnapshot, border) : null,
            _ => border.Left ? ResolveCellBorderSide(border.LeftBorderSnapshot, border) : null
        };
        return IsRenderableCellBorderSide(side) && side!.LineStyle == PdfCellBorderLineStyle.TwoLine
            ? GetCellBorderPairInset(side) + side.Width.ToPoints() / 2D : 0D;
    }

    private static double GetCellBorderInsideThickness(PdfCellBorder border, bool right) =>
        (right ? border.Right : border.Left)
            ? ResolveCellBorderSide(right ? border.RightBorderSnapshot : border.LeftBorderSnapshot, border)?.PaintThickness ?? 0D : 0D;

    private static PdfTableStyle PreparePairedTableBorders(TableBlock table, PdfTableStyle style) {
        bool addBorderInsets = style.CellPaddingFromBorderInterior;
        if (!addBorderInsets && (style.CellBorders == null || !style.CellBorders.Values.Any(HasPairedCellBorder))) return style;

        PdfTableStyle prepared = style.Clone();
        int columns = GetTableColumnCount(table);
        var owners = new System.Collections.Generic.Dictionary<(int Row, int Column), (int Row, int Column)>();
        var layouts = new System.Collections.Generic.Dictionary<(int Row, int Column), TableCellLayout>();
        for (int row = 0; row < table.Rows.Count; row++) {
            foreach (TableCellLayout cell in GetTableCellLayouts(table, row, columns)) {
                var anchor = (row, cell.Column);
                layouts[anchor] = cell;
                for (int r = row; r < row + cell.RowSpan; r++)
                    for (int c = cell.Column; c < cell.Column + cell.ColumnSpan; c++) owners[(r, c)] = anchor;
            }
        }
        bool pairs = style.CellBorders?.Values.Any(HasPairedCellBorder) == true;
        // The rules of a page are painted together, so that the first and the last one close the lines of the frame.
        prepared.CollapseHorizontalCellBorders |= pairs;
        var borders = prepared.CellBorders ?? new System.Collections.Generic.Dictionary<(int Row, int Column), PdfCellBorder>();
        var verticalInsets = new System.Collections.Generic.Dictionary<(int Row, int Column), (double Top, double Bottom)>();
        foreach (var entry in borders) {
            if (!layouts.TryGetValue(entry.Key, out TableCellLayout? cell)) continue;
            PdfCellBorder border = entry.Value;
            border.TopBorder = PrepareSide(border.Top, border.TopBorderSnapshot, border, entry.Key.Row > 0);
            border.RightBorder = PrepareSide(border.Right, border.RightBorderSnapshot, border, cell.Column + cell.ColumnSpan < columns, style.CenterOuterBorderPairs);
            border.BottomBorder = PrepareSide(border.Bottom, border.BottomBorderSnapshot, border, entry.Key.Row + cell.RowSpan < table.Rows.Count);
            border.LeftBorder = PrepareSide(border.Left, border.LeftBorderSnapshot, border, cell.Column > 0, style.CenterOuterBorderPairs);
        }
        if (addBorderInsets) {
            foreach (var anchor in layouts.Keys) {
                borders.TryGetValue(anchor, out PdfCellBorder? border);
                verticalInsets[anchor] = (GetOwnTableCellVerticalBorderInset(prepared, border, true), GetOwnTableCellVerticalBorderInset(prepared, border, false));
            }
        }
        double spacing = GetTableCellSpacing(prepared);
        foreach (var entry in borders) {
            if (!layouts.TryGetValue(entry.Key, out TableCellLayout? cell)) continue;
            PdfCellBorder border = entry.Value;
            if (border.PaintInsideFrame) continue;
            for (int segment = 0; segment < cell.ColumnSpan; segment++) {
                ReserveNeighbour(border.Top, ResolveCellBorderSide(border.TopBorderSnapshot, border), border.HiddenTopColumnSegments, segment,
                    (entry.Key.Row - 1, cell.Column + segment), TableCellBorderEdge.Bottom);
                ReserveNeighbour(border.Bottom, ResolveCellBorderSide(border.BottomBorderSnapshot, border), border.HiddenBottomColumnSegments, segment,
                    (entry.Key.Row + cell.RowSpan, cell.Column + segment), TableCellBorderEdge.Top);
            }
            for (int segment = 0; segment < cell.RowSpan; segment++) {
                ReserveNeighbour(border.Left, ResolveCellBorderSide(border.LeftBorderSnapshot, border), border.HiddenLeftRowSegments, segment,
                    (entry.Key.Row + segment, cell.Column - 1), TableCellBorderEdge.Right);
                ReserveNeighbour(border.Right, ResolveCellBorderSide(border.RightBorderSnapshot, border), border.HiddenRightRowSegments, segment,
                    (entry.Key.Row + segment, cell.Column + cell.ColumnSpan), TableCellBorderEdge.Left);
            }
        }
        if (addBorderInsets) {
            foreach (var entry in verticalInsets) {
                if (entry.Value.Top <= 0D && entry.Value.Bottom <= 0D) continue;
                if (!prepared.EditableCellPaddings.TryGetValue(entry.Key, out PdfCellPadding? padding)) {
                    padding = new PdfCellPadding();
                    prepared.EditableCellPaddings[entry.Key] = padding;
                }
                PdfCellPadding? authored = GetTableCellPaddingOverride(style, entry.Key.Row, entry.Key.Column);
                padding.Top = global::OfficeIMO.OfficeLength.Points((authored?.Top?.ToPoints() ?? GetTableCellPaddingTop(style)) + entry.Value.Top);
                padding.Bottom = global::OfficeIMO.OfficeLength.Points((authored?.Bottom?.ToPoints() ?? GetTableCellPaddingBottom(style)) + entry.Value.Bottom);
            }
            foreach (var entry in borders) {
                if (!entry.Value.PaintInsideFrame) continue;
                if (!prepared.EditableCellPaddings.TryGetValue(entry.Key, out PdfCellPadding? padding))
                    prepared.EditableCellPaddings[entry.Key] = padding = new PdfCellPadding();
                PdfCellPadding? authored = GetTableCellPaddingOverride(style, entry.Key.Row, entry.Key.Column);
                padding.Left = global::OfficeIMO.OfficeLength.Points((authored?.Left?.ToPoints() ?? GetTableCellPaddingLeft(style)) + GetCellBorderInsideThickness(entry.Value, right: false));
                padding.Right = global::OfficeIMO.OfficeLength.Points((authored?.Right?.ToPoints() ?? GetTableCellPaddingRight(style)) + GetCellBorderInsideThickness(entry.Value, right: true));
            }
            // The prepared snapshot already includes the inset. Deferred slices
            // and nested measurements must not add it a second time.
            prepared.CellPaddingFromBorderInterior = false;
            prepared.CellTextClipIncludesVerticalPadding = true;
        }
        return prepared;

        PdfCellBorderSide? PrepareSide(bool enabled, PdfCellBorderSide? side, PdfCellBorder border, bool interior, bool centerOuter = false) {
            PdfCellBorderSide? resolved = ResolveCellBorderSide(side, border);
            if (!pairs || !enabled || !IsRenderableCellBorderSide(resolved)) return side;
            interior &= !border.PaintInsideFrame;
            bool pair = HasPair(enabled, resolved);
            if (!pair && !interior) return side;
            var result = resolved!.Clone();
            result.Interior = interior;
            if (pair) result.CenteredPair = interior || centerOuter && !border.PaintInsideFrame;
            return result;
        }
        void ReserveNeighbour(bool enabled, PdfCellBorderSide? side, System.Collections.Generic.ISet<int>? hidden, int segment,
            (int Row, int Column) coordinate, TableCellBorderEdge edge) {
            if (!enabled || !IsRenderableCellBorderSide(side) || hidden?.Contains(segment) == true || !owners.TryGetValue(coordinate, out var anchor)) return;
            double clearance = Math.Max(0D, GetCellBorderPairOutset(side) + side!.Width.ToPoints() / 2D - spacing);
            if (clearance <= 0D) return;
            if (addBorderInsets && (edge == TableCellBorderEdge.Top || edge == TableCellBorderEdge.Bottom)) {
                var inset = verticalInsets[anchor];
                verticalInsets[anchor] = edge == TableCellBorderEdge.Top
                    ? (Math.Max(inset.Top, clearance), inset.Bottom)
                    : (inset.Top, Math.Max(inset.Bottom, clearance));
            }
            // Adapted cell text also clears ordinary incoming side paint when its own border is suppressed.
            bool ordinarySideInset = addBorderInsets && (edge == TableCellBorderEdge.Left || edge == TableCellBorderEdge.Right);
            if (!HasPair(enabled, side) && !ordinarySideInset) return;
            if (!prepared.EditableCellPaddings.TryGetValue(anchor, out PdfCellPadding? padding)) {
                padding = new PdfCellPadding();
                prepared.EditableCellPaddings[anchor] = padding;
            }
            switch (edge) {
                case TableCellBorderEdge.Top: padding.Top = global::OfficeIMO.OfficeLength.Points(Math.Max(GetTableCellPaddingTop(prepared, anchor.Row, anchor.Column), clearance)); break;
                case TableCellBorderEdge.Right: padding.Right = global::OfficeIMO.OfficeLength.Points(Math.Max(GetTableCellPaddingRight(prepared, anchor.Row, anchor.Column), clearance)); break;
                case TableCellBorderEdge.Bottom: padding.Bottom = global::OfficeIMO.OfficeLength.Points(Math.Max(GetTableCellPaddingBottom(prepared, anchor.Row, anchor.Column), clearance)); break;
                default: padding.Left = global::OfficeIMO.OfficeLength.Points(Math.Max(GetTableCellPaddingLeft(prepared, anchor.Row, anchor.Column), clearance)); break;
            }
        }
    }

    private static double GetOwnTableCellVerticalBorderInset(PdfTableStyle style, PdfCellBorder? border, bool top) {
        if (border == null) return style.BorderColor.HasValue ? style.BorderWidth.ToPoints() / 2D : 0D;
        bool enabled = top ? border.Top : border.Bottom;
        PdfCellBorderSide? side = ResolveCellBorderSide(top ? border.TopBorderSnapshot : border.BottomBorderSnapshot, border);
        if (!enabled || !IsRenderableCellBorderSide(side)) return 0D;
        if (border.PaintInsideFrame) return side!.PaintThickness;
        return side!.Width.ToPoints() / 2D + (side.LineStyle == PdfCellBorderLineStyle.TwoLine ? GetCellBorderPairInset(side) : 0D);
    }
}
