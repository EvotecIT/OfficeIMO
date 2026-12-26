using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>The borders a cell sets itself. Below a merged cell, Word draws the bottom border of its last row.</summary>
        private readonly record struct NativeDirectCellBorders(WordTableCellBorder Cell, WordTableCellBorder LastRow);

        private static bool HasNativeDirectCellBorder(NativeDirectCellBorders borders, NativeBorderEdge edge) =>
            HasNativeDirectCellBorder(edge == NativeBorderEdge.Bottom ? borders.LastRow : borders.Cell, edge);

        private static NativeDirectCellBorders GetNativeDirectCellBorders(TableLayout layout, WordTableCell cell, int row, int column) =>
            new(cell.Borders, (GetNativeCellRowSpan(cell) > 1 ? GetNativeCellAt(layout, GetNativeCellEndRow(layout, cell, row), column) : null)?.Borders ?? cell.Borders);

        private static WordTableCell? GetNativeCellAt(TableLayout layout, int row, int column) {
            int current = GetNativeTableRowStartColumn(layout, row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                if (current == column) return cell;
                current += GetNativeCellColumnSpan(cell);
            }
            return null;
        }

        private static bool HasNativeDirectCellBorder(NativeDirectCellBorders direct) => HasNativeDirectCellBorder(direct, NativeBorderEdge.Bottom) ||
            direct.Cell is var borders && (HasNativeDirectCellBorder(borders, NativeBorderEdge.Top) || HasNativeDirectCellBorder(borders, NativeBorderEdge.Right) || HasNativeDirectCellBorder(borders, NativeBorderEdge.Left) ||
            borders.TopLeftToBottomRightStyle.HasValue || borders.TopRightToBottomLeftStyle.HasValue);

        /// <summary>Whether a cell sets this side itself, see <see cref="IsNativeUnsetCellBorder"/>.</summary>
        private static bool HasNativeDirectCellBorder(WordTableCellBorder borders, NativeBorderEdge edge) {
            var (style, size, space, color) = edge switch {
                NativeBorderEdge.Top => (borders.TopStyle, borders.TopSize, borders.TopSpace, borders.TopColor),
                NativeBorderEdge.Right => (borders.RightStyle, borders.RightSize, borders.RightSpace, borders.RightColor),
                NativeBorderEdge.Bottom => (borders.BottomStyle, borders.BottomSize, borders.BottomSpace, borders.BottomColor),
                _ => (borders.LeftStyle, borders.LeftSize, borders.LeftSpace, borders.LeftColor)
            };
            return style.HasValue && !(style == WordBorderStyle.None &&
                IsNativeUnsetCellBorder((size?.ToPoints() ?? 0D) > 0D, (space?.ToPoints() ?? 0D) > 0D, color.HasValue));
        }

        /// <summary>Word takes a cell border of none without a size, space or colour as missing, so the table's border shows. With any of them it removes the cell's side like nil.</summary>
        private static bool IsNativeUnsetCellBorder(bool hasSize, bool hasSpace, bool hasColor) => !hasSize && !hasSpace && !hasColor;

        private static void ApplyNativeDirectCellBorders(
            PdfCore.PdfTableStyle style,
            TableLayout layout,
            Dictionary<(int Row, int Column), NativeDirectCellBorders> directBorders) {
            if (directBorders.Count == 0) {
                return;
            }

            var effective = style.CellBorders == null
                ? new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>()
                : style.CellBorders.ToDictionary(static pair => pair.Key, static pair => pair.Value);

            // The PDF table grid is drawn before cell borders. Convert it to cell borders
            // so an explicit Word nil side can suppress its own inherited line. The neighbour across a shared edge keeps its line.
            MaterializeNativeTableBorderGrid(style, layout, effective);

            foreach (var entry in directBorders) {
                WordTableCellBorder source = entry.Value.Cell, bottom = entry.Value.LastRow;
                PdfCore.PdfCellBorder border = effective.TryGetValue(entry.Key, out PdfCore.PdfCellBorder? inherited)
                    ? inherited.Clone()
                    : new PdfCore.PdfCellBorder {
                        Color = null,
                        Width = global::OfficeIMO.OfficeLength.Points(0D),
                        Top = false,
                        Right = false,
                        Bottom = false,
                        Left = false
                    };

                if (HasNativeDirectCellBorder(source, NativeBorderEdge.Top)) {
                    border.Top = HasNativeBorder(source.TopStyle);
                    border.TopBorder = CreateNativeCellBorderSide(source.TopStyle, source.TopColorValue, WordBorderLengths.ToSize(source.TopSize)) ?? NativeHiddenCellBorderSide();
                }
                if (HasNativeDirectCellBorder(source, NativeBorderEdge.Right)) {
                    border.Right = HasNativeBorder(source.RightStyle);
                    border.RightBorder = CreateNativeCellBorderSide(source.RightStyle, source.RightColorValue, WordBorderLengths.ToSize(source.RightSize)) ?? NativeHiddenCellBorderSide();
                }
                if (HasNativeDirectCellBorder(bottom, NativeBorderEdge.Bottom)) {
                    border.Bottom = HasNativeBorder(bottom.BottomStyle);
                    border.BottomBorder = CreateNativeCellBorderSide(bottom.BottomStyle, bottom.BottomColorValue, WordBorderLengths.ToSize(bottom.BottomSize)) ?? NativeHiddenCellBorderSide();
                }
                if (HasNativeDirectCellBorder(source, NativeBorderEdge.Left)) {
                    border.Left = HasNativeBorder(source.LeftStyle);
                    border.LeftBorder = CreateNativeCellBorderSide(source.LeftStyle, source.LeftColorValue, WordBorderLengths.ToSize(source.LeftSize)) ?? NativeHiddenCellBorderSide();
                }
                if (source.TopLeftToBottomRightStyle.HasValue) {
                    border.DiagonalDown = HasNativeBorder(source.TopLeftToBottomRightStyle);
                    border.DiagonalDownBorder = CreateNativeCellBorderSide(source.TopLeftToBottomRightStyle, source.TopLeftToBottomRightColorValue, WordBorderLengths.ToSize(source.TopLeftToBottomRightSize));
                }
                if (source.TopRightToBottomLeftStyle.HasValue) {
                    border.DiagonalUp = HasNativeBorder(source.TopRightToBottomLeftStyle);
                    border.DiagonalUpBorder = CreateNativeCellBorderSide(source.TopRightToBottomLeftStyle, source.TopRightToBottomLeftColorValue, WordBorderLengths.ToSize(source.TopRightToBottomLeftSize));
                }
                effective[entry.Key] = border;
            }

            style.CellBorders = effective;
        }

        private static PdfCore.PdfCellBorderSide NativeHiddenCellBorderSide() =>
            new PdfCore.PdfCellBorderSide { Color = null, Width = global::OfficeIMO.OfficeLength.Points(0D) };

        private static bool IsNativeHiddenCellBorderSide(PdfCore.PdfCellBorderSide? side) =>
            side != null && !side.Color.HasValue && side.Width.ToPoints() <= 0D;

        private static void ReconcileNativeSharedBorders(
            WordTable table,
            TableLayout layout,
            NativeTableStyleDefaults tableStyleDefaults,
            PdfCore.PdfTableStyle style,
            Dictionary<(int Row, int Column), NativeDirectCellBorders> directBorders,
            WordPdfExportOptions? options) {
            var borders = new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>();
            foreach (var entry in style.CellBorders!) borders[entry.Key] = entry.Value;
            int headerRowCount = style.HeaderRowCount;
            bool hasHiddenEdge = false;
            foreach (PdfCore.PdfCellBorder border in borders.Values) {
                if (IsNativeHiddenCellBorderSide(border.TopBorder) ||
                    IsNativeHiddenCellBorderSide(border.RightBorder) ||
                    IsNativeHiddenCellBorderSide(border.BottomBorder) ||
                    IsNativeHiddenCellBorderSide(border.LeftBorder)) {
                    hasHiddenEdge = true;
                    break;
                }
            }
            if (!hasHiddenEdge && directBorders.Count == 0 && !HasNativeConditionalCellBorders(table, tableStyleDefaults)) return;

            const long maximumReconciliationCoordinates = 262_144L;
            int columnCount = GetNativeTableColumnCount(layout);
            var spans = new Dictionary<(int Row, int Column), (int Rows, int Columns)>();
            long occupiedCoordinates = 0;
            for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                int logicalColumn = GetNativeTableRowStartColumn(layout, rowIndex);
                foreach (WordTableCell cell in layout.Rows[rowIndex]) {
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    int columnSpan = GetNativeCellColumnSpan(cell);
                    if (!IsNativeVerticalMergeContinuation(cell)) {
                        var key = (rowIndex, logicalColumn);
                        int rowSpan = GetNativeCellRowSpan(cell);
                        spans[key] = (rowSpan, columnSpan);
                        occupiedCoordinates += (long)System.Math.Min(rowSpan, layout.Rows.Count - rowIndex) * columnSpan;
                        if (occupiedCoordinates > maximumReconciliationCoordinates) {
                            if (hasHiddenEdge) throw new System.IO.InvalidDataException(
                                "The table's collapsed-border grid exceeds the supported reconciliation limit.");
                            if (options != null) AddNativeExportWarning(options, "native-table-border-conflict-approximation", "table",
                                "The large table retains overlapping borders because its collapsed-border grid exceeds the supported reconciliation limit.");
                            return;
                        }
                    }
                    logicalColumn += columnSpan;
                }
            }
            var occupied = new Dictionary<(int Row, int Column), (int Row, int Column)>();
            foreach (var entry in spans) {
                for (int row = entry.Key.Item1; row < entry.Key.Item1 + entry.Value.Rows && row < layout.Rows.Count; row++) {
                    for (int column = entry.Key.Item2; column < entry.Key.Item2 + entry.Value.Columns; column++)
                        occupied[(row, column)] = entry.Key;
                }
            }

            ReconcileNativeCellTableBorders(table, layout, tableStyleDefaults, headerRowCount, columnCount,
                spans, occupied, borders, directBorders);
            style.CellBorders = borders;
            style.CollapseHorizontalCellBorders = true;
        }

        private enum NativeBorderEdge { Top, Right, Bottom, Left }

        private static void HideNativeNeighborBorder(
            Dictionary<(int Row, int Column), (int Row, int Column)> occupied,
            Dictionary<(int Row, int Column), (int Rows, int Columns)> spans,
            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder> borders,
            (int Row, int Column) source,
            (int Row, int Column) neighborPosition,
            NativeBorderEdge edge) {
            if (!occupied.TryGetValue(neighborPosition, out var neighborKey) || neighborKey == source ||
                !spans.TryGetValue(neighborKey, out var neighborSpan) ||
                !borders.TryGetValue(neighborKey, out PdfCore.PdfCellBorder? neighbor)) {
                return;
            }

            int rowSegment = neighborPosition.Row - neighborKey.Row;
            int columnSegment = neighborPosition.Column - neighborKey.Column;

            switch (edge) {
                case NativeBorderEdge.Top:
                    if (neighborSpan.Columns > 1) {
                        neighbor.HiddenTopColumnSegments ??= new HashSet<int>();
                        neighbor.HiddenTopColumnSegments.Add(columnSegment);
                        break;
                    }
                    neighbor.Top = false;
                    neighbor.TopBorder = NativeHiddenCellBorderSide();
                    break;
                case NativeBorderEdge.Right:
                    if (neighborSpan.Rows > 1) {
                        neighbor.HiddenRightRowSegments ??= new HashSet<int>();
                        neighbor.HiddenRightRowSegments.Add(rowSegment);
                        break;
                    }
                    neighbor.Right = false;
                    neighbor.RightBorder = NativeHiddenCellBorderSide();
                    break;
                case NativeBorderEdge.Bottom:
                    if (neighborSpan.Columns > 1) {
                        neighbor.HiddenBottomColumnSegments ??= new HashSet<int>();
                        neighbor.HiddenBottomColumnSegments.Add(columnSegment);
                        break;
                    }
                    neighbor.Bottom = false;
                    neighbor.BottomBorder = NativeHiddenCellBorderSide();
                    break;
                default:
                    if (neighborSpan.Rows > 1) {
                        neighbor.HiddenLeftRowSegments ??= new HashSet<int>();
                        neighbor.HiddenLeftRowSegments.Add(rowSegment);
                        break;
                    }
                    neighbor.Left = false;
                    neighbor.LeftBorder = NativeHiddenCellBorderSide();
                    break;
            }
        }

        private static void MaterializeNativeTableBorderGrid(PdfCore.PdfTableStyle style, TableLayout layout) {
            var effective = style.CellBorders == null
                ? new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>()
                : style.CellBorders.ToDictionary(static pair => pair.Key, static pair => pair.Value);
            MaterializeNativeTableBorderGrid(style, layout, effective);
            style.CellBorders = effective;
        }

        private static void MaterializeNativeTableBorderGrid(
            PdfCore.PdfTableStyle style,
            TableLayout layout,
            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder> effective) {
            if (!style.BorderColor.HasValue || style.BorderWidth.ToPoints() <= 0D) {
                return;
            }

            for (int rowIndex = 0; rowIndex < layout.Rows.Count; rowIndex++) {
                int logicalColumn = GetNativeTableRowStartColumn(layout, rowIndex);
                foreach (WordTableCell cell in layout.Rows[rowIndex]) {
                    if (IsNativeHorizontalMergeContinuation(cell)) {
                        continue;
                    }

                    int span = GetNativeCellColumnSpan(cell);
                    if (!IsNativeVerticalMergeContinuation(cell)) {
                        var key = (rowIndex, logicalColumn);
                        var inherited = new PdfCore.PdfCellBorder {
                            Color = style.BorderColor,
                            Width = style.BorderWidth
                        };
                        if (effective.TryGetValue(key, out PdfCore.PdfCellBorder? existing)) {
                            // A configured cell border is a full cell override. Conditional
                            // Word borders use side overrides and only replace those sides.
                            inherited = (existing.Color.HasValue && existing.Width.ToPoints() > 0D) ||
                                (!existing.Top && !existing.Right && !existing.Bottom && !existing.Left &&
                                 !existing.DiagonalUp && !existing.DiagonalDown)
                                ? existing.Clone()
                                : MergeNativeCellBorder(inherited, existing);
                        }
                        effective[key] = inherited;
                    }
                    logicalColumn += span;
                }
            }
            style.BorderColor = null;
            style.BorderWidth = global::OfficeIMO.OfficeLength.Points(0D);
        }
    }
}
