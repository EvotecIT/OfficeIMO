using System.Linq;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static bool HasNativeHiddenCellMark(WordTableCell cell) =>
            cell.Node().WChild("tcPr").WChild("hideMark") is { Exists: true } mark && mark.IsOn();

        private static PdfCore.PdfCellPadding? ReadNativeTableRowVerticalMarginExceptions(WordTableRow row) {
            OfficeXmlNode margins = row.Node().WChild("tblPrEx").WChild("tblCellMar");
            OfficeXmlNode top = margins.WChild("top");
            OfficeXmlNode bottom = margins.WChild("bottom");
            double? topPoints = top.WAttr("type") == "dxa" ? ConvertNativeTwipsToPoints(top.WAttr("w")) : null;
            double? bottomPoints = bottom.WAttr("type") == "dxa" ? ConvertNativeTwipsToPoints(bottom.WAttr("w")) : null;
            if (!topPoints.HasValue && !bottomPoints.HasValue) return null;
            return new PdfCore.PdfCellPadding {
                Top = topPoints.HasValue ? OfficeLength.Points(topPoints.Value) : null,
                Bottom = bottomPoints.HasValue ? OfficeLength.Points(bottomPoints.Value) : null
            };
        }

        /// <summary>Resolves authored row heights into physical Word cell boxes, including effective vertical cell margins.</summary>
        private static void ApplyNativeUnspacedTableRowMargins(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style) {
            // Spaced cells use their independent border-frame geometry instead.
            if (style.CellSpacing.ToPoints() > 0D || style.BorderFrame?.Border != null) return;
            IReadOnlyList<WordTableRow> sourceRows = GetNativeVisibleTableRows(table);
            var minimums = style.RowMinHeights?.Select(static length => length?.ToPoints()).ToList() ?? new List<double?>();
            var fixedHeights = style.FixedRowHeights?.Select(static length => length?.ToPoints()).ToList() ?? new List<double?>();
            while (minimums.Count < sourceRows.Count) minimums.Add(null);
            while (fixedHeights.Count < sourceRows.Count) fixedHeights.Add(null);
            bool hasMinimum = false, hasFixed = false;
            for (int row = 0; row < sourceRows.Count; row++) {
                double top = GetNativeTableRowMargin(layout, style, row, top: true);
                double bottom = GetNativeTableRowMargin(layout, style, row, top: false);
                ApplyNativeRowVerticalMargins(layout, style, row, top, bottom);
                OfficeXmlNode height = sourceRows[row].Node().WChild("trPr").WChild("trHeight");
                uint? heightValue = height.WUInt32("val");
                string? heightRule = height.WAttr("hRule");
                if (heightValue is not > 0 || heightRule == "auto") continue;
                double points = heightValue.Value / 20D;
                if (heightRule == "exact") {
                    fixedHeights[row] = points + bottom;
                    hasFixed = true;
                } else {
                    // Rows meet at the middle of the rule between them, so each edge holds half of its rule.
                    double topRule = GetNativeTableRowEdgeInset(layout, style, row, top: true);
                    double bottomRule = GetNativeTableRowEdgeInset(layout, style, row, top: false);
                    // A row's own top rule adds to its top margin; a rule left to the row above lies within that margin.
                    bool declaresTop = GetNativeTableRowBorderInset(layout, style, row, top: true) > 0D;
                    minimums[row] = points + bottom + bottomRule + (declaresTop ? top + topRule : Math.Max(top - topRule, topRule));
                    hasMinimum = true;
                }
            }
            if (hasFixed) style.FixedRowHeights = (fixedHeights) is { } lengths2322 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths2322, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
            if (hasMinimum) style.RowMinHeights = (minimums) is { } lengths2386 ? System.Linq.Enumerable.ToList(System.Linq.Enumerable.Select(lengths2386, static length => length.HasValue ? (global::OfficeIMO.OfficeLength?)global::OfficeIMO.OfficeLength.Points(length.Value) : null)) : null;
        }

        /// <summary>Rows share the rule between them, whichever of the two rows declares it.</summary>
        private static double GetNativeTableRowEdgeInset(TableLayout layout, PdfCore.PdfTableStyle style, int row, bool top) {
            double own = GetNativeTableRowBorderInset(layout, style, row, top);
            int neighbour = top ? row - 1 : row + 1;
            return neighbour < 0 || neighbour >= layout.Rows.Count ? own
                : Math.Max(own, GetNativeTableRowBorderInset(layout, style, neighbour, !top));
        }

        private static double GetNativeTableRowBorderInset(TableLayout layout, PdfCore.PdfTableStyle style, int row, bool top) {
            double maximum = 0D;
            int column = GetNativeTableRowStartColumn(layout, row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                if (!IsNativeVerticalMergeContinuation(cell)) {
                    double thickness = style.BorderColor.HasValue ? style.BorderWidth.ToPoints() : 0D;
                    if (style.CellBorders?.TryGetValue((row, column), out PdfCore.PdfCellBorder? border) == true)
                        thickness = GetNativeFrameSide(border, top)?.PaintThickness ?? 0D;
                    maximum = Math.Max(maximum, thickness / 2D);
                }
                column += GetNativeCellColumnSpan(cell);
            }
            return maximum;
        }

        /// <summary>Word neighbors use the row's largest effective vertical margins for their text alignment frame.</summary>
        private static void ApplyNativeRowVerticalMargins(TableLayout layout, PdfCore.PdfTableStyle style, int row, double top, double bottom) {
            int column = layout.GetRowStartColumn(row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                int span = GetNativeCellColumnSpan(cell);
                if (!IsNativeVerticalMergeContinuation(cell)) {
                    PdfCore.PdfCellPadding? padding = null;
                    style.CellPaddings?.TryGetValue((row, column), out padding);
                    double ownTop = padding?.Top?.ToPoints() ?? style.EffectiveCellPaddingTop;
                    double ownBottom = padding?.Bottom?.ToPoints() ?? style.EffectiveCellPaddingBottom;
                    if (ownTop < top && style.BorderFrame?.Border != null &&
                        style.CellBorders?.TryGetValue((row, column), out PdfCore.PdfCellBorder? border) == true &&
                        border.PaintInsideFrame) {
                        // Text aligns on the shared row margin, but each separate
                        // cell retains its authored top margin inside that frame.
                        PdfCore.PdfCellBorder prepared = border.Clone();
                        prepared.PaintTopInset = top - ownTop;
                        style.SetCellBorder(row, column, prepared);
                    }
                    if (ownTop < top || ownBottom < bottom) {
                        // Replace the effective PDF value without modifying source cells or caller-owned padding objects.
                        style.SetCellPadding(row, column, new PdfCore.PdfCellPadding {
                            Left = padding?.Left, Right = padding?.Right, Bottom = global::OfficeIMO.OfficeLength.Points(bottom), Top = global::OfficeIMO.OfficeLength.Points(top)
                        });
                    }
                }
                column += span;
            }
        }
    }
}
