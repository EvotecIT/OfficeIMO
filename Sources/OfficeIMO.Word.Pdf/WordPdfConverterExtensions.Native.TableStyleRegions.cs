namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// One conditional part of a table style, such as its first row or a band, over one of its cells. The left, right, top and
        /// bottom borders of the part run along its own edges. Its insideH and insideV borders run between its cells.
        /// </summary>
        private readonly struct NativeTableStyleRegion {
            private readonly OfficeXmlNode _borders;
            private readonly bool _top, _right, _bottom, _left, _ignoresHiddenInsideH;

            internal NativeTableStyleRegion(OfficeXmlNode borders, bool top, bool right, bool bottom, bool left, bool ignoresHiddenInsideH = false) {
                _borders = borders;
                (_top, _right, _bottom, _left) = (top, right, bottom, left);
                _ignoresHiddenInsideH = ignoresHiddenInsideH;
            }

            /// <summary>The border that the part sets on this side of the cell, or none.</summary>
            internal OfficeXmlNode Side(NativeBorderEdge edge) {
                OfficeXmlNode side = edge switch {
                    NativeBorderEdge.Top => _borders.WChild(_top ? "top" : "insideH"),
                    NativeBorderEdge.Bottom => _borders.WChild(_bottom ? "bottom" : "insideH"),
                    NativeBorderEdge.Right => _right ? FirstNativeBorderSide(_borders, "right", "end") : _borders.WChild("insideV"),
                    _ => _left ? FirstNativeBorderSide(_borders, "left", "start") : _borders.WChild("insideV")
                };
                return !HasNativeConditionalBorderOverride(side) ||
                    _ignoresHiddenInsideH && side.LocalName == "insideH" && !HasNativeBorder(side.WVal()) ? OfficeXmlNode.None : side;
            }
        }

        /// <summary>The parts of the table style that hold a cell, each overriding the ones before it.</summary>
        private static IEnumerable<NativeTableStyleRegion> GetNativeTableStyleRegions(WordTable table, TableLayout layout,
            NativeTableStyleDefaults defaults, int headerRows, int columns, (int Row, int Column) cell, (int Rows, int Columns) span) {
            int rows = layout.Rows.Count, lastRow = Math.Min(rows, cell.Row + span.Rows) - 1, lastColumn = cell.Column + span.Columns - 1;
            bool left = cell.Column == 0, right = lastColumn >= columns - 1, top = cell.Row == 0, bottom = lastRow == rows - 1;
            bool hasFooter = table.ConditionalFormattingLastRow == true && rows > headerRows;
            int footerStart = hasFooter ? rows - 1 : rows;
            // Before Word 2013 layout, a column cannot hide the rules between its rows.
            bool olderLayout = !UsesModernNativeWordLayout(table.Document);

            OfficeXmlNode band = GetNativeHorizontalBandStyle(table, defaults, cell.Row, headerRows, footerStart).CellBorders;
            if (band.Exists) {
                int offset = (cell.Row - headerRows) % defaults.RowBandSize;
                yield return new NativeTableStyleRegion(band, top: offset == 0, right,
                    bottom: lastRow >= Math.Min(cell.Row - offset + defaults.RowBandSize, footerStart) - 1, left);
            }
            band = GetNativeVerticalBandStyle(table, defaults, cell.Row, cell.Column, headerRows, footerStart).CellBorders;
            if (band.Exists) {
                int offset = (cell.Column - (table.ConditionalFormattingFirstColumn == true ? 1 : 0)) % defaults.ColumnBandSize;
                yield return new NativeTableStyleRegion(band, top, right: lastColumn >= Math.Min(cell.Column - offset + defaults.ColumnBandSize, columns) - 1,
                    bottom, left: offset == 0, olderLayout);
            }
            if (table.ConditionalFormattingFirstColumn == true && left)
                yield return new NativeTableStyleRegion(defaults.FirstColumnStyle.CellBorders, top, right: true, bottom, left: true, olderLayout);
            if (table.ConditionalFormattingLastColumn == true && right)
                yield return new NativeTableStyleRegion(defaults.LastColumnStyle.CellBorders, top, right: true, bottom, left: true, olderLayout);
            if (table.ConditionalFormattingFirstRow == true && cell.Row == 0)
                yield return new NativeTableStyleRegion(defaults.FirstRowStyle.CellBorders, top: true, right, bottom: true, left);
            if (hasFooter && cell.Row == rows - 1)
                yield return new NativeTableStyleRegion(defaults.LastRowStyle.CellBorders, top: true, right, bottom: true, left);
        }

        /// <summary>Whether a conditional part of the table style sets this side of the cell.</summary>
        private static bool HasNativeConditionalCellBorder(WordTable table, TableLayout layout, NativeTableStyleDefaults defaults,
            int headerRows, int columns, (int Row, int Column) cell, (int Rows, int Columns) span, NativeBorderEdge edge) =>
            GetNativeTableStyleRegions(table, layout, defaults, headerRows, columns, cell, span).Any(region => region.Side(edge).Exists);
    }
}
