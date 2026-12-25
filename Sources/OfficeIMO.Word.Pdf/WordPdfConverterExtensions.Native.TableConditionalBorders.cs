using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private static void ApplyNativeTableConditionalBorders(WordTable table, TableLayout layout, NativeTableStyleDefaults tableStyleDefaults, PdfCore.PdfTableStyle style) {
            if (layout.Rows.Count == 0 || !HasNativeConditionalCellBorders(table, tableStyleDefaults)) {
                return;
            }

            Dictionary<(int Row, int Column), PdfCore.PdfCellBorder> cellBorders = style.CellBorders == null
                ? new Dictionary<(int Row, int Column), PdfCore.PdfCellBorder>()
                : style.CellBorders.ToDictionary(static pair => pair.Key, static pair => pair.Value);
            bool changed = false;
            int columnCount = GetNativeTableColumnCount(layout);
            bool olderLayout = !UsesModernNativeWordLayout(table.Document);
            foreach (var cell in EnumerateNativeTableCellPositions(layout)) {
                var key = (cell.Row, cell.Column);
                foreach (NativeTableStyleRegion region in GetNativeTableStyleRegions(table, layout, tableStyleDefaults, olderLayout,
                    style.HeaderRowCount, columnCount, key, (GetNativeCellRowSpan(cell.Cell), cell.ColumnSpan))) {
                    PdfCore.PdfCellBorder? border = CreateNativeTableConditionalCellBorder(region);
                    if (border == null) continue;
                    cellBorders[key] = MergeNativeCellBorder(cellBorders.TryGetValue(key, out PdfCore.PdfCellBorder? existing) ? existing : null, border);
                    changed = true;
                }
            }

            if (changed) {
                style.CellBorders = cellBorders;
            }
        }

        private static PdfCore.PdfCellBorder? CreateNativeTableConditionalCellBorder(NativeTableStyleRegion region) {
            OfficeXmlNode top = region.Side(NativeBorderEdge.Top), right = region.Side(NativeBorderEdge.Right);
            OfficeXmlNode bottom = region.Side(NativeBorderEdge.Bottom), left = region.Side(NativeBorderEdge.Left);
            if (top.IsNone && right.IsNone && bottom.IsNone && left.IsNone) {
                return null;
            }

            return new PdfCore.PdfCellBorder {
                Color = null,
                Width = global::OfficeIMO.OfficeLength.Points(0D),
                TopBorder = CreateNativeConditionalBorderSide(top),
                RightBorder = CreateNativeConditionalBorderSide(right),
                BottomBorder = CreateNativeConditionalBorderSide(bottom),
                LeftBorder = CreateNativeConditionalBorderSide(left),
                Top = top.Exists,
                Right = right.Exists,
                Bottom = bottom.Exists,
                Left = left.Exists
            };
        }

        /// <summary>The first border side present under one of its two names (physical, then logical).</summary>
        private static OfficeXmlNode FirstNativeBorderSide(OfficeXmlNode borders, string localName, string alternateLocalName) {
            OfficeXmlNode side = borders.WChild(localName);
            return side.Exists ? side : borders.WChild(alternateLocalName);
        }

        private static bool HasNativeConditionalBorderOverride(OfficeXmlNode border) =>
            HasNativeBorder(border.WVal()) || border.WVal() == "nil" || border.WVal() == "none" &&
            !IsNativeUnsetCellBorder(HasNativeBorderNumber(border, "sz"), HasNativeBorderNumber(border, "space"),
                border.WAttr("color") is { Length: > 0 } color && color != "auto");

        private static bool HasNativeBorderNumber(OfficeXmlNode border, string attribute) => border.WAttr(attribute) is { Length: > 0 } value && value != "0";

        private static PdfCore.PdfCellBorderSide? CreateNativeConditionalBorderSide(OfficeXmlNode border) {
            if (!HasNativeBorder(border.WVal())) {
                return new PdfCore.PdfCellBorderSide { Color = null, Width = global::OfficeIMO.OfficeLength.Points(0D) };
            }

            return CreateNativeCellBorderSide(border);
        }

        private static PdfCore.PdfCellBorder MergeNativeCellBorder(PdfCore.PdfCellBorder? existing, PdfCore.PdfCellBorder overlay) {
            PdfCore.PdfCellBorder result = existing?.Clone() ?? new PdfCore.PdfCellBorder {
                Color = null,
                Width = global::OfficeIMO.OfficeLength.Points(0D),
                Top = false,
                Right = false,
                Bottom = false,
                Left = false,
                DiagonalUp = false,
                DiagonalDown = false
            };

            if (overlay.Top) {
                result.Top = true;
                result.TopBorder = overlay.TopBorder;
            }

            if (overlay.Right) {
                result.Right = true;
                result.RightBorder = overlay.RightBorder;
            }

            if (overlay.Bottom) {
                result.Bottom = true;
                result.BottomBorder = overlay.BottomBorder;
            }

            if (overlay.Left) {
                result.Left = true;
                result.LeftBorder = overlay.LeftBorder;
            }

            return result;
        }
    }
}
