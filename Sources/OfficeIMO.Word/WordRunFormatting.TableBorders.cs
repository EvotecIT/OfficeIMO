using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordRunFormatting {
    internal static OfficeXmlNode ResolveTableCellBorder(WordTableCell cell, WordTableBorderSide side) =>
        ResolveTableCellBorder(cell, side, null);

    internal static OfficeXmlNode ResolveTableCellDiagonalBorder(WordTableCell cell, bool descending) =>
        ResolveTableCellBorder(cell, null, descending);

    private static OfficeXmlNode ResolveTableCellBorder(WordTableCell cell, WordTableBorderSide? side, bool? descending) {
        OfficeXmlNode node = cell.Node();
        OfficeXmlNode table = node.Ancestor(WordXml.W, "tbl");
        OfficeXmlNode tableProperties = table.WChild("tblPr");
        bool rightToLeft = WordTableAlignmentResolver.IsRightToLeft(tableProperties);
        OfficeXmlNode direct = ReadBorder(node.WChild("tcPr").WChild("tcBorders"));
        if (!direct.IsNone || table.IsNone) return direct;
        TableRunPaintState state = GetTableRunPaintState(table, GetStylesRoot(cell.Document));
        if (state.HasConditionalFormatting) {
            foreach (string condition in EnumerateTableRunConditions(state, node)) {
                foreach (OfficeXmlNode region in ConditionalRegions(state.Chain, condition)) {
                    OfficeXmlNode border = ReadBorder(region.WChild("tcPr").WChild("tcBorders"));
                    if (!border.IsNone) return border;
                }
            }
        }
        foreach (OfficeXmlNode style in state.Chain) {
            OfficeXmlNode border = ReadBorder(style.WChild("tcPr").WChild("tcBorders"));
            if (!border.IsNone) return border;
        }
        if (!side.HasValue || !state.Cells.TryGetValue(node, out var position)) return default;
        int physicalColumn = rightToLeft ? state.ColumnCount - position.Column - position.Span : position.Column;
        OfficeXmlNode tableBorder = ReadTableBorder(tableProperties.WChild("tblBorders"));
        if (!tableBorder.IsNone) return tableBorder;
        foreach (OfficeXmlNode style in state.Chain) {
            tableBorder = ReadTableBorder(style.WChild("tblPr").WChild("tblBorders"));
            if (!tableBorder.IsNone) return tableBorder;
        }
        return default;

        OfficeXmlNode ReadTableBorder(OfficeXmlNode borders) => side switch {
            WordTableBorderSide.Top => borders.WChild(position.Row == 0 ? "top" : "insideH"),
            WordTableBorderSide.Bottom => borders.WChild(position.Row + cell.RowSpan >= state.RowCount ? "bottom" : "insideH"),
            WordTableBorderSide.Left => physicalColumn == 0 ? ReadCellBorder(borders, side.Value, rightToLeft) : borders.WChild("insideV"),
            WordTableBorderSide.Right => physicalColumn + position.Span >= state.ColumnCount
                ? ReadCellBorder(borders, side.Value, rightToLeft) : borders.WChild("insideV"),
            _ => default
        };

        OfficeXmlNode ReadBorder(OfficeXmlNode borders) => side.HasValue
            ? ReadCellBorder(borders, side.Value, rightToLeft) : borders.WChild(descending == true ? "tl2br" : "tr2bl");
    }

    // The physical left and right sides read the leading and trailing edges: start and end, else the transitional
    // left and right, which ECMA-376 also defines as the leading and trailing edges, so in a right-to-left
    // (bidiVisual) table start and left are the right side. A borders element with both names takes start or end.
    private static OfficeXmlNode ReadCellBorder(OfficeXmlNode borders, WordTableBorderSide side, bool rightToLeft) {
        switch (side) {
            case WordTableBorderSide.Top: return borders.WChild("top");
            case WordTableBorderSide.Bottom: return borders.WChild("bottom");
            case WordTableBorderSide.Left:
            case WordTableBorderSide.Right:
                bool leading = (side == WordTableBorderSide.Left) != rightToLeft;
                OfficeXmlNode border = borders.WChild(leading ? "start" : "end");
                return border.IsNone ? borders.WChild(leading ? "left" : "right") : border;
            default: return default;
        }
    }
}
