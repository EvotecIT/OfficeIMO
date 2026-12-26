using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word;

internal static partial class WordRunFormatting {
    /// <summary>
    /// Resolves one side of a cell's margin in twentieths of a point, in Word's order: the cell's own margin, its
    /// row's exception (<c>tblPrEx</c>), the table style's conditional cell margin for the regions its row is in,
    /// the table's default cell margin, its table style's, else Word's default of 108 at the sides and none above
    /// and below. A margin that is not in twips (such as <c>nil</c>) is skipped. <paramref name="side"/> is the
    /// physical top, bottom, left or right. The left and right sides read the leading and trailing edges: start
    /// and end, else the transitional left and right, which ECMA-376 also defines as the leading and trailing
    /// edges, so in a right-to-left (<c>bidiVisual</c>) table <c>start</c> and <c>left</c> are the right side.
    /// </summary>
    internal static int ResolveTableCellMarginTwips(WordTableCell cell, WordTable table, string side) {
        OfficeXmlNode tableProperties = table.Node().WChild("tblPr");
        bool rightToLeft = WordTableAlignmentResolver.IsRightToLeft(tableProperties);
        bool leading = side == (rightToLeft ? "right" : "left");
        string? logical = side is "left" or "right" ? (leading ? "start" : "end") : null;
        string legacy = side is "left" or "right" ? (leading ? "left" : "right") : side;
        OfficeXmlNode cellNode = cell.Node();
        OfficeXmlNode rowNode = cellNode.Ancestor(WordXml.W, "tr");
        if (Read(cellNode.WChild("tcPr").WChild("tcMar")) is int own) return own;
        if (Read(rowNode.WChild("tblPrEx").WChild("tblCellMar")) is int rowException) return rowException;
        OfficeXmlNode styles = GetStylesRoot(table.Document);
        OfficeXmlNode[] chain = GetStyleChain(styles, tableProperties.WChild("tblStyle").WVal(), "table").ToArray();
        if (chain.Any(style => style.WElements("tblStylePr").Any(region => region.WChild("tcPr").WChild("tcMar").Exists))) {
            // Word applies a conditional cell margin to the whole row, so a region any cell of the row is in
            // (a first column, a band, a corner) sets the margin of every cell in it.
            TableRunPaintState state = GetTableRunPaintState(table.Node(), styles);
            var conditions = new HashSet<string>(StringComparer.Ordinal);
            foreach (OfficeXmlNode rowCell in WordTableXml.Cells(rowNode)) {
                foreach (string condition in EnumerateTableSemanticRunConditions(state, rowCell)) conditions.Add(condition);
            }
            foreach (string condition in ConditionalCellMarginPrecedence) {
                if (!conditions.Contains(condition)) continue;
                foreach (OfficeXmlNode region in ConditionalRegions(state.Chain, condition)) {
                    if (Read(region.WChild("tcPr").WChild("tcMar")) is int conditional) return conditional;
                }
            }
        }
        if (Read(tableProperties.WChild("tblCellMar")) is int direct) return direct;
        foreach (OfficeXmlNode style in chain) {
            if (Read(style.WChild("tblPr").WChild("tblCellMar")) is int inherited) return inherited;
        }
        return side is "left" or "right" ? 108 : 0;

        int? Read(OfficeXmlNode margins) {
            // A margin element with both names takes start or end.
            OfficeXmlNode margin = logical != null ? margins.WChild(logical) : default;
            if (margin.IsNone) margin = margins.WChild(legacy);
            if (margin.IsNone) return null;
            if (margin.WAttr("type") is not (null or "dxa")) return null;
            return Math.Max(0, WordXml.ParseWholeTwips(margin.WAttr("w")) ?? 0);
        }
    }

    // Highest first, as the semantic run conditions are ordered: corners, rows, columns, then bands.
    private static readonly string[] ConditionalCellMarginPrecedence = {
        "seCell", "swCell", "neCell", "nwCell", "lastRow", "firstRow", "lastCol", "firstCol",
        "band1Vert", "band2Vert", "band1Horz", "band2Horz"
    };

    internal static OfficeXmlNode ResolveTableShading(WordTable table) {
        OfficeXmlNode properties = table.Node().WChild("tblPr");
        OfficeXmlNode direct = properties.WChild("shd");
        if (!direct.IsNone) return direct;
        foreach (OfficeXmlNode style in GetStyleChain(GetStylesRoot(table.Document), properties.WChild("tblStyle").WVal(), "table")) {
            if (IsBuiltInNormalTableStyle(style.WAttr("styleId"))) break;
            OfficeXmlNode shading = style.WChild("tblPr").WChild("shd");
            if (!shading.IsNone) return shading;
        }
        return default;
    }

    internal static OfficeXmlNode ResolveTableCellShading(WordTableCell cell) =>
        ResolveTableCellShading(cell.Node(), GetStylesRoot(cell.Document));

    internal static OfficeXmlNode ResolveContainingTableCellShading(WordParagraph paragraph) =>
        ResolveTableCellShading(paragraph.ParagraphNode.Ancestor(WordXml.W, "tc"), GetStylesRoot(paragraph._document));

    private static OfficeXmlNode ResolveTableCellShading(OfficeXmlNode cell, OfficeXmlNode styles) {
        OfficeXmlNode direct = cell.WChild("tcPr").WChild("shd");
        if (!direct.IsNone) return direct;
        OfficeXmlNode table = cell.Ancestor(WordXml.W, "tbl");
        if (table.IsNone) return default;
        OfficeXmlNode tableShading = table.WChild("tblPr").WChild("shd");
        if (!tableShading.IsNone) return tableShading;
        TableRunPaintState state = GetTableRunPaintState(table, styles);
        if (state.HasConditionalFormatting) {
            foreach (string condition in EnumerateTableRunConditions(state, cell)) {
                foreach (OfficeXmlNode region in ConditionalRegions(state.Chain, condition)) {
                    OfficeXmlNode shading = region.WChild("tcPr").WChild("shd");
                    if (!shading.IsNone) return shading;
                }
            }
        }
        foreach (OfficeXmlNode style in state.Chain) {
            OfficeXmlNode shading = style.WChild("tcPr").WChild("shd");
            if (shading.IsNone) shading = style.WChild("tblPr").WChild("shd");
            if (!shading.IsNone) return shading;
        }
        return default;
    }

    /// <summary>Reads the nearest table's conditional and whole-table paint in override order.</summary>
    internal static IEnumerable<OfficeXmlNode> EnumerateTableRunPropertySources(WordParagraph paragraph) {
        var context = GetTableRunPropertyContext(paragraph.ParagraphNode, GetStylesRoot(paragraph._document));
        if (!context.HasValue) yield break;
        var (cell, state) = context.Value;
        foreach (string condition in EnumerateTableRunConditions(state, cell)) {
            foreach (OfficeXmlNode region in ConditionalRegions(state.Chain, condition)) {
                OfficeXmlNode properties = region.WChild("rPr");
                if (HasRunPaint(properties)) yield return properties;
            }
        }
        foreach (OfficeXmlNode style in state.Chain) {
            OfficeXmlNode properties = style.WChild("rPr");
            if (HasRunPaint(properties)) yield return properties;
        }
    }

    /// <summary>
    /// Reads the complete table-style cascade for a paragraph's run (<c>rPr</c>) or paragraph (<c>pPr</c>) properties,
    /// including authored normal-table styles, highest precedence first.
    /// </summary>
    internal static IEnumerable<OfficeXmlNode> EnumerateTableRunPropertySources(OfficeXmlNode paragraph, OfficeXmlNode styles, string propertiesName = "rPr") {
        var context = GetTableRunPropertyContext(paragraph, styles);
        if (!context.HasValue) yield break;
        var (cell, state) = context.Value;
        foreach (string condition in EnumerateTableSemanticRunConditions(state, cell)) {
            // A derived conditional block replaces its base block as a unit.
            OfficeXmlNode properties = ConditionalRegions(state.RunChain, condition)
                .Select(region => region.WChild(propertiesName)).FirstOrDefault(value => !value.IsNone);
            if (!properties.IsNone) yield return properties;
        }
        foreach (OfficeXmlNode style in state.RunChain) {
            OfficeXmlNode properties = style.WChild(propertiesName);
            if (!properties.IsNone) yield return properties;
        }
    }

    private static bool HasRunPaint(OfficeXmlNode properties) =>
        !properties.WChild("shd").IsNone || ReadRunHighlight(properties) != null;

    private static (OfficeXmlNode Cell, TableRunPaintState State)? GetTableRunPropertyContext(OfficeXmlNode paragraph, OfficeXmlNode styles) {
        OfficeXmlNode cell = paragraph.Ancestor(WordXml.W, "tc");
        OfficeXmlNode table = cell.Ancestor(WordXml.W, "tbl");
        return table.IsNone ? null : (cell, GetTableRunPaintState(table, styles));
    }

    private static IEnumerable<OfficeXmlNode> ConditionalRegions(OfficeXmlNode[] chain, string condition) {
        foreach (OfficeXmlNode style in chain) {
            foreach (OfficeXmlNode region in style.WElements("tblStylePr").Where(node => node.WAttr("type") == condition).Reverse())
                yield return region;
        }
    }

    /// <summary>Includes native corner regions only when both of their row/column edges are enabled.</summary>
    private static IEnumerable<string> EnumerateTableSemanticRunConditions(TableRunPaintState state, OfficeXmlNode cell) {
        if (state.Cells.TryGetValue(cell, out var position)) {
            bool top = (state.Mask & 0x0020) != 0 && position.Row == 0;
            bool bottom = (state.Mask & 0x0040) != 0 && position.Row + 1 == state.RowCount;
            bool left = (state.Mask & 0x0080) != 0 && position.Column == 0;
            bool right = (state.Mask & 0x0100) != 0 && state.ColumnCount > 0 && (long)position.Column + position.Span >= state.ColumnCount;
            // Reverse native precedence so corners precede row/column edges and bands.
            if (bottom && right) yield return "seCell";
            if (bottom && left) yield return "swCell";
            if (top && right) yield return "neCell";
            if (top && left) yield return "nwCell";
        }
        foreach (string condition in EnumerateTableRunConditions(state, cell)) yield return condition;
    }

    private static bool IsBuiltInNormalTableStyle(string? styleId) =>
        string.Equals(styleId, "TableNormal", StringComparison.Ordinal) ||
        string.Equals(styleId, "NormalTable", StringComparison.Ordinal);

    /// <summary>
    /// Resolves band-one and band-two run paint before the edge conditions, including the
    /// contiguous repeated-header/body/footer boundaries. Logical columns include omitted
    /// leading cells and merged spans; corner overrides remain outside this supported set.
    /// </summary>
    private static IEnumerable<string> EnumerateTableRunConditions(TableRunPaintState state, OfficeXmlNode cell) {
        if (!state.Cells.TryGetValue(cell, out var position)) yield break;
        int rowIndex = position.Row, column = position.Column, mask = state.Mask;
        int headerRows = state.HeaderRows, footerStart = state.FooterStart, columnCount = state.ColumnCount;
        bool firstRow = (mask & 0x0020) != 0, lastRow = (mask & 0x0040) != 0;

        // Reverse the native low-to-high merge order. An inherited condition outranks
        // a derived whole-table property, while a derived property wins within a condition.
        if (lastRow && rowIndex >= footerStart)
            yield return "lastRow";
        if (firstRow && rowIndex == 0)
            yield return "firstRow";
        if ((mask & 0x0100) != 0 && columnCount > 0 && (long)column + position.Span >= columnCount)
            yield return "lastCol";
        if ((mask & 0x0080) != 0 && column == 0)
            yield return "firstCol";
        if (rowIndex >= headerRows && rowIndex < footerStart) {
            int bandColumn = column - ((mask & 0x0080) != 0 ? 1 : 0);
            if ((mask & 0x0400) == 0 && state.ColumnBandSize > 0 && bandColumn >= 0)
                yield return bandColumn / state.ColumnBandSize % 2 == 0
                    ? "band1Vert" : "band2Vert";
            if ((mask & 0x0200) == 0 && state.RowBandSize > 0)
                yield return (rowIndex - headerRows) / state.RowBandSize % 2 == 0
                    ? "band1Horz" : "band2Horz";
        }
    }
}
