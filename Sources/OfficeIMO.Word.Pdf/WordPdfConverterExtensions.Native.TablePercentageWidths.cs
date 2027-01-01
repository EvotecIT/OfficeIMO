using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Resolves percentage tables against Word's compatibility-dependent frame,
    /// after effective edge-cell margins and borders have been resolved.
    /// </summary>
    private static void ApplyNativeTablePercentageWidth(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, double? contentWidth, NativeTableStyleDefaults defaults) {
        if (!contentWidth.HasValue) return;
        OfficeXmlNode sourceWidth = table.PropertiesNode().WChild("tblW");
        if (!GetNativeTablePreferredWidth(sourceWidth, contentWidth).HasValue) sourceWidth = defaults.PreferredWidth;
        if (sourceWidth.IsNone || ResolveNativeTablePreferredWidthType(sourceWidth) != "pct") return;
        double? percent = GetNativeTablePreferredWidthPercent(sourceWidth);
        if (!percent.HasValue) return;

        bool legacyFrame = UsesNativeLegacyTableFrame(table, layout, style, defaults);
        if (GetNativePercentageReferenceWidth(table, layout, style, contentWidth, defaults) * percent is not { } width || width <= 0D) return;
        if (legacyFrame && style.AutoFitColumns) {
            // This is a preferred outer frame, not a cap on unbreakable content.
            style.PreferredWidth = global::OfficeIMO.OfficeLength.Points(width);
            style.AllowWidthBeyondFrame = true;
        } else if (!style.AutoFitColumns && style.AllowWidthBeyondFrame) {
            style.MaxWidth = global::OfficeIMO.OfficeLength.Points(width);
        }
    }

    /// <summary>The width that a whole table of 100 percent has.</summary>
    private static double? GetNativePercentageReferenceWidth(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, double? contentWidth, NativeTableStyleDefaults defaults) {
        // Before Word 2013 layout the frame takes in the outer cell margins, or half the borders where those are wider.
        var (leftBorder, rightBorder) = UsesNativeLegacyTableFrame(table, layout, style, defaults) ? default : GetNativeTableOuterBorderInsets(layout, style);
        return contentWidth - leftBorder - rightBorder + GetNativeLegacyFrameMargins(table, layout, style, defaults);
    }

    private static bool UsesNativeLegacyTableFrame(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) =>
        !UsesModernNativeWordLayout(table.Document) &&
        !UsesNativeSeparateTableCellBorders(table, style, defaults) && layout.Rows.Count > 0 && layout.Rows[0].Count > 0;

    /// <summary>The outer cell margins, or the half of wider borders, that Word lets a table hang into the page margins before Word 2013 layout.</summary>
    private static double GetNativeLegacyFrameMargins(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) =>
        HangsNativeLegacySpacedTable(table, style, defaults) && layout.Rows.Count > 0 && layout.Rows[0].Count > 0
            ? GetNativeLegacySpacedTableHang(layout, style, right: false) + GetNativeLegacySpacedTableHang(layout, style, right: true)
        : !UsesNativeLegacyTableFrame(table, layout, style, defaults) ? 0D
            : GetNativeLegacyFrameMargin(style, GetNativeTableRowStartColumn(layout, 0), right: false) +
                GetNativeLegacyFrameMargin(style, GetNativeTableLastCellStartColumn(layout, 0), right: true);

    private static double GetNativeLegacyFrameMargin(PdfCore.PdfTableStyle style, int column, bool right) =>
        Math.Max(GetNativeTableCellHorizontalMargin(style, 0, column, right), GetNativeTableCellBorderInset(style, 0, column, right));

    /// <summary>
    /// An unstyled legacy table in a document without Normal Table defaults its text
    /// indent to the first cell margin. An effective table style supplies its own zero or
    /// authored indent, even when Normal Table's other child formatting is ignored.
    /// </summary>
    private static void ApplyNativeLegacyTableDefaultIndent(WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) {
        if (UsesModernNativeWordLayout(table.Document) ||
            MapNativeTableAlignment(ResolveNativeTableAlignment(table, defaults)) != global::OfficeIMO.OfficeAlignment.Left ||
            !HasNativeLegacyDefaultIndent(table, defaults))
            return;
        // A border thicker than the margin moves the text, not the grid.
        int column = GetNativeTableRowStartColumn(layout, 0);
        style.IndentStart = global::OfficeIMO.OfficeLength.Points(Math.Max(GetNativeTableCellHorizontalMargin(style, 0, column, right: false),
            GetNativeTableCellBorderInset(style, 0, column, right: false)));
    }

    private static bool HasNativeLegacyDefaultIndent(WordTable table, NativeTableStyleDefaults defaults) {
        if (GetNativeTableLeftIndent(table.PropertiesNode().WChild("tblInd")).HasValue || defaults.LeftIndent.HasValue) return false;
        NativeStyleLookupCache? styles = GetNativeStyleLookupCache(table.Document);
        string? styleId = styles?.ResolveTableStyleId(GetNativeTableStyleId(table));
        return styleId == null || !styles!.TableStyles.ContainsKey(styleId);
    }

    private static int GetNativeTableLastCellStartColumn(TableLayout layout, int row) {
        int column = GetNativeTableRowStartColumn(layout, row);
        int lastColumn = column;
        foreach (WordTableCell cell in layout.Rows[row]) {
            if (IsNativeHorizontalMergeContinuation(cell)) continue;
            lastColumn = column;
            column += GetNativeCellColumnSpan(cell);
        }
        return lastColumn;
    }
}
