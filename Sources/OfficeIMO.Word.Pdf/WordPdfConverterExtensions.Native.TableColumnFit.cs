using System.Linq;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Hands the authored widths of an automatic table to layout. Word fits such a table again from its cells
    /// whenever it lays it out, so the stored column grid has no say.
    /// </summary>
    private static void ApplyNativeAutomaticColumnFit(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style,
        double? contentWidth, NativeTableStyleDefaults defaults, PdfCore.PdfTableStyle? callerStyle, bool containedTable) {
        if (!style.AutoFitColumns || style.BorderFrame?.Border != null || style.CellSpacing.ToPoints() > 0D) return;
        // Only the widths that the caller's own style asks for limit the fit; the converted style also carries ones derived from the document.
        var fit = new PdfCore.PdfAutomaticColumnFit {
            Cells = GetNativeAutomaticCellWidths(table, layout), MaximumWidth = callerStyle?.MaxWidth?.ToPoints(),
            ColumnWidths = callerStyle?.ColumnWidths, ColumnWidthWeights = callerStyle?.ColumnWidthWeights,
            MinimumColumnWidths = callerStyle?.ColumnMinWidths, MaximumColumnWidths = callerStyle?.ColumnMaxWidths
        };
        OfficeXmlNode width = table.PropertiesNode().WChild("tblW");
        string? type = ResolveNativeTablePreferredWidthType(width);
        if (width.IsNone || type is not ("dxa" or "pct" or "auto")) {
            width = defaults.PreferredWidth;
            type = ResolveNativeTablePreferredWidthType(width);
        }
        if (type == "pct") fit.TableWidthFraction = GetNativeTablePreferredWidthPercent(width);
        else if (type == "dxa") fit.TableWidth = GetNativeTablePreferredWidth(width, null);

        bool modern = UsesModernNativeWordLayout(table.Document);
        fit.AvailableWidth = containedTable ? null : contentWidth;
        var (left, right) = GetNativeTableOuterBorderInsets(layout, style);
        double start = left;
        if (!containedTable && UsesNativeLegacyTableFrame(table, layout, style, defaults)) {
            fit.AvailableWidthAdjustment = GetNativeLegacyFrameMargins(table, layout, style, defaults);
            start = -GetNativeLegacyFrameMargin(style, GetNativeTableRowStartColumn(layout, 0), right: false);
        } else {
            fit.AvailableWidthAdjustment = -left - right;
        }
        // Word 2013 layout leaves the indent of a centered or right-aligned table out; earlier layouts still make room for it.
        fit.AutomaticIndent = style.Position != null ? 0D : modern ||
            MapNativeTableAlignment(ResolveNativeTableAlignment(table, defaults)) == global::OfficeIMO.OfficeAlignment.Left
                ? style.IndentStart.ToPoints()
                : GetNativeTableLeftIndent(table.PropertiesNode().WChild("tblInd")) ?? defaults.LeftIndent ?? 0D;
        fit.WidestWidth = NativeWidestTableExtent - fit.AutomaticIndent - start - right;
        fit.UsesEarlierLayoutIndents = !modern;
        style.AutomaticColumnFit = fit;
        style.StoredColumnWidths = null;
        style.AutoFitWidthUsesContentMinimum = true;
        style.AllowWidthBeyondFrame = true;
    }

    private static List<PdfCore.PdfAutomaticColumnFit.CellWidth> GetNativeAutomaticCellWidths(WordTable table, TableLayout layout) {
        var cells = new List<PdfCore.PdfAutomaticColumnFit.CellWidth>();
        var authored = new bool[layout.ColumnWidths.Length];
        for (int row = 0; row < layout.Rows.Count; row++) {
            int column = GetNativeTableRowStartColumn(layout, row);
            foreach (WordTableCell cell in layout.Rows[row]) {
                if (IsNativeHorizontalMergeContinuation(cell)) continue;
                int span = GetNativeCellColumnSpan(cell);
                double? points = WordTableWidthNative.AbsoluteCellPoints(cell);
                if (!points.HasValue && WordTableWidthNative.PreservesCellGrid(cell))
                    points = layout.ColumnWidths.Skip(column).Take(span).Sum(value => (double)value);
                double? fraction = points.HasValue ? null : GetNativeTableCellPreferredWidthPercent(cell);
                cells.Add(new PdfCore.PdfAutomaticColumnFit.CellWidth(row, column, span, points, fraction, !cell.WrapText));
                for (int end = column + span; column < end; column++)
                    if (column < authored.Length) authored[column] |= points.HasValue || fraction.HasValue;
            }
        }
        // A hidden row has no content to fit, but the widths of its cells count.
        foreach (var (cell, column, span) in layout.HiddenCells) {
            double? points = WordTableWidthNative.AbsoluteCellPoints(cell), fraction = points.HasValue ? null : GetNativeTableCellPreferredWidthPercent(cell);
            if (!points.HasValue && !fraction.HasValue) continue;
            cells.Add(new PdfCore.PdfAutomaticColumnFit.CellWidth(Row: -1, column, span, points, fraction, KeepsPoints: false));
            for (int covered = column; covered < column + span; covered++) authored[covered] = true;
        }
        AddNativeSkippedColumnWidths(table, layout, cells, authored);
        return cells;
    }

    /// <summary>
    /// Adds the columns that a row leaves out before its first and after its last cell. Their width counts like that of a cell,
    /// and as nothing when the row names none, but only where a cell of another row gives the same column a width.
    /// </summary>
    private static void AddNativeSkippedColumnWidths(WordTable table, TableLayout layout,
        List<PdfCore.PdfAutomaticColumnFit.CellWidth> cells, bool[] authored) {
        IReadOnlyList<WordTableRow>? rows = null;
        for (int row = 0; row < layout.Rows.Count; row++) {
            int before = GetNativeTableRowStartColumn(layout, row), after = GetNativeTableRowTrailingColumnCount(layout, row);
            if (before == 0 && after == 0) continue;
            rows ??= GetNativeVisibleTableRows(table);
            OfficeXmlNode properties = rows[row].Node().WChild("trPr");
            Add(row, 0, before, properties.WChild("wBefore"));
            Add(row, GetNativeTableRowEndColumn(layout, row), after, properties.WChild("wAfter"));
        }

        void Add(int row, int column, int span, OfficeXmlNode width) {
            if (span <= 0 || column >= authored.Length || !authored[column]) return;
            double? fraction = WordTableWidthNative.ResolveType(width) == "pct" ? GetNativeTablePreferredWidthPercent(width) : null;
            cells.Add(new PdfCore.PdfAutomaticColumnFit.CellWidth(row, column, span,
                fraction.HasValue ? null : GetNativeTablePreferredWidth(width, null) ?? 0D, fraction, KeepsPoints: false, IsSkipped: true));
        }
    }
}
