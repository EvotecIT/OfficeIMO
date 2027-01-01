using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>Word lays nothing out further than 22 inches, its widest page, from the start of the text.</summary>
    private const double NativeWidestTableExtent = 22D * 72D;

    /// <summary>
    /// Shrinks the columns of a fixed table whose cells ask for more than the table's own width. Word keeps the cell
    /// margins and a point of text, and takes the same share of what every column has beyond that.
    /// </summary>
    private static void ShrinkNativeFixedColumns(PdfCore.PdfTableStyle style) {
        if (style.AutoFitColumns || style.MaxWidth is not { } authored || style.ColumnWidths is not { Count: > 0 } widths ||
            widths.Any(width => !width.HasValue)) return;
        double available = authored.ToPoints() - (widths.Count - 1) * style.CellSpacing.ToPoints();
        double total = widths.Sum(width => width!.Value.ToPoints());
        double[] minimums = GetNativeFixedColumnMinimums(style, widths);
        if (total <= available + .01D ||
            ShrinkNativeColumnsToMinimums(widths.Select(width => width!.Value.ToPoints()).ToArray(), minimums, available) is not { } shrunk) return;
        style.ColumnWidths = shrunk.Select(width => (OfficeLength?)OfficeLength.Points(width)).ToList();
    }

    /// <summary>Takes the same share of what every column has beyond its minimum, or returns null when the minimums alone are too wide.</summary>
    private static double[]? ShrinkNativeColumnsToMinimums(double[] widths, double[] minimums, double available) {
        double[] kept = widths.Select((width, column) => Math.Min(width, minimums[column])).ToArray();
        double flexible = widths.Sum() - kept.Sum(), left = available - kept.Sum();
        return flexible <= 0D || left < -.01D ? null
            : widths.Select((width, column) => kept[column] + (width - kept[column]) * Math.Max(0D, left) / flexible).ToArray();
    }

    /// <summary>
    /// A fixed table that reaches further than Word can lay out keeps its columns in order up to that edge. The column
    /// that crosses it gets the room that is left, and the ones behind it shrink to their cell margins.
    /// </summary>
    private static void LimitNativeFixedTableExtent(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults) {
        if (style.AutoFitColumns || style.Position != null || style.ColumnWidths is not { Count: > 0 } widths ||
            widths.Any(width => !width.HasValue) ||
            MapNativeTableAlignment(ResolveNativeTableAlignment(table, defaults)) != global::OfficeIMO.OfficeAlignment.Left) return;
        double gaps = (widths.Count - 1) * style.CellSpacing.ToPoints();
        double limit = NativeWidestTableExtent - style.IndentStart.ToPoints() - style.HorizontalOffset.ToPoints() - gaps;
        double total = widths.Sum(width => width!.Value.ToPoints());
        double scale = style.MaxWidth is { } authored && total > 0D ? Math.Max(0D, authored.ToPoints() - gaps) / total : 1D;
        // What the cells need beyond their columns counts as well.
        double[] wanted = WidenNativeCellsToMinimums(layout, style, widths.Select(width => width!.Value.ToPoints() * scale).ToArray());
        if (limit <= 0D || wanted.Sum() <= limit + .01D) return;
        double[] minimums = WidenNativeCellsToMinimums(layout, style, GetNativeFixedColumnMinimums(style, widths));
        double reserved = minimums.Sum(), left = limit;
        var limited = new List<OfficeLength?>(widths.Count);
        for (int column = 0; column < widths.Count; column++) {
            reserved -= minimums[column];
            double width = Math.Max(minimums[column], Math.Min(wanted[column], left - reserved));
            limited.Add(OfficeLength.Points(width));
            left -= width;
        }
        style.ColumnWidths = limited;
        style.MaxWidth = OfficeLength.Points(limited.Sum(width => width!.Value.ToPoints()) + gaps);
    }

    /// <summary>
    /// The cell margins and a point of text for every column. One that only merged cells end at has no minimum of its own, but
    /// those cells keep their margins too. A column without a width is no edge of any cell and keeps nothing.
    /// </summary>
    private static double[] GetNativeFixedColumnMinimums(PdfCore.PdfTableStyle style, IReadOnlyList<OfficeLength?> widths) {
        double margins = Math.Max(style.EffectiveCellPaddingLeft + style.EffectiveCellPaddingRight, style.CellPaddings == null ? 0D :
            style.CellPaddings.Values.Select(padding => (padding.Left?.ToPoints() ?? style.EffectiveCellPaddingLeft) +
                (padding.Right?.ToPoints() ?? style.EffectiveCellPaddingRight)).DefaultIfEmpty().Max()) + NativeMinimumCellTextWidth;
        return Enumerable.Range(0, widths.Count).Select(column =>
            widths[column]!.Value.ToPoints() <= .001D ? 0D :
            style.ColumnMinWidths != null && column < style.ColumnMinWidths.Count && style.ColumnMinWidths[column] is { } minimum ? minimum.ToPoints() : margins).ToArray();
    }

    /// <summary>
    /// Leaves every cell of a fixed table its margins and a point of text. A merged cell that got less, since its columns shrank or
    /// have no width of their own, takes the rest at its last column. The minimums follow the columns that the table ends up with.
    /// </summary>
    private static void SettleNativeFixedCellWidths(TableLayout layout, PdfCore.PdfTableStyle style) {
        if (style.AutoFitColumns || style.ColumnWidths is not { Count: > 0 } authored || authored.Any(width => !width.HasValue)) return;
        double[] current = authored.Select(width => width!.Value.ToPoints()).ToArray(), widths = WidenNativeCellsToMinimums(layout, style, current);
        if (!widths.SequenceEqual(current)) {
            style.ColumnWidths = widths.Select(width => (OfficeLength?)OfficeLength.Points(width)).ToList();
            double total = widths.Sum() + (widths.Length - 1) * style.CellSpacing.ToPoints();
            if (style.MaxWidth is { } maximum && maximum.ToPoints() < total) style.MaxWidth = OfficeLength.Points(total);
        }
        if (style.ColumnMinWidths is { } minimums)
            style.ColumnMinWidths = minimums.Select((minimum, column) => minimum is { } length && column < widths.Length && length.ToPoints() > widths[column]
                ? OfficeLength.Points(widths[column]) : minimum).ToList();
    }

    /// <summary>The widths with every cell that has less than its margins and a point of text widened at its last column.</summary>
    private static double[] WidenNativeCellsToMinimums(TableLayout layout, PdfCore.PdfTableStyle style, double[] columns) {
        double[] widths = columns.ToArray();
        double gap = style.CellSpacing.ToPoints();
        foreach (var cell in EnumerateNativeTableCellPositions(layout).OrderBy(cell => cell.Column + cell.ColumnSpan)) {
            int end = Math.Min(widths.Length, cell.Column + cell.ColumnSpan);
            if (cell.Column < 0 || end <= cell.Column) continue;
            double missing = GetNativeTableCellHorizontalMargin(style, cell.Row, cell.Column, right: false) +
                GetNativeTableCellHorizontalMargin(style, cell.Row, cell.Column, right: true) + NativeMinimumCellTextWidth -
                Math.Max(0, end - cell.Column - 1) * gap;
            for (int column = cell.Column; column < end; column++) missing -= widths[column];
            if (missing <= .001D) continue;
            widths[end - 1] += missing;
        }
        return widths;
    }
}
