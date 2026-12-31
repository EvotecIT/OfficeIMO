namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Unlike a normal block, a table or cell's authored height is a minimum.
    private static double ResolveTableMinimumHeight(HtmlRenderBoxStyle style) =>
        Math.Max(style.VerticalInsets, Math.Max(style.MinHeight ?? 0D, style.ExplicitHeight ?? 0D)
            + (style.BorderBox ? 0D : style.VerticalInsets));

    private static double ResolveTableCellMinimumHeight(HtmlRenderBoxStyle style, HtmlInlineLayout inline) =>
        Math.Max(inline.Height + style.VerticalInsets,
            (style.ExplicitHeight ?? 0D) + (style.BorderBox ? 0D : style.VerticalInsets));

    /// <summary>Makes the rows of spanning cells high enough for the cell, the cells of fewer rows first.</summary>
    private static void ResolveSpanningRowHeights(IReadOnlyList<TableRowLayout> rows, double verticalSpacing) {
        var spans = new List<(int Row, TableCellLayout Cell)>();
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            foreach (TableCellLayout cell in rows[rowIndex].Cells) if (cell.RowSpan > 1) spans.Add((rowIndex, cell));
        }
        if (spans.Count == 0) return;
        var startsSpan = new HashSet<int>(spans.Select(span => span.Row));
        foreach ((int first, TableCellLayout cell) in spans.OrderBy(span => span.Cell.RowSpan)) {
            double deficit = cell.MinimumHeight - GetSpanningHeight(rows, first, cell.RowSpan, verticalSpacing);
            if (deficit <= 0.0001D) continue;
            var heights = new double[Math.Min(cell.RowSpan, rows.Count - first)];
            for (int index = 0; index < heights.Length; index++) heights[index] = rows[first + index].Height;
            if (Any(StartsSpan)) {
                // Rows in which another spanning cell begins take the height in equal parts.
                int count = heights.Where((_, index) => StartsSpan(index)).Count();
                for (int index = 0; index < heights.Length; index++) if (StartsSpan(index)) heights[index] += deficit / count;
            } else if (Any(IsAutomaticWithContent)) GrowTableTracks(heights, deficit, IsAutomaticWithContent);
            else if (Any(HasContent)) GrowTableTracks(heights, deficit, HasContent);
            else heights[heights.Length - 1] += deficit;
            for (int index = 0; index < heights.Length; index++) rows[first + index].Height = heights[index];

            bool Any(Func<int, bool> condition) => Enumerable.Range(0, heights.Length).Any(condition);
            bool StartsSpan(int index) => index > 0 && startsSpan.Contains(first + index);
            bool HasContent(int index) => heights[index] > 0D;
            bool IsAutomaticWithContent(int index) => HasContent(index) && !HasAuthoredRowHeight(rows[first + index]);
        }
    }

    private static void ResolveTableBaselines(IReadOnlyList<TableRowLayout> rows) {
        foreach (TableRowLayout row in rows) {
            double descent = 0D;
            foreach (TableCellLayout cell in row.Cells) {
                if (!IsBaselineTableCell(cell)) continue;
                double baseline = ResolveTableCellBaseline(cell);
                row.Baseline = Math.Max(row.Baseline, baseline);
                if (cell.RowSpan == 1) descent = Math.Max(descent, cell.MinimumHeight - baseline);
            }
            row.Height = Math.Max(row.Height, row.Baseline + descent);
        }
    }

    private static void ResolveTableCellContentOffsets(IReadOnlyList<TableRowLayout> rows, double spacing, double pageCapacity) {
        for (int rowIndex = 0; rowIndex < rows.Count; rowIndex++) {
            foreach (TableCellLayout cell in rows[rowIndex].Cells) {
                double height = GetSpanningHeight(rows, rowIndex, cell.RowSpan, spacing);
                double slack = Math.Max(0D, height - cell.Style.VerticalInsets - cell.Inline.Height);
                // Browsers start the content of a cell that pages divide at its top, so a centered label is on the first page.
                if (height > pageCapacity + 0.0001D && !cell.Inline.VerticalContentWidth.HasValue && !IsBaselineTableCell(cell)) slack = 0D;
                double offset = cell.Inline.VerticalContentWidth.HasValue ? ResolveVerticalCellLineOffset(cell.Style, slack)
                    : cell.Style.TableVerticalAlignment == "bottom" ? slack
                    : cell.Style.TableVerticalAlignment == "middle" ? slack / 2D
                    : IsBaselineTableCell(cell) ? Math.Max(0D, rows[rowIndex].Baseline - ResolveTableCellBaseline(cell)) : 0D;
                cell.ContentOffsetY = cell.Style.BorderTopWidth + cell.Style.PaddingTop + offset;
            }
        }
    }

    private static bool IsBaselineTableCell(TableCellLayout cell) => !cell.Inline.VerticalContentWidth.HasValue &&
        cell.Style.TableVerticalAlignment != "top" && cell.Style.TableVerticalAlignment != "middle" && cell.Style.TableVerticalAlignment != "bottom";

    private static double ResolveTableCellBaseline(TableCellLayout cell) =>
        cell.Style.BorderTopWidth + cell.Style.PaddingTop + (cell.ContentBaseline ?? cell.Inline.Height);

    private static double? FindTableContentBaseline(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            // Use the same positioned-text baseline as the shared drawing owner.
            if (visual is HtmlRenderText text) return text.Y + text.Font.Size;
            IReadOnlyList<HtmlRenderVisual>? children = GetGroupChildren(visual);
            if (children == null) continue;
            double? baseline = FindTableContentBaseline(children);
            if (baseline.HasValue) return baseline;
        }
        return null;
    }
}
