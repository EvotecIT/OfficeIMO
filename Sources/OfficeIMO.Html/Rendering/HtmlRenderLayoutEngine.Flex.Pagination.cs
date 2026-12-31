using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Record the space before a wrapped row separately from its content entry.
    // The paginator can discard an authored gap when the previous row ends a page.
    private static IEnumerable<HtmlInlineBreakProgress> ResolveWrappedFlexGapProgress(
        IReadOnlyList<FlexLine> lines, HtmlRenderBoxStyle style, double contentY, double rowGap) {
        if (style.FlexWrap != "wrap" || rowGap <= 0.0001D) yield break;
        for (int index = 1; index < lines.Count; index++) {
            FlexLine line = lines[index];
            double previousEnd = lines[index - 1].CrossOffset + lines[index - 1].CrossSize;
            // Distributed align-content space is not the authored row gap.
            if (Math.Abs(line.CrossOffset - previousEnd - rowGap) > 0.0001D
                || line.Items.Count == 0 || line.Items[0].Element == null) continue;
            yield return new HtmlInlineBreakProgress(contentY + previousEnd, 0,
                pageStartDiscardableMargin: rowGap, isFlexGap: true);
        }
    }

    // A single column has one vertical flow. Wrapped/reversed columns must not
    // lend one item's discardable gap to an independently positioned neighbor.
    private static IEnumerable<HtmlInlineBreakProgress> ResolveColumnFlexGapProgress(
        IReadOnlyList<FlexLine> lines, double contentY, double rowGap) {
        if (lines.Count != 1 || rowGap <= 0.0001D) yield break;
        IReadOnlyList<FlexItem> items = lines[0].Items;
        for (int index = 1; index < items.Count; index++) {
            FlexItem item = items[index];
            double previousEnd = items[index - 1].MainOffset + items[index - 1].Block!.Height;
            if (Math.Abs(item.MainOffset - previousEnd - rowGap) > 0.0001D) continue;
            yield return new HtmlInlineBreakProgress(contentY + previousEnd, 0,
                pageStartDiscardableMargin: rowGap, isFlexGap: true);
        }
    }

    // A normal single column has one vertical flow. Carry spacing and actual
    // line-end progress with no owner/resume target: this does not implement column
    // continuation reflow or borrow margins from wrapped/reversed neighbors.
    private static IEnumerable<HtmlInlineBreakProgress> ResolveColumnFlexBreakProgress(
        IReadOnlyList<FlexLine> lines, HtmlRenderBoxStyle style, double contentY) {
        if (lines.Count != 1 || style.FlexDirection != "column") yield break;
        foreach (FlexItem item in lines[0].Items) {
            HtmlRenderFlowBlock child = item.Block!;
            double childStart = contentY + item.MainOffset;
            double top = child.HasCollapsibleMargins
                ? Math.Max(0D, child.CollapsibleMarginTop - child.LeadingFlowAdjustment) : 0D;
            if (top > 0.0001D) {
                yield return new HtmlInlineBreakProgress(childStart, 0,
                    isBlockEntry: true, pageStartDiscardableMargin: top);
            }
            if (child.HasCollapsibleMargins && child.CollapsibleMarginBottom > 0.0001D
                && child.Height > child.CollapsibleMarginBottom + 0.0001D) {
                yield return new HtmlInlineBreakProgress(childStart + child.Height - child.CollapsibleMarginBottom, 0,
                    pageStartDiscardableMargin: child.CollapsibleMarginBottom, isBlockExit: true);
            }
            foreach (HtmlInlineBreakProgress progress in child.InlineBreakProgress) {
                if (progress.LogicalCharacters > 0 && progress.Offset > 0.0001D) {
                    // Keep-with-next needs the first substantive line end,
                    // rather than a column child's entry before its margin.
                    yield return new HtmlInlineBreakProgress(childStart + progress.Offset, progress.LogicalCharacters);
                }
                if (!(progress.IsBlockEntry || progress.IsBlockExit)
                    || progress.PageStartDiscardableMargin <= 0.0001D) continue;
                yield return new HtmlInlineBreakProgress(childStart + progress.Offset, 0,
                    isBlockEntry: progress.IsBlockEntry,
                    pageStartDiscardableMargin: progress.PageStartDiscardableMargin,
                    isBlockExit: progress.IsBlockExit);
            }
        }
    }

    private IReadOnlyList<HtmlRenderAvoidBreakRange> ResolveColumnFlexAvoidBreakRanges(
        IReadOnlyList<FlexLine> lines, HtmlRenderBoxStyle style, double contentY) {
        if (lines.Count != 1 || style.FlexDirection != "column") return Array.Empty<HtmlRenderAvoidBreakRange>();
        IReadOnlyList<FlexItem> items = lines[0].Items;
        HtmlRenderFlowBlock[] children = items.Select(item => item.Block!).ToArray();
        var ranges = new List<HtmlRenderAvoidBreakRange>();
        for (int index = 0; index < items.Count; index++) {
            double start = contentY + items[index].MainOffset;
            HtmlRenderFlowBlock child = children[index];
            if (child.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                ranges.Add(new HtmlRenderAvoidBreakRange(start, start + child.Height, Scope: child.AvoidBreakInsideScope));
            ranges.AddRange(child.AvoidBreakRanges.Select(range => range.Translate(start)));
            AppendKeepWithNextRange(children, index, start, ranges,
                index > 0 ? contentY + items[index - 1].MainOffset : null);
        }
        return ranges;
    }

    // Margin truncation must observe the same direct and descendant forced
    // boundaries as a block flow. Parallel/reversed columns retain their
    // existing contract rather than borrowing a single flow's page changes.
    private IReadOnlyList<HtmlRenderForcedBreak> ResolveColumnFlexForcedBreaks(
        IReadOnlyList<FlexLine> lines, HtmlRenderBoxStyle style, double contentY) {
        if (lines.Count != 1 || style.FlexDirection != "column") return Array.Empty<HtmlRenderForcedBreak>();
        IReadOnlyList<FlexItem> items = lines[0].Items;
        HtmlRenderFlowBlock[] children = items.Select(item => item.Block!).ToArray();
        object[] boundaries = CreateFlowBoundaries(children);
        var result = new List<HtmlRenderForcedBreak>();
        string? childPageName = children.FirstOrDefault()?.PageName;
        for (int index = 0; index < items.Count; index++) {
            HtmlRenderFlowBlock child = children[index];
            double start = contentY + items[index].MainOffset;
            if (!string.Equals(childPageName, child.PageName, StringComparison.Ordinal)) {
                result.Add(new HtmlRenderForcedBreak(start, HtmlPageBreakTarget.Page, child.PageName,
                    changesPageName: true, boundary: boundaries[index]));
            }
            childPageName = child.PageName;
            AppendChildForcedBreaks(children, index, start, result, boundaries, afterAdvance: child.Height);
        }
        return result;
    }

    private static ((HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)[] Items, (double Start, double End)[] Rows)
        ResolveFlexLineRows(IReadOnlyList<FlexLine> lines, double contentY) {
        // The resolver may fall back to normal order for overflowing rows.
        // Use the resulting geometry, including the gap before the lower row.
        FlexLine[] rows = lines.OrderBy(line => line.CrossOffset).ToArray();
        return (rows.SelectMany((line, row) => line.Items.Select(item =>
                (item.Block!, contentY + line.CrossOffset + item.CrossOffset, row, row + 1))).ToArray(),
            rows.Select(line => (contentY + line.CrossOffset, contentY + line.CrossOffset + line.CrossSize)).ToArray());
    }
}
