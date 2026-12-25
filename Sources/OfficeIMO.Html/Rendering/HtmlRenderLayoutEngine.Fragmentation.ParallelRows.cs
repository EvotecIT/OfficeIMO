using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HashSet<IElement> _rowsWithLostFragmentation = new();
    private readonly HashSet<IElement> _rowsIgnoringBreaks = new();

    /// <summary>
    /// Remembers whether the last layout of a grid or flex row left out a forced break, or a table header or footer
    /// that has to repeat on later pages.
    /// </summary>
    private void RecordRowFragmentation(IElement element, bool ignoredBreak, bool repeatsEveryTable, double height) {
        bool lost = ignoredBreak || !repeatsEveryTable
            && height > ResolvePageBodyContentHeight(1, _pageRules.ResolveGeometry(1, null, _options)) + 0.0001D;
        if (lost) _rowsWithLostFragmentation.Add(element); else _rowsWithLostFragmentation.Remove(element);
        if (ignoredBreak && _suppressedPageBoundaryDepth == 0) _rowsIgnoringBreaks.Add(element); else _rowsIgnoringBreaks.Remove(element);
    }

    /// <summary>
    /// Resolves the breaks of grid items and row flex items. A break before or after an item moves the
    /// whole row, once for all its items. A break inside an item applies when the items beside it have ended.
    /// </summary>
    private IReadOnlyList<HtmlRenderForcedBreak> ResolveParallelForcedBreaks(
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)> items,
        IReadOnlyList<(double Start, double End)> rows, out bool ignored, Func<double, bool>? isSafeBreak = null) {
        ignored = false;
        if (rows.Count == 0 || !items.Any(item => item.Block.BreakBefore != HtmlPageBreakTarget.None
            || item.Block.BreakAfter != HtmlPageBreakTarget.None || item.Block.ForcedBreaks.Count > 0))
            return Array.Empty<HtmlRenderForcedBreak>();
        var boundaries = new HtmlPageBreakTarget[rows.Count + 1];
        var interior = new SortedDictionary<double, (HtmlRenderFlowBlock? Owner, List<HtmlRenderForcedBreak> Breaks)>();
        foreach (var item in items) {
            Request(item.FirstRow, item.Block.BreakBefore);
            Request(item.EndRow, item.Block.BreakAfter);
            foreach (HtmlRenderForcedBreak cut in item.Block.ForcedBreaks) {
                CheckCancellation();
                ChargeLayoutOperation("parallel forced break propagation");
                if (cut.Edge == HtmlRenderBreakEdge.Leading) Request(item.FirstRow, cut.Target);
                else if (cut.Edge == HtmlRenderBreakEdge.Trailing) Request(item.EndRow, cut.Target);
                else if (cut.Target == HtmlPageBreakTarget.Column && isSafeBreak?.Invoke(item.Y + cut.Offset) == true || items.All(other => ReferenceEquals(other.Block, item.Block)
                    || other.EndRow <= item.FirstRow || other.FirstRow >= item.EndRow || EndsBefore(other, item.Y + cut.Offset))) {
                    AddInterior(item.Y + cut.Offset, item.Block, cut);
                } else ignored |= ApplicableForcedFlowBreak(cut.Target) != HtmlPageBreakTarget.None;
            }
        }
        for (int row = 1; row < rows.Count; row++) {
            if (boundaries[row] == HtmlPageBreakTarget.None) continue;
            if (items.Any(item => item.FirstRow < row && item.EndRow > row && !EndsBefore(item, rows[row].Start))) {
                ignored = true;
                continue;
            }
            AddInterior(rows[row].Start, null, new HtmlRenderForcedBreak(rows[row].Start, boundaries[row]));
        }
        var result = new List<HtmlRenderForcedBreak>();
        if (boundaries[0] != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(rows[0].Start, boundaries[0], edge: HtmlRenderBreakEdge.Leading));
        result.AddRange(interior.SelectMany(item => item.Value.Breaks));
        if (boundaries[rows.Count] != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(rows[rows.Count - 1].End, boundaries[rows.Count],
                edge: HtmlRenderBreakEdge.Trailing, isAfter: true));
        return result;

        static bool EndsBefore((HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow) item, double offset) =>
            item.Y + LastAtomicParallelVisualBottom(item.Block.Visuals) <= offset + 0.0001D;

        void Request(int row, HtmlPageBreakTarget target) => boundaries[row] = Combine(boundaries[row], target);

        // An empty block with a break on both sides has two breaks at one offset. Items beside each other share theirs.
        void AddInterior(double offset, HtmlRenderFlowBlock? owner, HtmlRenderForcedBreak cut) {
            HtmlPageBreakTarget target = ApplicableForcedFlowBreak(cut.Target);
            if (target == HtmlPageBreakTarget.None) return;
            var added = new HtmlRenderForcedBreak(offset, target, boundary: cut.Boundary, isAfter: cut.IsAfter);
            if (!interior.TryGetValue(offset, out var known)) {
                interior[offset] = (owner, new List<HtmlRenderForcedBreak> { added });
            } else if (owner != null && ReferenceEquals(known.Owner, owner)) {
                known.Breaks.Add(added);
            } else {
                HtmlRenderForcedBreak first = known.Breaks[0];
                known.Breaks[0] = new HtmlRenderForcedBreak(offset, Combine(first.Target, target), boundary: first.Boundary, isAfter: first.IsAfter);
            }
        }

        HtmlPageBreakTarget Combine(HtmlPageBreakTarget earlier, HtmlPageBreakTarget later) {
            later = ApplicableForcedFlowBreak(later);
            return IsForcedPageBreak(later) ? CombineForcedPageTargets(earlier, later)
                : earlier == HtmlPageBreakTarget.None ? later : earlier;
        }
    }

    /// <summary>
    /// Keeps a grid or flex row with the row after it where an item avoids the break between them, for example a
    /// heading that stays with the first lines of its text.
    /// </summary>
    private IReadOnlyList<HtmlRenderAvoidBreakRange> ResolveParallelRowKeepRanges(
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)> items,
        IReadOnlyList<(double Start, double End)> rows, IReadOnlyList<HtmlRenderForcedBreak> forcedBreaks) {
        var ranges = new List<HtmlRenderAvoidBreakRange>();
        if (rows.Count < 2) return ranges;
        var scopes = new HtmlFragmentationScope[rows.Count + 1];
        foreach (var item in items) {
            CheckCancellation();
            if (item.Block.OwnerElement == null
                || !_layoutStyles.TryGetValue(item.Block.OwnerElement, out HtmlRenderBoxStyle? style)) continue;
            scopes[item.FirstRow] |= style.AvoidBreakBeforeScope;
            scopes[item.EndRow] |= style.AvoidBreakAfterScope;
        }
        for (int row = 1; row < rows.Count; row++) {
            if (scopes[row] == HtmlFragmentationScope.None
                || forcedBreaks.Any(item => Math.Abs(item.Offset - rows[row].Start) <= 0.0001D)) continue;
            double end = items.Where(item => item.FirstRow == row)
                .Select(item => item.Y + FirstKeptContentExtent(item.Block)).DefaultIfEmpty(rows[row].Start).Max();
            if (end > rows[row - 1].Start + 0.0001D)
                ranges.Add(new HtmlRenderAvoidBreakRange(rows[row - 1].Start, end, Scope: scopes[row]));
        }
        return ranges;
    }
}
