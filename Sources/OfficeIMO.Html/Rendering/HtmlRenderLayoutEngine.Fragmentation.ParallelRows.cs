using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly HashSet<IElement> _rowsWithLostFragmentation = new();
    private readonly HashSet<IElement> _rowsIgnoringBreaks = new();

    /// <summary>
    /// Remembers whether the last layout of a grid or flex row left out a forced break, or a table header or footer
    /// that has to repeat on later pages, and stacking the children of body would keep it. Below body that only
    /// frees a single row from its stretched height, so that its tables can repeat their groups.
    /// </summary>
    private void RecordRowFragmentation(IElement element, bool ignoredBreak, bool repeatsEveryTable, bool projectsTables,
        int rowCount, double height) {
        bool body = ReferenceEquals(element, _document.Body ?? _document.DocumentElement);
        bool lost = body && ignoredBreak || (body || rowCount == 1)
            && !(projectsTables ? HasConstantPageWidth() : repeatsEveryTable)
            && height > ResolvePageBodyContentHeight(1, _pageRules.ResolveGeometry(1, null, _options)) + 0.0001D;
        if (lost) _rowsWithLostFragmentation.Add(element); else _rowsWithLostFragmentation.Remove(element);
        if (ignoredBreak && _suppressedPageBoundaryDepth == 0) _rowsIgnoringBreaks.Add(element); else _rowsIgnoringBreaks.Remove(element);
    }

    /// <summary>Whether the first page and the left and right pages after it have the same size and margins.</summary>
    private bool HasConstantPageGeometry() =>
        SamePageGeometry(_pageRules.ResolveGeometry(1, null, _options), _pageRules.ResolveGeometry(2, null, _options))
        && SamePageGeometry(_pageRules.ResolveGeometry(2, null, _options), _pageRules.ResolveGeometry(3, null, _options));

    /// <summary>Whether the first page and the left and right pages after it have the same width.</summary>
    private bool HasConstantPageWidth() =>
        SameParallelPages(_pageRules.ResolveGeometry(1, null, _options), _pageRules.ResolveGeometry(2, null, _options))
        && SameParallelPages(_pageRules.ResolveGeometry(2, null, _options), _pageRules.ResolveGeometry(3, null, _options));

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
        // A break concerns only the items in its own rows.
        var rowItems = new List<int>[rows.Count];
        for (int row = 0; row < rowItems.Length; row++) rowItems[row] = new List<int>();
        for (int index = 0; index < items.Count; index++) {
            for (int row = items[index].FirstRow; row < items[index].EndRow; row++) rowItems[row].Add(index);
        }
        var before = new HtmlPageBreakTarget[rows.Count + 1];
        var after = new HtmlPageBreakTarget[rows.Count + 1];
        var interior = new SortedDictionary<double, (HtmlRenderFlowBlock? Owner, List<HtmlRenderForcedBreak> Breaks)>();
        foreach (var item in items) {
            Request(before, item.FirstRow, item.Block.BreakBefore);
            Request(after, item.EndRow, item.Block.BreakAfter);
            foreach (HtmlRenderForcedBreak cut in item.Block.ForcedBreaks) {
                CheckCancellation();
                ChargeLayoutOperation("parallel forced break propagation");
                if (cut.Edge == HtmlRenderBreakEdge.Leading) Request(before, item.FirstRow, cut.Target);
                else if (cut.Edge == HtmlRenderBreakEdge.Trailing) Request(after, item.EndRow, cut.Target);
                else if (cut.Target == HtmlPageBreakTarget.Column && isSafeBreak?.Invoke(item.Y + cut.Offset) == true
                    || ItemsBetween(item.FirstRow, item.EndRow).All(other => ReferenceEquals(other.Block, item.Block) || EndsBefore(other, item.Y + cut.Offset))) {
                    AddInterior(item.Y + cut.Offset, item.Block, cut);
                } else ignored |= ApplicableForcedFlowBreak(cut.Target) != HtmlPageBreakTarget.None;
            }
        }
        // The page side that the lower row asks for wins over the one after the upper row.
        HtmlPageBreakTarget[] boundaries = after.Zip(before, Combine).ToArray();
        for (int row = 1; row < rows.Count; row++) {
            if (boundaries[row] == HtmlPageBreakTarget.None) continue;
            if (ItemsBetween(row, row + 1).Any(item => item.FirstRow < row && !EndsBefore(item, rows[row].Start))) {
                ignored = true;
                continue;
            }
            // An item that spans both rows can still have content in the gap.
            double gapStart = ItemsBetween(row, row + 1).Where(item => item.FirstRow < row).Select(ContentBottom)
                .Append(rows[row - 1].End).Max();
            AddInterior(rows[row].Start, null, new HtmlRenderForcedBreak(rows[row].Start, boundaries[row],
                gapBefore: Math.Max(0D, rows[row].Start - gapStart)));
        }
        var result = new List<HtmlRenderForcedBreak>();
        if (boundaries[0] != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(rows[0].Start, boundaries[0], edge: HtmlRenderBreakEdge.Leading));
        result.AddRange(interior.SelectMany(item => item.Value.Breaks));
        if (boundaries[rows.Count] != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(rows[rows.Count - 1].End, boundaries[rows.Count],
                edge: HtmlRenderBreakEdge.Trailing, isAfter: true));
        return result;

        IEnumerable<(HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)> ItemsBetween(int firstRow, int endRow) {
            for (int row = firstRow; row < endRow; row++) {
                foreach (int index in rowItems[row]) {
                    // An item that spans several of the rows is listed in each of them.
                    if (row > firstRow && items[index].FirstRow < row) continue;
                    ChargeLayoutOperation("parallel forced break propagation");
                    yield return items[index];
                }
            }
        }

        static bool EndsBefore((HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow) item, double offset) =>
            ContentBottom(item) <= offset + 0.0001D;

        static double ContentBottom((HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow) item) =>
            item.Y + LastAtomicParallelVisualBottom(item.Block.Visuals);

        void Request(HtmlPageBreakTarget[] requests, int row, HtmlPageBreakTarget target) => requests[row] = Combine(requests[row], target);

        // An empty block with a break on both sides has two breaks at one offset. Items beside each other share theirs.
        void AddInterior(double offset, HtmlRenderFlowBlock? owner, HtmlRenderForcedBreak cut) {
            HtmlPageBreakTarget target = ApplicableForcedFlowBreak(cut.Target);
            if (target == HtmlPageBreakTarget.None) return;
            var added = new HtmlRenderForcedBreak(offset, target, cut.PageName, cut.ChangesPageName, cut.Boundary, isAfter: cut.IsAfter, gapBefore: cut.GapBefore);
            if (!interior.TryGetValue(offset, out var known)) {
                interior[offset] = (owner, new List<HtmlRenderForcedBreak> { added });
            } else if (owner != null && ReferenceEquals(known.Owner, owner)) {
                known.Breaks.Add(added);
            } else {
                HtmlRenderForcedBreak first = known.Breaks[0];
                HtmlRenderForcedBreak named = first.ChangesPageName ? first : added;
                known.Breaks[0] = new HtmlRenderForcedBreak(offset, Combine(first.Target, target), named.PageName, named.ChangesPageName,
                    first.Boundary, isAfter: first.IsAfter, gapBefore: Math.Min(first.GapBefore, added.GapBefore));
            }
        }

        HtmlPageBreakTarget Combine(HtmlPageBreakTarget earlier, HtmlPageBreakTarget later) {
            later = ApplicableForcedFlowBreak(later);
            return IsForcedPageBreak(later) ? CombineForcedPageTargets(earlier, later)
                : earlier == HtmlPageBreakTarget.None ? later : earlier;
        }
    }

    /// <summary>The rows of a region that stay together, by their distance below the top of its content.</summary>
    private IReadOnlyList<HtmlRenderAvoidBreakRange> ParallelRowKeeps(
        ((HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)[] Items, (double Start, double End)[] Rows) rows) =>
        _options.Mode == HtmlRenderMode.Paged ? ResolveParallelRowKeepRanges(rows.Items, rows.Rows, Array.Empty<HtmlRenderForcedBreak>())
            : Array.Empty<HtmlRenderAvoidBreakRange>();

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
        double[] forcedOffsets = forcedBreaks.Select(item => item.Offset).OrderBy(offset => offset).ToArray();
        ILookup<int, (HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)>? rowStarts = null;
        for (int row = 1; row < rows.Count; row++) {
            if (scopes[row] == HtmlFragmentationScope.None) continue;
            int forced = UpperBound(forcedOffsets, rows[row].Start + 0.0001D) - 1;
            if (forced >= 0 && forcedOffsets[forced] >= rows[row].Start - 0.0001D) continue;
            rowStarts ??= items.ToLookup(item => item.FirstRow);
            double end = rowStarts[row]
                .Select(item => item.Y + FirstKeptContentExtent(item.Block)).DefaultIfEmpty(rows[row].Start).Max();
            if (end > rows[row - 1].Start + 0.0001D)
                ranges.Add(new HtmlRenderAvoidBreakRange(rows[row - 1].Start, end, Scope: scopes[row]));
        }
        return ranges;
    }
}
