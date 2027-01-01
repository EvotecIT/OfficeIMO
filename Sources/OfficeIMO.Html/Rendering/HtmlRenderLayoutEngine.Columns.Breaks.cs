namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Balancing plans the same children again for each height it tries.
    private ColumnFlowBreaks? _columnFlowBreaks;

    private ColumnFlowBreaks ResolveColumnFlowBreaks(IReadOnlyList<HtmlRenderFlowBlock> children) {
        if (_columnFlowBreaks == null || !ReferenceEquals(_columnFlowBreaks.Children, children))
            _columnFlowBreaks = BuildColumnFlowBreaks(children);
        return _columnFlowBreaks;
    }

    /// <summary>
    /// Collects fragmentation facts in one source coordinate system, while the
    /// plan continues to reference the original child blocks for painting and
    /// reservation anchors. Sibling keeps can therefore move a final line rather
    /// than carrying an entire preceding paragraph into the next column.
    /// </summary>
    private ColumnFlowBreaks BuildColumnFlowBreaks(IReadOnlyList<HtmlRenderFlowBlock> children) {
        var offsets = new SortedSet<double>();
        var keeps = new List<HtmlRenderAvoidBreakRange>();
        var lines = new List<HtmlRenderLineBreakGroup>();
        var safe = new List<HtmlRenderBreakRange>();
        var forced = new List<HtmlRenderForcedBreak>();
        var progress = new List<HtmlInlineBreakProgress>();
        object[] boundaries = CreateFlowBoundaries(children);
        var boundaryPositions = boundaries.Select((boundary, index) => (boundary, index))
            .ToDictionary(item => item.boundary, item => item.index);
        var contributors = new List<(int Index, HtmlRenderForcedBreak Break)>();
        double height = 0D;
        for (int index = 0; index < children.Count; index++) {
            CheckCancellation();
            ChargeLayoutOperation("column source break facts");
            HtmlRenderFlowBlock child = children[index];
            AppendKeepWithNextRange(children, index, height, keeps);
            if (child.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                keeps.Add(new HtmlRenderAvoidBreakRange(height, height + child.Height, Scope: child.AvoidBreakInsideScope));
            foreach (double offset in child.BreakOffsets) {
                ChargeLayoutOperation("column source break offset");
                if (offset > 0.0001D && offset <= child.Height + 0.0001D) offsets.Add(height + offset);
            }
            keeps.AddRange(child.AvoidBreakRanges.Select(range => range.Translate(height)));
            lines.AddRange(child.LineBreakGroups.Select(group => group.Translate(height)));
            foreach (HtmlInlineBreakProgress item in child.InlineBreakProgress) {
                ChargeLayoutOperation("column source progress facts");
                progress.Add(new HtmlInlineBreakProgress(height + item.Offset, item.LogicalCharacters, item.OwnerElement,
                    item.IsBlockEntry, item.PageStartDiscardableMargin, item.IsBlockExit, item.IsFlexGap));
            }
            if (child.HasCollapsibleMargins && child.CollapsibleMarginBottom > 0.0001D
                && child.Height > child.CollapsibleMarginBottom + 0.0001D && child.OwnerElement != null) {
                progress.Add(new HtmlInlineBreakProgress(height + child.Height - child.CollapsibleMarginBottom,
                    0, child.OwnerElement, pageStartDiscardableMargin: child.CollapsibleMarginBottom, isBlockExit: true));
            }
            safe.AddRange(child.SafeBreakRanges.Select(range => range.Translate(height)));
            int forcedStart = forced.Count;
            AppendChildForcedBreaks(children, index, height, forced, boundaries);
            for (int next = forcedStart; next < forced.Count; next++) contributors.Add((index, forced[next]));
            height += child.Height;
            offsets.Add(height);
        }
        HtmlRenderAvoidBreakRange[] columnKeeps = MergeColumnKeeps(keeps, HtmlFragmentationScope.Column);
        HtmlRenderAvoidBreakRange[] pageKeeps = MergeColumnKeeps(keeps, HtmlFragmentationScope.Page);
        var metrics = new HtmlRenderFlowBlock(0D, height, Array.Empty<HtmlRenderVisual>(),
            HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, false, "column source breaks", offsets,
            lineBreakGroups: lines, inlineBreakProgress: progress, avoidBreakRanges: columnKeeps.Concat(keeps
                .Where(range => (range.Scope & HtmlFragmentationScope.Page) != 0)
                .Select(range => range with { Scope = HtmlFragmentationScope.Page })), safeBreakRanges: safe);
        var events = new List<ColumnForcedBoundary>();
        var byBoundary = new Dictionary<object, ColumnForcedBoundary>();
        foreach ((int childIndex, HtmlRenderForcedBreak item) in contributors) {
            CheckCancellation();
            ChargeLayoutOperation("column authored break boundary");
            // Values at the column owner's first/last edge do not create an
            // extra column. A real empty sibling boundary remains Interior.
            if (item.Edge != HtmlRenderBreakEdge.Interior) continue;
            if (!byBoundary.TryGetValue(item.Boundary, out ColumnForcedBoundary? boundary)) {
                boundary = new ColumnForcedBoundary(item.Offset,
                    boundaryPositions.TryGetValue(item.Boundary, out int position) ? position : childIndex);
                byBoundary.Add(item.Boundary, boundary);
                events.Add(boundary);
            }
            if (item.Target == HtmlPageBreakTarget.Column) boundary.Column = true;
            else if (IsForcedPageBreak(item.Target)) boundary.Page = CombineForcedPageTargets(boundary.Page, item.Target);
        }
        DividedBoxes?[] cloned = children.Select(child => ResolveDividedBoxes(child) is { Clones: true } boxes ? boxes : null).ToArray();
        return new ColumnFlowBreaks(children, cloned, metrics, columnKeeps, pageKeeps, events.OrderBy(item => item.Offset).ThenBy(item => item.ChildIndex).ToArray(),
            PageBreakAt(HtmlRenderBreakEdge.Leading), PageBreakAt(HtmlRenderBreakEdge.Trailing));

        HtmlPageBreakTarget PageBreakAt(HtmlRenderBreakEdge edge) => forced.Where(item => item.Edge == edge)
            .Aggregate(HtmlPageBreakTarget.None, (target, item) => CombineForcedPageTargets(target, item.Target));
    }

    private double ResolveNaturalColumnRunHeight(IReadOnlyList<HtmlRenderFlowBlock> children) {
        ColumnFlowBreaks source = ResolveColumnFlowBreaks(children);
        double start = 0D, height = 0D;
        ColumnForcedBoundary? previous = null;
        foreach (ColumnForcedBoundary boundary in source.Forced) {
            if (!boundary.Column) continue;
            height = Math.Max(height, boundary.Offset - start + ResolveRepeatedTableHeight(source, previous, boundary));
            start = boundary.Offset;
            previous = boundary;
        }
        return Math.Max(height, source.Metrics.Height - start + ResolveRepeatedTableHeight(source, previous, null));
    }

    /// <summary>Overlapping keeps form one group; touching groups can still split.</summary>
    private HtmlRenderAvoidBreakRange[] MergeColumnKeeps(IEnumerable<HtmlRenderAvoidBreakRange> ranges, HtmlFragmentationScope scope) {
        var merged = new List<HtmlRenderAvoidBreakRange>();
        foreach (HtmlRenderAvoidBreakRange range in ranges.Where(range =>
                     (range.Scope & scope) != 0).OrderBy(range => range.Start)) {
            CheckCancellation();
            ChargeLayoutOperation("column keep union");
            if (merged.Count > 0 && range.Start < merged[merged.Count - 1].End - 0.0001D) {
                HtmlRenderAvoidBreakRange previous = merged[merged.Count - 1];
                merged[merged.Count - 1] = previous with {
                    End = Math.Max(previous.End, range.End), Soft = previous.Soft && range.Soft
                };
            } else merged.Add(range with { Scope = scope });
        }
        return merged.ToArray();
    }

    private static bool ColumnKeepRequiresBacktracking(IReadOnlyList<HtmlRenderAvoidBreakRange> ranges, double start, double childEnd,
        double limit, double freshHeight, bool freshColumn) {
        int low = 0, high = ranges.Count;
        while (low < high) {
            int middle = low + ((high - low) >> 1);
            if (ranges[middle].Start < childEnd - 0.0001D) low = middle + 1;
            else high = middle;
        }
        if (low == 0) return false;
        HtmlRenderAvoidBreakRange range = ranges[low - 1];
        return start <= range.Start + 0.0001D && range.End > limit + 0.0001D
            && (range.End - range.Start <= freshHeight + 0.0001D || !freshColumn || range.Start > start + 0.0001D);
    }

    private sealed class ColumnFlowBreaks {
        internal ColumnFlowBreaks(IReadOnlyList<HtmlRenderFlowBlock> children, IReadOnlyList<DividedBoxes?> clonedBoxes, HtmlRenderFlowBlock metrics, IReadOnlyList<HtmlRenderAvoidBreakRange> columnKeeps,
            IReadOnlyList<HtmlRenderAvoidBreakRange> pageKeeps,
            IReadOnlyList<ColumnForcedBoundary> forced, HtmlPageBreakTarget pageBreakBefore, HtmlPageBreakTarget pageBreakAfter) {
            Children = children;
            ClonedBoxes = clonedBoxes;
            PageBreakBefore = pageBreakBefore;
            PageBreakAfter = pageBreakAfter;
            Metrics = metrics;
            ColumnKeeps = columnKeeps;
            PageKeeps = pageKeeps;
            Forced = forced;
        }
        internal IReadOnlyList<HtmlRenderFlowBlock> Children { get; }
        internal IReadOnlyList<HtmlRenderAvoidBreakRange> PageKeeps { get; }
        /// <summary>The boxes of each child that repeat their edges in every column.</summary>
        internal IReadOnlyList<DividedBoxes?> ClonedBoxes { get; }
        /// <summary>Whether a page break stands between two boxes of the content.</summary>
        internal bool HasPageBreaks => Forced.Any(boundary => boundary.Page != HtmlPageBreakTarget.None);
        /// <summary>A page break before the first or after the last box belongs to the columns as a whole.</summary>
        internal HtmlPageBreakTarget PageBreakBefore { get; }
        internal HtmlPageBreakTarget PageBreakAfter { get; }
        internal HtmlRenderFlowBlock Metrics { get; }

        private double[]? _childEnds;
        /// <summary>The child that holds the content below an offset, or -1 at the end of the content.</summary>
        internal int ChildAt(double offset, out double local) {
            if (_childEnds == null) {
                _childEnds = new double[Children.Count];
                double end = 0D;
                for (int child = 0; child < Children.Count; child++) _childEnds[child] = end += Children[child].Height;
            }
            int low = 0, high = Children.Count;
            while (low < high) {
                int middle = low + (high - low) / 2;
                if (offset < _childEnds[middle] - 0.0001D) high = middle;
                else low = middle + 1;
            }
            local = low < Children.Count ? offset - _childEnds[low] + Children[low].Height : 0D;
            return low < Children.Count ? low : -1;
        }

        private HtmlRenderFlowBlock?[]? _repeatedTables;
        /// <summary>A child whose tables repeat their header or footer, with the groups that can be repeated.</summary>
        internal HtmlRenderFlowBlock? RepeatedTables(int index, Func<HtmlRenderFlowBlock, HtmlRenderFlowBlock> qualify) {
            HtmlRenderFlowBlock child = Children[index];
            if (child.ContinuationGroups.Count == 0 && child.TrailingGroups.Count == 0) return null;
            return (_repeatedTables ??= new HtmlRenderFlowBlock?[Children.Count])[index] ??= qualify(child);
        }
        internal IReadOnlyList<HtmlRenderAvoidBreakRange> ColumnKeeps { get; }
        internal IReadOnlyList<ColumnForcedBoundary> Forced { get; }
    }

    private sealed class ColumnForcedBoundary {
        internal ColumnForcedBoundary(double offset, int childIndex) { Offset = offset; ChildIndex = childIndex; }
        internal int ChildIndex { get; }
        internal double Offset { get; }
        internal bool Column { get; set; }
        internal HtmlPageBreakTarget Page { get; set; }
    }
}
