using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private static bool IsForcedPageBreak(HtmlPageBreakTarget target) =>
        target is HtmlPageBreakTarget.Page or HtmlPageBreakTarget.Left or HtmlPageBreakTarget.Right;

    private HtmlPageBreakTarget ApplicableForcedFlowBreak(HtmlPageBreakTarget target) =>
        target == HtmlPageBreakTarget.Column && _columnContentDepth == 0 ? HtmlPageBreakTarget.None : target;

    private static bool IsForcedBreakForScope(HtmlPageBreakTarget target, HtmlFragmentationScope scope) =>
        IsForcedPageBreak(target) || target == HtmlPageBreakTarget.Column && (scope & HtmlFragmentationScope.Column) != 0;

    /// <summary>
    /// Preserves authored sibling boundaries through normal-flow wrappers. Edge
    /// values propagate to the enclosing boundary, including through decorations;
    /// internal empty siblings retain distinct identities even at equal offsets.
    /// A flex caller supplies its allocated child extent instead of signed block advance.
    /// </summary>
    private void AppendChildForcedBreaks(IReadOnlyList<HtmlRenderFlowBlock> children, int index,
        double start, ICollection<HtmlRenderForcedBreak> result, object[] boundaries, double? afterAdvance = null) {
        HtmlRenderFlowBlock child = children[index];
        double advance = afterAdvance ?? child.NormalFlowAdvance;
        HtmlRenderBreakEdge before = index == 0 ? HtmlRenderBreakEdge.Leading : HtmlRenderBreakEdge.Interior;
        HtmlRenderBreakEdge after = index == children.Count - 1 ? HtmlRenderBreakEdge.Trailing : HtmlRenderBreakEdge.Interior;
        double beforeEntryGap = child.PagedSourceEntryGap;
        double afterEntryGap = index + 1 < children.Count ? children[index + 1].PagedSourceEntryGap : 0D;
        if (child.BreakBefore != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(start + beforeEntryGap, child.BreakBefore,
                boundary: boundaries[index], edge: before, projected: beforeEntryGap > 0.0001D));
        foreach (HtmlRenderForcedBreak item in child.ForcedBreaks) {
            CheckCancellation();
            ChargeLayoutOperation("forced flow boundary propagation");
            result.Add(item.Edge switch {
                HtmlRenderBreakEdge.Leading => BindEntry(item, start + beforeEntryGap, boundaries[index], before, beforeEntryGap),
                HtmlRenderBreakEdge.Trailing => BindEntry(item, start + advance + afterEntryGap,
                    boundaries[index + 1], after, afterEntryGap),
                _ => item.Translate(start)
            });
        }
        if (child.BreakAfter != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(start + advance + afterEntryGap, child.BreakAfter,
                boundary: boundaries[index + 1], edge: after, isAfter: true, projected: afterEntryGap > 0.0001D,
                advancesFollowingFlow: advance > 0.0001D || child.Visuals.Any(HasOrdinaryFragmentSource)));

        static HtmlRenderForcedBreak BindEntry(HtmlRenderForcedBreak item, double offset, object boundary,
            HtmlRenderBreakEdge edge, double entryGap) {
            HtmlRenderForcedBreak rebound = item.AtBoundary(offset, boundary, edge);
            return entryGap > 0.0001D && IsForcedPageBreak(item.Target) ? rebound.ProjectAt(offset) : rebound;
        }
    }

    /// <summary>
    /// Resolves the breaks of grid items and row flex items. A break before or after an item moves the
    /// whole row, once for all its items. A break inside an item applies when the items beside it have ended.
    /// </summary>
    private IReadOnlyList<HtmlRenderForcedBreak> ResolveParallelForcedBreaks(
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)> items,
        IReadOnlyList<(double Start, double End)> rows) {
        if (rows.Count == 0 || !items.Any(item => item.Block.BreakBefore != HtmlPageBreakTarget.None
            || item.Block.BreakAfter != HtmlPageBreakTarget.None || item.Block.ForcedBreaks.Count > 0))
            return Array.Empty<HtmlRenderForcedBreak>();
        var boundaries = new HtmlPageBreakTarget[rows.Count + 1];
        var interior = new SortedDictionary<double, HtmlPageBreakTarget>();
        foreach (var item in items) {
            Request(item.FirstRow, item.Block.BreakBefore);
            Request(item.EndRow, item.Block.BreakAfter);
            foreach (HtmlRenderForcedBreak cut in item.Block.ForcedBreaks) {
                CheckCancellation();
                ChargeLayoutOperation("parallel forced break propagation");
                if (cut.Edge == HtmlRenderBreakEdge.Leading) Request(item.FirstRow, cut.Target);
                else if (cut.Edge == HtmlRenderBreakEdge.Trailing) Request(item.EndRow, cut.Target);
                else if (items.All(other => ReferenceEquals(other.Block, item.Block)
                    || other.EndRow <= item.FirstRow || other.FirstRow >= item.EndRow || EndsBefore(other, item.Y + cut.Offset))) {
                    interior.TryGetValue(item.Y + cut.Offset, out HtmlPageBreakTarget earlier);
                    interior[item.Y + cut.Offset] = Combine(earlier, cut.Target);
                }
            }
        }
        for (int row = 1; row < rows.Count; row++) {
            if (boundaries[row] == HtmlPageBreakTarget.None
                || items.Any(item => item.FirstRow < row && item.EndRow > row && !EndsBefore(item, rows[row].Start))) continue;
            interior.TryGetValue(rows[row].Start, out HtmlPageBreakTarget earlier);
            interior[rows[row].Start] = Combine(earlier, boundaries[row]);
        }
        var result = new List<HtmlRenderForcedBreak>();
        if (boundaries[0] != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(rows[0].Start, boundaries[0], edge: HtmlRenderBreakEdge.Leading));
        result.AddRange(interior.Where(item => item.Value != HtmlPageBreakTarget.None)
            .Select(item => new HtmlRenderForcedBreak(item.Key, item.Value)));
        if (boundaries[rows.Count] != HtmlPageBreakTarget.None)
            result.Add(new HtmlRenderForcedBreak(rows[rows.Count - 1].End, boundaries[rows.Count],
                edge: HtmlRenderBreakEdge.Trailing, isAfter: true));
        return result;

        static bool EndsBefore((HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow) item, double offset) =>
            item.Y + LastAtomicParallelVisualBottom(item.Block.Visuals) <= offset + 0.0001D;

        void Request(int row, HtmlPageBreakTarget target) => boundaries[row] = Combine(boundaries[row], target);

        HtmlPageBreakTarget Combine(HtmlPageBreakTarget earlier, HtmlPageBreakTarget later) {
            later = ApplicableForcedFlowBreak(later);
            return IsForcedPageBreak(later) ? CombineForcedPageTargets(earlier, later)
                : earlier == HtmlPageBreakTarget.None ? later : earlier;
        }
    }

    private object[] CreateFlowBoundaries(IReadOnlyList<HtmlRenderFlowBlock> children) {
        if (!children.Any(child => child.BreakBefore != HtmlPageBreakTarget.None
            || child.BreakAfter != HtmlPageBreakTarget.None || child.ForcedBreaks.Count > 0)
            && !children.Skip(1).Any(child => !string.Equals(children[0].PageName, child.PageName, StringComparison.Ordinal)))
            return Array.Empty<object>();
        int count = children.Count;
        CheckCancellation();
        ChargeLayoutOperations((long)count + 1L, "forced sibling boundaries");
        var boundaries = new object[count + 1];
        for (int index = 0; index < boundaries.Length; index++) {
            HtmlRenderFlowBlock? preceding = index > 0 ? children[index - 1] : null;
            boundaries[index] = new OrdinaryFlowBoundary(index < count
                ? children[index].SourceEntryNode ?? children[index].OwnerElement : null,
                preceding != null && preceding.PagedPaintExtent > preceding.NormalFlowAdvance + 0.0001D);
        }
        return boundaries;
    }

    /// <summary>Retains the real following child when a source boundary crosses its preceding sibling's visible overflow.</summary>
    private sealed class OrdinaryFlowBoundary(INode? followingSourceEntry, bool precedingPaintOverhang) {
        internal INode? FollowingSourceEntry { get; } = followingSourceEntry;
        internal bool PrecedingPaintOverhang { get; } = precedingPaintOverhang;
    }
}
