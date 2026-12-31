namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private static void AppendFloatFragmentationMetadata(
        HtmlRenderFlowBlock block,
        InlineFloatPlacement placement,
        ICollection<HtmlRenderForcedBreak> forcedBreaks,
        ICollection<HtmlRenderLineBreakGroup> lineBreakGroups,
        ICollection<HtmlRenderContinuationGroup> continuationGroups,
        ICollection<HtmlRenderTrailingGroup> trailingGroups) {
        if (block.BreakBefore != HtmlPageBreakTarget.None) forcedBreaks.Add(new HtmlRenderForcedBreak(placement.Y, block.BreakBefore));
        foreach (HtmlRenderForcedBreak item in block.ForcedBreaks) forcedBreaks.Add(item.Translate(placement.Y));
        if (block.BreakAfter != HtmlPageBreakTarget.None) forcedBreaks.Add(new HtmlRenderForcedBreak(placement.Bottom, block.BreakAfter));
        foreach (HtmlRenderLineBreakGroup group in block.LineBreakGroups) lineBreakGroups.Add(group.Translate(placement.Y).WithInteriorBreaks());
        foreach (HtmlRenderContinuationGroup group in block.ContinuationGroups) continuationGroups.Add(group.Translate(placement.X, placement.Y));
        foreach (HtmlRenderTrailingGroup group in block.TrailingGroups) trailingGroups.Add(group.Translate(placement.X, placement.Y));
    }

    private IReadOnlyList<double> CollectSafeFloatBreaks(
        IEnumerable<double> existingBreaks,
        IReadOnlyList<InlineFloatPlacement> placements,
        IReadOnlyList<(double Top, double Bottom)> atomicVisualRanges,
        double fullPageHeight,
        bool hasFloatsAbove = false) {
        var breakOffsets = new SortedSet<double>(existingBreaks);
        double firstBottom = hasFloatsAbove ? 0D : double.PositiveInfinity;
        foreach (InlineFloatPlacement placement in placements) {
            // No line of text ends between two rows of floats, so the start of the next row is the only place to break there.
            if (placement.Y >= firstBottom - 0.0001D) breakOffsets.Add(placement.Y);
            firstBottom = Math.Min(firstBottom, placement.Bottom);
            foreach (double offset in placement.Run.FloatingBlock!.BreakOffsets) {
                ChargeLayoutOperation("floated page break candidates");
                if (offset > 0.0001D && offset < placement.Height - 0.0001D) breakOffsets.Add(placement.Y + offset);
            }
        }

        var atomicBottoms = new Dictionary<HtmlRenderFlowBlock, double>();
        var atomicRanges = new Dictionary<HtmlRenderFlowBlock, IReadOnlyList<(double Top, double Bottom)>>();
        var safeBreaks = new List<double>(breakOffsets.Count);
        HtmlFloatReach reach = CollectFloatReach(placements);
        Action<long> charge = count => ChargeLayoutOperations(count, "parallel float break safety");
        int started = 0;
        foreach (double offset in breakOffsets) {
            // Floats come in the order of their tops, so the rest starts below this offset.
            while (started < placements.Count && offset > placements[started].Y + 0.0001D) started++;
            if (!IsUnsafe(offset)) safeBreaks.Add(offset);
        }

        // These are container break opportunities, not paragraph character
        // progress. Inline continuation/reflow metadata remains with its owner.
        return safeBreaks;

        bool IsUnsafe(double offset) {
            ChargeLayoutOperation("floated page break safety");
            if (CrossesAtomicParallelVisual(atomicVisualRanges, offset)) return true;
            foreach (int index in reach.Below(offset, started, charge)) {
                InlineFloatPlacement placement = placements[index];
                if (offset >= placement.Bottom - 0.0001D) continue;
                HtmlRenderFlowBlock block = placement.Run.FloatingBlock!;
                double localOffset = offset - placement.Y;
                // Keep an atomic float intact. A fragmentable float uses the same
                // safe-boundary contract as other side-by-side formatting items.
                if (block.BreakOffsets.Count <= 2 && !HasInteriorSafeBreakRanges(block)
                    || (block.AvoidBreakInside && block.PagedPaintExtent <= fullPageHeight + 0.0001D)
                    || block.AvoidBreakRanges.Any(range =>
                        (range.Scope & HtmlFragmentationScope.Page) != 0
                        && localOffset > range.Start + 0.0001D && localOffset < range.End - 0.0001D
                        && range.End - range.Start <= fullPageHeight + 0.0001D)
                    || !IsSafeParallelItemBreak(block, localOffset, atomicBottoms, atomicRanges, fullPageHeight)) return true;
            }
            return false;
        }
    }

    private static HtmlFloatReach CollectFloatReach(IReadOnlyList<InlineFloatPlacement> placements) {
        var reach = new HtmlFloatReach();
        foreach (InlineFloatPlacement placement in placements) reach.Add(placement.Run.FloatSide, placement.Y, placement.Bottom);
        return reach;
    }

    /// <summary>Qualifies imported float intervals against every crossing float and surrounding line carrier.</summary>
    private IReadOnlyList<HtmlRenderBreakRange> CollectSafeFloatBreakRanges(
        IEnumerable<HtmlRenderBreakRange> existingRanges,
        IReadOnlyList<InlineFloatPlacement> placements,
        IReadOnlyList<(double Top, double Bottom)> atomicVisualRanges,
        double fullPageHeight) {
        HtmlRenderBreakRange[] inherited = existingRanges.ToArray();
        double extent = Math.Max(inherited.Select(range => range.End).DefaultIfEmpty().Max(),
            placements.Select(placement => placement.Bottom).DefaultIfEmpty().Max());
        IEnumerable<HtmlRenderBreakRange> sources = inherited.Concat(placements.SelectMany(placement =>
            HtmlRenderBreakRange.Intersect(placement.Run.FloatingBlock!.SafeBreakRanges,
                new[] { new HtmlRenderBreakRange(0D, placement.Height) })
                .Select(range => range.Translate(placement.Y))));
        IReadOnlyList<HtmlRenderBreakRange> result = CollectSafeParallelBreakRanges(
            placements.Select(placement => (placement.Run.FloatingBlock!, placement.Y)), extent, sources, fullPageHeight);
        result = HtmlRenderBreakRange.Exclude(result, placements
            .Where(placement => placement.Run.FloatingBlock!.BreakOffsets.Count <= 2
                && !HasInteriorSafeBreakRanges(placement.Run.FloatingBlock!))
            .Select(placement => new HtmlRenderBreakRange(placement.Y, placement.Bottom)));
        return HtmlRenderBreakRange.Exclude(result,
            atomicVisualRanges.Select(range => new HtmlRenderBreakRange(range.Top, range.Bottom)));
    }

    private static bool HasInteriorSafeBreakRanges(HtmlRenderFlowBlock block) => block.SafeBreakRanges.Any(range =>
        range.End > 0.0001D && range.Start < block.PagedPaintExtent - 0.0001D);
}
