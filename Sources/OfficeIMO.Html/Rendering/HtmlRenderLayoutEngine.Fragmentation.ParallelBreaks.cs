namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>The offsets at which every grid item, or every item of a row flex container, that crosses them can be divided.</summary>
    private IEnumerable<double> FilterSafeParallelBreaks(
        IEnumerable<double> sortedOffsets,
        IEnumerable<(HtmlRenderFlowBlock Block, double RowY, double OffsetY)> items,
        double contentY,
        string? chargedAs = null) {
        // Sweep item intervals alongside the sorted cuts. Only items crossing a
        // cut can reject it; unrelated rows must not multiply the operation cost.
        var intervals = items.Select((item, index) => (
            Index: index,
            item.Block, item.RowY, item.OffsetY,
            Start: contentY + item.RowY + item.OffsetY,
            End: contentY + item.RowY + item.OffsetY + item.Block.PagedPaintExtent)).ToArray();
        var starts = intervals.OrderBy(interval => interval.Start).ToArray();
        var ends = intervals.OrderBy(interval => interval.End).ToArray();
        var active = new HashSet<int>();
        var atomicVisualBottoms = new Dictionary<HtmlRenderFlowBlock, double>();
        var atomicVisualRanges = new Dictionary<HtmlRenderFlowBlock, IReadOnlyList<(double Top, double Bottom)>>();
        int startIndex = 0;
        int endIndex = 0;
        foreach (double offset in sortedOffsets) {
            CheckCancellation();
            while (startIndex < starts.Length && starts[startIndex].Start < offset - 0.0001D) {
                if (chargedAs != null) ChargeLayoutOperation(chargedAs);
                if (starts[startIndex].End > offset + 0.0001D) active.Add(starts[startIndex].Index);
                startIndex++;
            }
            while (endIndex < ends.Length && ends[endIndex].End <= offset + 0.0001D) {
                if (chargedAs != null) ChargeLayoutOperation(chargedAs);
                active.Remove(ends[endIndex].Index);
                endIndex++;
            }
            bool safe = true;
            foreach (int index in active) {
                if (chargedAs != null) ChargeLayoutOperation(chargedAs);
                var item = intervals[index];
                if (!IsSafeParallelItemBreak(item.Block,
                        offset - contentY - item.RowY - item.OffsetY,
                        atomicVisualBottoms, atomicVisualRanges)) {
                    safe = false;
                    break;
                }
            }
            if (safe) yield return offset;
        }
    }
}
