using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Subgrids share the rows of the grid around them. Pages divide each subgrid on its own, and then every shared row
/// starts at the same place in all of them.
/// </summary>
internal sealed partial class HtmlRenderLayoutEngine {
    // The tops of the shared rows inside each subgrid, and the room that pages add at the end of its rows or take from it.
    private readonly Dictionary<IElement, double[]> _subgridRowTops = new();
    private readonly Dictionary<IElement, double[]> _subgridRowExtras = new();
    // Where the content of the rows ends when a subgrid is laid out without stretching its boxes.
    private readonly Dictionary<IElement, double[]> _subgridRowContentEnds = new();

    // The subgrid that is laid out without stretching its boxes to its rows.
    private IElement? _naturalSubgrid;

    private bool IsRowSubgrid(IElement? element) => element != null && _subgridRowTops.ContainsKey(element);

    private void ForgetSubgridRowExtras(ParallelRegion region) {
        if (_subgridRowExtras.Count == 0) return;
        foreach (ParallelItem item in region.Items) if (item.Element != null) _subgridRowExtras.Remove(item.Element);
    }

    private IReadOnlyList<double> ExtendSubgridRows(IElement? subgrid, IReadOnlyList<double> sizes) =>
        subgrid != null && _subgridRowExtras.TryGetValue(subgrid, out double[]? extras)
            ? sizes.Select((size, row) => row < extras.Length ? Math.Max(0D, size + extras[row]) : size).ToArray() : sizes;

    /// <summary>Records where the content of each shared row ends. Pages can divide the empty room below it anywhere.</summary>
    private IEnumerable<HtmlRenderBreakRange> EmptySubgridRowEnds(IElement subgrid,
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)> items, IReadOnlyList<(double Start, double End)> rows) {
        var contentEnds = new double[rows.Count];
        var spanning = new int[rows.Count + 1];
        foreach (var item in items) {
            contentEnds[item.EndRow - 1] = Math.Max(contentEnds[item.EndRow - 1], item.Y + item.Block.PagedPaintExtent);
            spanning[item.FirstRow]++;
            spanning[item.EndRow - 1]--;
        }
        var ranges = new List<HtmlRenderBreakRange>();
        double end = 0D;
        int open = 0;
        for (int row = 0; row < rows.Count; row++) {
            open += spanning[row];
            end = Math.Max(end, contentEnds[row]);
            // An item that goes on in the next row can have content down to its end.
            contentEnds[row] = open > 0 ? rows[row].End : Math.Min(rows[row].End, Math.Max(rows[row].Start, end));
            if (open == 0 && row + 1 < rows.Count && rows[row + 1].Start - end > 0.0001D) ranges.Add(new HtmlRenderBreakRange(end, rows[row + 1].Start));
        }
        _subgridRowContentEnds[subgrid] = contentEnds;
        return ranges;
    }

    /// <summary>Boxes that are stretched to the end of the last shared row can be empty there.</summary>
    private static IEnumerable<HtmlRenderBreakRange> EmptySubgridEnd(
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Y, int FirstRow, int EndRow)> items, double height) {
        double end = 0D;
        foreach (var item in items)
            end = Math.Max(end, item.Y + (item.Block.AvoidBreakInside ? item.Block.Height : LastAtomicParallelVisualBottom(item.Block.Visuals)));
        return end > 0D && end < height - 0.0001D ? new[] { new HtmlRenderBreakRange(end, height) } : Array.Empty<HtmlRenderBreakRange>();
    }

    /// <summary>The repeated table headers of a block, which leave out the margin below a table.</summary>
    private IEnumerable<HtmlRenderContinuationGroup> HeadersAbovePaint(HtmlRenderFlowBlock block) {
        if (block.ContinuationGroups.Count == 0) return block.ContinuationGroups;
        double bottom = LastAtomicParallelVisualBottom(block.Visuals, includePaintAndMetadata: true);
        return block.ContinuationGroups.Select(group => group.EndsAt <= bottom ? group
            : new HtmlRenderContinuationGroup(group.StartsAfter, bottom, group.Height, group.Visuals));
    }

    /// <summary>Where a divided subgrid starts a row of the grid around it.</summary>
    private double? SharedRowPlace(ParallelRegion region, ParallelItem item, DividedParallelItem divided, int row) =>
        SharedRowInset(region, item, row) is { } inset ? divided.Start + divided.StartOf(_subgridRowTops[item.Element!][row - item.Row]) - inset : null;

    /// <summary>
    /// Where a divided subgrid could start a row when the content above it, with its repeated headers and footers, took the empty end of its rows.
    /// </summary>
    private double? EarliestSharedRowPlace(ParallelRegion region, ParallelItem item, DividedParallelItem divided, int row) {
        if (SharedRowInset(region, item, row) is not { } inset) return null;
        double top = _subgridRowTops[item.Element!][row - item.Row], room = EmptySharedRowEnd(region, item, divided, row);
        if (room <= 0.0001D) return divided.Start + divided.StartOf(top) - inset;
        double gap = region.Rows[row].Start - region.Rows[row - 1].Start - region.Rows[row - 1].Size;
        return divided.Start + divided.PlaceOf(top - gap - room) + gap - inset;
    }

    private double? SharedRowInset(ParallelRegion region, ParallelItem item, int row) {
        int inside = row - item.Row;
        if (inside <= 0 || item.Element == null || !_subgridRowTops.TryGetValue(item.Element, out double[]? tops) || inside >= tops.Length) return null;
        double added = _subgridRowExtras.TryGetValue(item.Element, out double[]? extras) ? extras.Take(inside).Sum() : 0D;
        return tops[inside] - added - (region.Rows[row].Start - region.Rows[item.Row].Start - item.Offset);
    }

    private double EmptySharedRowEnd(ParallelRegion region, ParallelItem item, DividedParallelItem divided, int row) {
        int inside = row - item.Row;
        if (divided.Fragments.Count == 0 || !_subgridRowContentEnds.TryGetValue(item.Element!, out double[]? ends) || inside > ends.Length) return 0D;
        double gap = region.Rows[row].Start - region.Rows[row - 1].Start - region.Rows[row - 1].Size;
        return Math.Max(0D, _subgridRowTops[item.Element!][inside] - gap - ends[inside - 1]);
    }

    /// <summary>Moves a shared row of a subgrid to the place that it has in the other ones.</summary>
    private DividedParallelItem AlignSharedRow(ParallelRegion region, ParallelItem item, DividedParallelItem divided, int row, double start, ParallelPages pages) {
        if (SharedRowPlace(region, item, divided, row) is not { } place || Math.Abs(start - place) <= 0.01D) return divided;
        bool rises = place > start;
        if (rises && EmptySharedRowEnd(region, item, divided, row) <= 0.01D) return divided;
        if (!_subgridRowExtras.TryGetValue(item.Element!, out double[]? extras)) _subgridRowExtras.Add(item.Element!, extras = new double[item.EndRow - item.Row]);
        int above = row - item.Row - 1;
        double known = extras[above];
        DividedParallelItem? moved = divided;
        // The added room can move the end of a page into the gap, which leaves less room to add.
        for (int pass = 0; pass < 4 && moved != null && Math.Abs(start - place) > 0.01D; pass++) {
            double change = Math.Max(start - place, -EmptySharedRowEnd(region, item, moved, row));
            if (Math.Abs(change) <= 0.01D) break;
            extras[above] += change;
            ForgetNestedParallelRegions(item.Element!);
            moved = DivideParallelItem(item, divided.Start, pages);
            if (moved != null) place = SharedRowPlace(region, item, moved, row) ?? start;
            // Without room for its content on the page asked for, the row starts the next one, and the other subgrids follow.
            if (moved != null && pages.At(place).Index > pages.At(start).Index) return moved;
        }
        // Content that has no room left on its page starts the next one, below the place asked for.
        if (moved != null && (rises || place <= start + 0.01D)) return moved;
        extras[above] = known;
        ForgetNestedParallelRegions(item.Element!);
        return DivideParallelItem(item, divided.Start, pages) ?? divided;
    }
}
