using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// A float with a column break inside, or without room in its column, goes on at the top of the next column, while the text beside it stays in its column.
/// The columns around it act as the pages of the float: its parts lie as far apart as the columns end.
/// </summary>
internal sealed partial class HtmlRenderLayoutEngine {
    // The heights between the column breaks of each float that columns can divide.
    private readonly Dictionary<IElement, double[]> _columnFloatParts = new();
    private readonly Dictionary<IElement, ColumnFloatBands> _columnFloatBands = new();
    // The top of each of these floats below the top of the column content.
    private readonly Dictionary<IElement, double> _columnFloatOffsets = new();
    private readonly HashSet<IElement> _undividedColumnFloats = new();
    private readonly Dictionary<IElement, DividedParallelItem> _dividedColumnFloats = new();

    /// <summary>The columns from the one that holds the start of a float. A column ends early where the text beside the float does.</summary>
    private sealed record ColumnFloatBands(int Column, double First, double[] Heights, double[] Limits) {
        /// <summary>How many of the columns the float reaches. The others do not matter to it.</summary>
        internal int Used { get; set; } = int.MaxValue;
        internal double Height(int band) => band == 0 ? First : Heights[Math.Min(Column + band, Heights.Length - 1)];
        internal bool EndsEarly(int band) => Column + band < Heights.Length && Heights[Column + band] < Limits[Column + band] - 0.0001D;
    }

    private void ResetColumnFloats() {
        _columnFloatParts.Clear();
        _columnFloatBands.Clear();
        _columnFloatOffsets.Clear();
        _undividedColumnFloats.Clear();
        _dividedColumnFloats.Clear();
    }

    private static bool IsInteriorColumnBreak(HtmlRenderForcedBreak cut) =>
        cut.Target == HtmlPageBreakTarget.Column && cut.Edge == HtmlRenderBreakEdge.Interior;

    /// <summary>Divides a float with column breaks. Until its columns are known, only the part above the first break takes room.</summary>
    private HtmlRenderFlowBlock DivideColumnFloat(IElement element, HtmlRenderBoxStyle style, HtmlRenderFlowBlock block,
        Func<HtmlRenderBoxStyle, PagedFloatBoundary?, HtmlRenderFlowBlock> layout, out IReadOnlyList<HtmlRenderBreakRange>? gaps) {
        gaps = null;
        // A page break inside belongs to the pages around the columns.
        bool hasBreaks = block.ForcedBreaks.Any(IsInteriorColumnBreak);
        if (_undividedColumnFloats.Contains(element)
            || !hasBreaks && !block.BreakOffsets.Any(offset => offset > 0.0001D && offset < block.Height - 0.0001D)
            || block.ForcedBreaks.Any(cut => cut.Edge == HtmlRenderBreakEdge.Interior && cut.Target != HtmlPageBreakTarget.Column)
            || !RegisterColumnFloat(element, style)) return block;
        double[] cuts = block.ForcedBreaks.Where(IsInteriorColumnBreak).Select(cut => cut.Offset).Distinct().OrderBy(offset => offset).ToArray();
        _columnFloatParts[element] = cuts.Append(block.Height).Zip(cuts.Prepend(0D), (end, start) => Math.Max(0D, end - start)).ToArray();
        _columnFloatBands.TryGetValue(element, out ColumnFloatBands? bands);
        if (!hasBreaks) {
            if (block.Height <= bands?.First + 0.0001D) return block;
            if (bands == null || bands.First < bands.Height(1) - 0.0001D
                && FindFragmentEnd(block, 0D, bands.First, fullPageHeight: bands.Height(1), fragmentationScope: HtmlFragmentationScope.Column) <= 0.0001D) {
                // The columns can end at any place that suits the text and the float, until the float knows its column.
                gaps = ResolveOpenFloatGaps(block, cuts, bands?.Height(1) ?? _activePageGeometry.ContentHeight);
                return block;
            }
        }
        if (bands == null) {
            double first = Math.Max(0.01D, cuts[0]);
            return ParallelItemBlock(block, SliceBlockVisuals(block, 0D, first), first, first, Array.Empty<HtmlCssRunningStringAssignment>());
        }

        var source = new FlexItem(element, style, 0);
        HtmlRenderFlowBlock Layout(PagedFloatBoundary? boundary) => WithColumnBreaksAsPages(layout(source.Style, boundary));
        HtmlRenderFlowBlock unbroken = WithColumnBreaksAsPages(block);
        var pages = new ParallelPages(this, new ParallelRegionContext(bands.First, 1, _activePageGeometry, null, CanMove: false) {
            PageNames = _ => null, ColumnHeights = bands.Height
        });
        if (DivideParallelItem(new ParallelItem(source, unbroken, PageParallelItem(unbroken), 0, 1, 0D, Layout), 0D, pages) is not { } divided) return block;
        bands.Used = divided.Pages.Count;
        _dividedColumnFloats[element] = divided;
        double[] starts = divided.Pages.Skip(1).Select(part => part.Page.Start).ToArray();
        gaps = starts.Select(start => new HtmlRenderBreakRange(divided.Fragments.Where(fragment => fragment.Place < start - 0.0001D)
            .Select(fragment => fragment.Place + fragment.Size).DefaultIfEmpty(0D).Max(), start)).ToArray();
        return new HtmlRenderFlowBlock(block.Width, divided.Height, divided.Block.Visuals, HtmlPageBreakTarget.None, HtmlPageBreakTarget.None,
            avoidBreakInside: false, block.Source, starts, ownerElement: block.OwnerElement, stackingZIndex: block.StackingZIndex, stackingSourceOrder: block.StackingSourceOrder,
            runningStringAssignments: divided.Block.RunningStringAssignments, layoutViewportWidth: block.LayoutViewportWidth, layoutViewportHeight: block.LayoutViewportHeight,
            pagedPaintExtent: divided.Block.PagedPaintExtent, safeBreakRanges: gaps,
            forcedBreaks: starts.Where((_, index) => bands.EndsEarly(index)).Select(start => new HtmlRenderForcedBreak(start, HtmlPageBreakTarget.Column)));
    }

    /// <summary>The places of a float where a column can end, apart from content that stays together and fits a column.</summary>
    private IReadOnlyList<HtmlRenderBreakRange> ResolveOpenFloatGaps(HtmlRenderFlowBlock block, IEnumerable<double> cuts, double columnHeight) {
        IReadOnlyList<(double Start, double End)> kept = MergeFloatIntervals(block.AvoidBreakRanges
            .Where(keep => !keep.Soft && (keep.Scope & HtmlFragmentationScope.Column) != 0 && keep.End - keep.Start <= columnHeight + 0.0001D)
            .Select(keep => new HtmlRenderBreakRange(keep.Start, keep.End)));
        var gaps = new List<HtmlRenderBreakRange>();
        double start = 0D;
        int next = 0;
        foreach (double end in cuts.Concat(block.BreakOffsets.Where(offset => offset > 0.0001D && offset < block.Height)).Append(block.Height).Distinct().OrderBy(offset => offset)) {
            if (IsInsideFloat(kept, end, ref next)) continue;
            // An empty gap after kept content lets a column end below it, but not beside it.
            bool holdsKept = kept.Any(keep => keep.End > start + 0.0001D && keep.Start < end - 0.0001D);
            gaps.Add(new HtmlRenderBreakRange(holdsKept ? end : start, end));
            start = end;
        }
        return gaps;
    }

    private static HtmlRenderFlowBlock WithColumnBreaksAsPages(HtmlRenderFlowBlock block) =>
        block.WithVisuals(block.Visuals, forcedBreaks: block.ForcedBreaks.Where(IsInteriorColumnBreak)
            .Select(cut => new HtmlRenderForcedBreak(cut.Offset, HtmlPageBreakTarget.Page, boundary: cut.Boundary, isAfter: cut.IsAfter)));

    private bool RegisterColumnFloat(IElement element, HtmlRenderBoxStyle style) {
        // Columns inside the float divide it already.
        if (_columnFlowOwner is not { } owner || _nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)
            && regions.Any(region => !ReferenceEquals(region, element) && ContainsElementOrSelf(element, region))) return false;
        for (IElement? parent = element.ParentElement; parent != null && !ReferenceEquals(parent, owner); parent = parent.ParentElement)
            if (_layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? ancestor) && ancestor.FloatSide != "none") return false;
        return RegisterNestedColumns(element, style);
    }

    private void RecordColumnFloatPlacements(IElement owner, IReadOnlyList<HtmlFloatExclusion> exclusions) {
        if (!ReferenceEquals(_columnFlowOwner, owner)) return;
        foreach (HtmlFloatExclusion exclusion in exclusions)
            if (exclusion.Element is { } element && _columnFloatParts.ContainsKey(element)) _columnFloatOffsets[element] = exclusion.Y;
    }

    /// <summary>Keeps floats whole that have no place among the columns, so that no part of them is left out.</summary>
    private bool ReleaseUnplacedColumnFloats(IElement owner) {
        if (!_nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)) return false;
        IElement[] unplaced = regions.Where(region => _columnFloatParts.ContainsKey(region) && !_columnFloatBands.ContainsKey(region)).ToArray();
        foreach (IElement element in unplaced) {
            _columnFloatParts.Remove(element);
            _undividedColumnFloats.Add(element);
            regions.Remove(element);
        }
        return unplaced.Length > 0;
    }

    private void ReportColumnFloatLosses(IElement owner) {
        foreach (IElement region in _nestedColumnRegions[owner])
            if (_columnFloatBands.ContainsKey(region) && _dividedColumnFloats.TryGetValue(region, out DividedParallelItem? divided)) divided.ReportLosses(this);
    }

    /// <summary>The columns that floats with column breaks take beyond the one with the text beside them, and the height that their later parts need.</summary>
    private (int Columns, double Height) ColumnFloatNeeds(IElement owner) {
        if (!_nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)) return (0, 0D);
        double[][] floats = regions.Where(_columnFloatParts.ContainsKey).Select(region => _columnFloatParts[region])
            .Where(parts => parts.Length > 1).ToArray();
        return floats.Length == 0 ? (0, 0D) : (floats.Max(parts => parts.Length - 1), floats.Max(parts => parts.Skip(1).Max()));
    }

    /// <summary>Takes the columns for a float from the current plan. Returns whether it has to be laid out again.</summary>
    private bool UpdateColumnFloat(IElement element, int column, double available, MultiColumnFragment[] fragments,
        IReadOnlyDictionary<HtmlRenderFlowBlock, double> starts, int columnCount, Func<int, double> columnHeight) {
        if (available <= 0.0001D) return false;
        double[] parts = _columnFloatParts[element];
        int count = Math.Max(columnCount, column + parts.Length) + 1;
        if (parts.Length == 1) {
            // A float can reach more columns than the text beside it.
            int reached = column + 1;
            for (double rest = parts[0] - available; rest > 0.0001D && reached < column + _options.MaxPages; reached++) {
                ChargeLayoutOperation("columns of a float");
                rest -= Math.Max(0.01D, columnHeight(reached));
            }
            count = Math.Max(count, reached + 1);
        }
        double[] limits = Enumerable.Range(0, count).Select(columnHeight).ToArray();
        double[] heights = limits.ToArray();
        ColumnFloatBands? known = _columnFloatBands.TryGetValue(element, out ColumnFloatBands? bands) && bands.Column == column ? bands : null;
        // The plan shows where the lines beside the float end.
        var ends = fragments.GroupBy(fragment => fragment.Column).ToDictionary(group => group.Key,
            group => (Top: group.Min(fragment => fragment.Y), Start: group.Min(fragment => starts[fragment.Block] + fragment.Start),
                End: group.Max(fragment => starts[fragment.Block] + fragment.End)));
        int last = ends.Keys.Max();
        bool changed = known == null;
        int used = known == null ? count : (int)Math.Min(count, (long)column + known.Used);
        for (int index = column; index < used; index++) {
            if (known != null) {
                // The columns after a changed one move, so their ends are measured again.
                if (changed) continue;
                if (index < known.Limits.Length && Math.Abs(known.Limits[index] - limits[index]) <= 0.001D)
                    heights[index] = Math.Min(heights[index], known.Heights[index]);
            }
            if (index < last && ends.TryGetValue(index, out var end)) heights[index] = Math.Min(heights[index], end.Top + end.End - end.Start);
            changed |= index >= known?.Heights.Length || known != null && Math.Abs(heights[index] - known.Heights[index]) > 0.001D;
        }
        double first = available - (limits[column] - heights[column]);
        // A float that its column holds is in place already.
        if (known == null && parts.Length == 1 && parts[0] <= first + 0.0001D) {
            _columnFloatBands[element] = new ColumnFloatBands(column, first, heights, limits);
            return false;
        }
        if (!changed && Math.Abs(first - known!.First) <= 0.001D) return false;
        _columnFloatBands[element] = new ColumnFloatBands(column, Math.Max(0.01D, first), heights, limits);
        return true;
    }
}
