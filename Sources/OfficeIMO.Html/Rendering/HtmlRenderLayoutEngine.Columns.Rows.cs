using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Flex and grid rows inside columns are divided at the ends of the columns as they are at the ends of pages:
/// every item breaks where its own content allows it and repeats its own table headers.
/// </summary>
internal sealed partial class HtmlRenderLayoutEngine {
    // The rows that are not divided there, and the columns before their own in which rows were tried.
    private readonly HashSet<IElement> _undividedColumnRows = new();
    private readonly HashSet<(IElement Element, int Column)> _triedColumnRows = new();
    // Rows come out the same while the columns around them only look for the places of others.
    private readonly Dictionary<IElement, ProjectedParallelRegion> _keptColumnRows = new();
    // The rows that were laid out again last. The ones above them have their final columns.
    private IElement? _changedColumnRows;
    // The rows that columns around them can divide, with the columns they are divided for.
    private readonly Dictionary<IElement, ColumnRowBands?> _columnRows = new();

    /// <summary>The column in which the rows start, the room for them there and the heights of the columns from that one.</summary>
    private sealed record ColumnRowBands(int Column, double Available, double[] Heights) {
        internal double Height(int band) => Heights[Math.Min(band, Heights.Length - 1)];
    }

    /// <summary>Lets the columns around rows divide them. Returns the items with their column breaks, or nothing when they cannot.</summary>
    private IReadOnlyList<ParallelItem>? RegisterColumnRows(IElement element, HtmlRenderBoxStyle style, IReadOnlyList<ParallelItem> items) {
        if (_columnFlowOwner == null || _undividedColumnRows.Contains(element) || items.Any(item => ForcesColumn(item.Block.BreakBefore) || ForcesColumn(item.Block.BreakAfter)
                || item.Block.ForcedBreaks.Any(cut => !IsInteriorColumnBreak(cut)))
            || !RegisterNestedColumns(element, style)) return null;
        if (!_columnRows.ContainsKey(element)) _columnRows.Add(element, null);
        return items.Select(item => item.Block.ForcedBreaks.Count == 0 ? item : item.WithBlocks(WithColumnBreaksAsPages)).ToArray();

        static bool ForcesColumn(HtmlPageBreakTarget target) => target != HtmlPageBreakTarget.None;
    }

    private void ResetColumnRows() {
        _columnRows.Clear();
        _undividedColumnRows.Clear();
        _triedColumnRows.Clear();
        _keptColumnRows.Clear();
        _changedColumnRows = null;
    }

    private bool TryGetKeptColumnRows(IElement element, double containingWidth, HtmlRenderBoxStyle style, out HtmlRenderFlowBlock block) {
        block = null!;
        if (!_keptColumnRows.TryGetValue(element, out ProjectedParallelRegion? known) || !known.Width.Equals(containingWidth) || !known.Style.HasSameValues(style)) return false;
        CheckCancellation();
        ChargeLayoutOperation("kept rows in columns");
        block = known.Block;
        return true;
    }

    private void KeepColumnRows(IElement element, double containingWidth, HtmlRenderBoxStyle style, HtmlRenderFlowBlock block) {
        if (_columnRows.ContainsKey(element)) _keptColumnRows[element] = new ProjectedParallelRegion(containingWidth, style.Clone(), block);
    }

    /// <summary>Keeps the rows whole that have not found their columns.</summary>
    private bool ReleaseColumnRows(IElement owner) {
        if (!_nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)) return false;
        IElement[] rows = regions.SkipWhile(region => !ReferenceEquals(region, _changedColumnRows)).Where(_columnRows.ContainsKey).ToArray();
        foreach (IElement element in rows) {
            ForgetColumnRows(element);
            _columnRows.Remove(element);
            _undividedColumnRows.Add(element);
            _sourceParallelRegions.Add(element);
            regions.Remove(element);
        }
        return rows.Length > 0;
    }

    private void ForgetColumnRows(IElement element) {
        _keptColumnRows.Remove(element);
        if (!_columnRows.TryGetValue(element, out ColumnRowBands? bands) || bands == null) return;
        _columnRows[element] = null;
        _parallelRegionContexts.Remove(element);
        _projectedParallelRegions.Remove(element);
        _movedParallelRegions.Remove(element);
        ForgetNestedParallelRegions(element);
        ClearNestedMeasurements();
    }

    /// <summary>Takes the columns for rows from the current plan. Returns whether they have to be laid out again.</summary>
    private bool UpdateColumnRows(IElement element, IElement owner, int column, double available, int first, double before,
        int columnCount, Func<int, double> columnHeight) {
        ColumnRowBands? known = _columnRows[element];
        if (known == null && first < column && _parallelRegions.TryGetValue(element, out ParallelRegion? rows)) {
            for (int earlier = first; earlier < column; earlier++) {
                double height = columnHeight(earlier), room = earlier == first ? before : height - LeadingEdges(element);
                if (room <= 0.0001D || !_triedColumnRows.Add((element, earlier))
                    || !CanStartParallelRow(rows, 0, Enumerable.Range(0, rows.Items.Count).Where(item => rows.Items[item].Row == 0), rows.Rows[0].Start,
                        new ParallelPage(0, 1, room - height, room, height, _activePageGeometry, null), ResolveParallelRowBreaks(rows)[1])) continue;
                column = earlier;
                available = room;
            }
        }
        if (!_parallelRegions.TryGetValue(element, out ParallelRegion? region) || available <= 0.0001D
            || region.Extent <= available + 0.0001D && !region.HasPageBreaks) {
            ForgetColumnRows(element);
            if (known != null) _changedColumnRows = element;
            return known != null;
        }
        double[] heights = Enumerable.Range(column, Math.Max(1, columnCount - column) + 1).Select(columnHeight).ToArray();
        if (known != null && known.Column == column && Math.Abs(known.Available - available) <= 0.001D
            && Enumerable.Range(0, Math.Max(heights.Length, known.Heights.Length)).All(band =>
                Math.Abs(known.Height(band) - heights[Math.Min(band, heights.Length - 1)]) <= 0.001D)) return false;
        ForgetColumnRows(element);
        var bands = new ColumnRowBands(column, available, heights);
        _columnRows[element] = bands;
        _changedColumnRows = element;
        _parallelRelayoutOwner ??= owner;
        _parallelRegionContexts[element] = new ParallelRegionContext(available, 1, _activePageGeometry, null, CanMove: available < heights[0] - 0.0001D) {
            PageNames = _ => null, ColumnHeights = bands.Height
        };
        ClearNestedMeasurements();
        return true;
    }
}
