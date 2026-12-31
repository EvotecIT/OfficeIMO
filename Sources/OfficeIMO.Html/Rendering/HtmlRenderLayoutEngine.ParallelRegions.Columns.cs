using AngleSharp.Dom;

namespace OfficeIMO.Html;

/// <summary>
/// Columns inside the items of flex and grid rows learn the ends of their pages from the item, so that the rows can
/// still break each item where its own content allows it.
/// </summary>
internal sealed partial class HtmlRenderLayoutEngine {
    // The columns that pages can divide inside an element, for each element around them.
    private readonly Dictionary<IElement, List<IElement>> _pagedColumnsInside = new();
    // Columns that would change their place in their row when they grow, unless the row divides its items.
    private readonly HashSet<IElement> _movingRowColumns = new();

    private void RegisterPagedColumnsInside(IElement columns) {
        for (IElement? parent = columns; parent != null; parent = parent.ParentElement) {
            ChargeLayoutOperation("column region owners");
            if (!_pagedColumnsInside.TryGetValue(parent, out List<IElement>? inside)) _pagedColumnsInside.Add(parent, inside = new());
            inside.Add(columns);
        }
    }

    private IReadOnlyList<IElement> PagedColumnsInside(IElement? element) =>
        element != null && _pagedColumnsInside.TryGetValue(element, out List<IElement>? inside) ? inside : Array.Empty<IElement>();

    private bool IsOpenColumnRegion(IElement columns) => !_pagedColumnContexts.ContainsKey(columns) && !_retainedSourceColumnRegions.Contains(columns);

    /// <summary>Whether a flex or grid row around the columns passes the ends of the pages on to them.</summary>
    private bool TakesPagesFromRow(IElement columns) {
        if (_parallelRegions.Count == 0) return false;
        for (IElement? parent = columns.ParentElement; parent != null; parent = parent.ParentElement) {
            ChargeLayoutOperation("rows around columns");
            if (_projectedParallelRegions.ContainsKey(parent) || IsOpenParallelRegion(parent)) return true;
        }
        return false;
    }

    private bool HoldsSequentialColumns(IElement? item) => PagedColumnsInside(item).Any(columns => _pagedColumnContexts.ContainsKey(columns)
        && _layoutStyles.TryGetValue(columns, out HtmlRenderBoxStyle? style) && style.ColumnFill == "auto");

    /// <summary>Lets the pages divide the columns in an element again, for another place.</summary>
    private void ReopenColumnRegions(IElement element) {
        bool changed = false;
        foreach (IElement columns in PagedColumnsInside(element)) {
            if (!_pagedColumnContexts.Remove(columns) & !_retainedSourceColumnRegions.Remove(columns)) continue;
            changed = true;
            AddPendingColumnRegion(columns);
        }
        if (!changed) return;
        ForgetColumnSiblings();
        ClearNestedMeasurements();
    }

    /// <summary>Finds the first columns in an item that the rest of the page divides.</summary>
    private IElement? FindItemColumns(IElement item, HtmlRenderFlowBlock block, double offset, double available, out double contentStart) {
        contentStart = 0D;
        IElement? target = null;
        double first = double.PositiveInfinity;
        foreach (IElement columns in PagedColumnsInside(item)) {
            CheckCancellation();
            ChargeLayoutOperation("columns in parallel item");
            if (!IsOpenColumnRegion(columns) || TakesPagesFromInnerRow(columns, item)
                || !TryResolveParallelContentStart(columns, item, out double content)) continue;
            double start = content - LeadingEdges(columns);
            if (start >= first || start < offset - 0.0001D || content >= offset + available - 0.0001D
                || !_columnPageBreakRegions.Contains(columns) && start + _pagedColumnRegions[columns].PagedPaintExtent <= offset + available + 0.0001D
                // A page break before the columns decides first where they start.
                || TryGetNextForcedBreak(block.ForcedBreaks, offset, out HtmlRenderForcedBreak? cut) && cut!.Offset <= start + 0.0001D) continue;
            target = columns;
            first = start;
            contentStart = content;
        }
        return target;
    }

    private bool TakesPagesFromInnerRow(IElement columns, IElement item) {
        for (IElement? parent = columns; parent != null && !ReferenceEquals(parent, item); parent = parent.ParentElement)
            if (!ReferenceEquals(parent, columns) && (_projectedParallelRegions.ContainsKey(parent) || IsOpenParallelRegion(parent))) return true;
        return !ReferenceEquals(columns, item) && IsOpenParallelRegion(item);
    }

    /// <summary>Lays out an item again with the pages that its columns reach from their place on.</summary>
    private HtmlRenderFlowBlock DivideItemColumns(IElement columns, double contentPlace, ParallelPage page, Func<HtmlRenderFlowBlock> layout) {
        HtmlRenderFlowBlock source = _pagedColumnRegions[columns];
        var attempt = new ColumnPaginationAttempt(columns, page.Number, page.Geometry, page.Height, page.Name,
            new PagedFloatBoundary(page.End - contentPlace, page.Height, page.Start - contentPlace), source.UnfragmentedHeight ?? source.Height) { KeepsWidth = true };
        (ColumnPaginationAttempt? outerAttempt, IElement? outerTarget) = (_columnPaginationAttempt, _parallelRelayoutTarget);
        _columnPaginationAttempt = attempt;
        _parallelRelayoutTarget = columns;
        MarkColumnHolders(columns, _pagedColumnHolders);
        ClearNestedMeasurements();
        try {
            return layout();
        } finally {
            _columnPaginationAttempt = outerAttempt;
            _parallelRelayoutTarget = outerTarget;
            if (attempt.Context != null) _pagedColumnContexts[columns] = attempt.Context;
            else {
                _retainedSourceColumnRegions.Add(columns);
                if (_columnPageBreakRegions.Contains(columns)) ReportColumnPageBreaks(columns);
            }
            ClearNestedMeasurements();
        }
    }
}
