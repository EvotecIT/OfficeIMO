using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const int MaximumNestedColumnPasses = 32;
    // The columns whose content is being laid out. Null inside column sets between spanning boxes.
    private IElement? _columnFlowOwner;
    // Columns that stand directly in the flow of other columns, with their unbroken height.
    private readonly Dictionary<IElement, List<IElement>> _nestedColumnRegions = new();
    private readonly Dictionary<IElement, double> _nestedColumnHeights = new();
    private readonly Dictionary<IElement, NestedColumnFlow> _nestedColumnFlows = new();

    /// <summary>
    /// The columns around a nested set, from the one it starts in. The nested columns fill the rest of that column,
    /// and start again at the top of each following one.
    /// </summary>
    private sealed class NestedColumnFlow {
        internal NestedColumnFlow(int column, double firstHeight, Func<int, double> height,
            Func<int, HtmlPageBreakTarget, int> nextPage, Func<int, bool> endsPage) {
            Column = column;
            FirstHeight = firstHeight;
            _height = height;
            _nextPage = nextPage;
            _endsPage = endsPage;
        }

        private readonly Func<int, double> _height;
        private readonly Func<int, HtmlPageBreakTarget, int> _nextPage;
        private readonly Func<int, bool> _endsPage;
        internal int Column { get; }
        internal double FirstHeight { get; }
        internal double Height(int band) => band == 0 ? FirstHeight : _height(Column + band);
        internal int NextPage(int band, HtmlPageBreakTarget target) => _nextPage(Column + band, target) - Column;
        internal bool EndsPage(int band) => _endsPage(Column + band);
    }

    private void ResetNestedColumns() {
        _nestedColumnRegions.Clear();
        _nestedColumnHeights.Clear();
        _nestedColumnFlows.Clear();
        ResetColumnFloats();
    }

    /// <summary>Whether the columns can start again in each column around them, and registers them there.</summary>
    private bool RegisterNestedColumns(IElement element, HtmlRenderBoxStyle style) {
        if (_columnFlowOwner is not { } owner || _columnContentDepth == 0 || _columnContentDepth > 3
            || !ContinuesInNextColumn(style) || style.MaxHeight.HasValue
            || (style.AvoidBreakInsideScope & HtmlFragmentationScope.Column) != 0) return false;
        for (IElement? parent = element.ParentElement; !ReferenceEquals(parent, owner); parent = parent.ParentElement) {
            if (parent == null || !_layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? ancestor)) return false;
            if (ancestor.Display is not ("block" or "flow-root" or "list-item") || ancestor.Position != "static"
                || !ContinuesInNextColumn(ancestor)) return false;
        }
        if (!_nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)) _nestedColumnRegions.Add(owner, regions = new());
        if (!regions.Contains(element)) regions.Add(element);
        return true;

        static bool ContinuesInNextColumn(HtmlRenderBoxStyle box) => box.WritingMode == "horizontal-tb" && !box.ExplicitHeight.HasValue
            && box.OverflowX == "visible" && box.OverflowY == "visible" && !EstablishesTransformedContainingBlock(box);
    }

    private bool HasNestedPageBreaks(IElement owner) => _nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)
        && regions.Any(_columnPageBreakRegions.Contains);

    private void ForgetNestedColumnFlows(IElement owner) {
        if (!_nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)) return;
        _triedColumnRows.RemoveWhere(tried => regions.Contains(tried.Element));
        foreach (IElement region in regions) {
            _nestedColumnFlows.Remove(region);
            _columnFloatBands.Remove(region);
            ForgetColumnRows(region);
        }
    }

    /// <summary>
    /// Finds the columns that hold each nested set in the current plan. Returns whether any set has to be laid out again
    /// because it continues in another column than before, or starts at another height.
    /// </summary>
    private bool UpdateNestedColumnFlows(IElement owner, IReadOnlyList<HtmlRenderFlowBlock> children, MultiColumnPlan plan,
        double targetHeight, ColumnPageBands? pageBands) {
        if (!_nestedColumnRegions.TryGetValue(owner, out List<IElement>? regions)
            || !TryResolveColumnContentOrigin(owner, owner, out PositionedPoint top)) return false;
        var starts = new Dictionary<HtmlRenderFlowBlock, double>();
        double height = 0D;
        foreach (HtmlRenderFlowBlock child in children) {
            starts[child] = height;
            height += child.Height;
        }
        MultiColumnFragment[] fragments = plan.Fragments.Where(fragment => fragment.End > fragment.Start + 0.0001D).ToArray();
        double ColumnHeight(int column) => pageBands?.PlannedHeight(column) ?? targetHeight;
        bool changed = false;
        // What stands beside a float decides where its columns end, so the floats follow the other content.
        foreach (IElement region in regions.OrderBy(_columnFloatParts.ContainsKey).ToArray()) {
            CheckCancellation();
            ChargeLayoutOperation("nested column position");
            bool isFloat = _columnFloatParts.ContainsKey(region);
            if (isFloat && changed && regions.Any(other => !_columnFloatParts.ContainsKey(other))) {
                _columnFloatBands.Remove(region);
                continue;
            }
            double natural = 0D;
            double offset;
            if (isFloat) {
                if (!_columnFloatOffsets.TryGetValue(region, out offset)) continue;
            } else {
                if (!_columnRows.ContainsKey(region) && !_nestedColumnHeights.TryGetValue(region, out natural)
                    || !TryResolveColumnContentOrigin(region, owner, out PositionedPoint origin)) continue;
                offset = origin.Y - top.Y;
            }
            int low = 0, high = fragments.Length;
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                if (starts[fragments[middle].Block] + fragments[middle].Start <= offset + 0.0001D) low = middle + 1;
                else high = middle;
            }
            if (low == 0) continue;
            MultiColumnFragment holder = fragments[low - 1];
            double available = ColumnHeight(holder.Column) - holder.Y - (offset - starts[holder.Block] - holder.Start);
            if (isFloat) {
                changed |= UpdateColumnFloat(region, holder.Column, available, fragments, starts, plan.ColumnCount, ColumnHeight);
                continue;
            }
            if (_columnRows.ContainsKey(region)) {
                // Rows without a common place for a break can still start below the content before them, or in a column they skipped.
                double before = 0D;
                int first = holder.Column;
                if (low > 1 && Math.Abs(starts[holder.Block] + holder.Start - offset + LeadingEdges(region)) <= 0.0001D && fragments[low - 2] is var previous && previous.Column < holder.Column) {
                    first = previous.Column;
                    before = ColumnHeight(first) - previous.Y - previous.Height - LeadingEdges(region);
                }
                if (!UpdateColumnRows(region, owner, holder.Column, available, first, before, plan.ColumnCount, ColumnHeight)) continue;
                // The places of the content below and the columns of the floats follow from this one.
                foreach (IElement other in regions) _columnFloatBands.Remove(other);
                return true;
            }
            bool needed = available > 0.0001D && (natural > available + 0.0001D || pageBands != null && _columnPageBreakRegions.Contains(region));
            _nestedColumnFlows.TryGetValue(region, out NestedColumnFlow? known);
            if (!needed) {
                if (known == null) continue;
                _nestedColumnFlows.Remove(region);
                changed = true;
                continue;
            }
            if (known != null && known.Column == holder.Column && Math.Abs(known.FirstHeight - available) <= 0.001D
                && Math.Abs(known.Height(1) - ColumnHeight(holder.Column + 1)) <= 0.001D) continue;
            _nestedColumnFlows[region] = new NestedColumnFlow(holder.Column, available, ColumnHeight,
                (column, target) => pageBands?.NextPageColumn(column, target) ?? column + 1,
                column => pageBands?.EndsPage(column) == true);
            changed = true;
        }
        return changed;
    }

    /// <summary>
    /// Lays the content out again until each nested set ends where the columns around it end. The heights of the columns
    /// can grow for this, but the sets that do not settle keep their place, where the columns around them divide them.
    /// </summary>
    private MultiColumnPlan FitNestedColumns(IElement owner, MultiColumnPlan plan, int requestedCount, bool balanced,
        IReadOnlyList<HtmlRenderFlowBlock> children, double targetHeight, ColumnPageBands? pageBands,
        Func<IReadOnlyList<HtmlRenderFlowBlock>> layout, Func<IReadOnlyList<HtmlRenderFlowBlock>, double, MultiColumnPlan> build,
        Func<MultiColumnPlan, MultiColumnPlan> balance) {
        int columns = Math.Max(Math.Max(requestedCount, plan.ColumnCount), ColumnFloatNeeds(owner).Columns + 1);
        int lastBand = pageBands?.BandForColumn(plan.ColumnCount - 1) ?? 0;
        int balancing = balanced && pageBands != null ? 1 : 0;
        int passes = (_columnContentDepth == 0 ? MaximumNestedColumnPasses : MaximumNestedColumnPasses / 4)
            + 2 * _nestedColumnRegions[owner].Count(region => _columnRows.ContainsKey(region) || _columnFloatParts.ContainsKey(region));
        long passStart = _operationBudget.LayoutOperations, passCost = 0L;
        for (int pass = 0; pass < passes; pass++) {
            passCost = Math.Max(passCost, _operationBudget.LayoutOperations - passStart);
            passStart = _operationBudget.LayoutOperations;
            // The rest of the document needs its share of the layout operations.
            if (passStart + passCost > _options.MaxLayoutOperations * 3L / 4L) break;
            if (UpdateNestedColumnFlows(owner, children, plan, targetHeight, pageBands) || ReleaseUnplacedColumnFloats(owner)) {
                children = layout();
                plan = build(children, targetHeight);
                continue;
            }
            if (!balanced) return plan;
            if (pageBands == null) {
                if (plan.ColumnCount <= columns) return plan;
                // A little more room for the lines that nested columns leave empty at their ends.
                targetHeight *= 1D + 1D / 16D;
                plan = build(children, targetHeight);
            } else if (balancing == 1 && pageBands.BandForColumn(plan.ColumnCount - 1) > lastBand && pageBands.GrowBalancedBand(1D + 1D / 16D)) {
                plan = build(children, targetHeight);
            } else if (balancing == 1 && pageBands.BandForColumn(plan.ColumnCount - 1) > lastBand) {
                // Another page became the last one, so this one is full after all.
                balancing = 2;
                pageBands.BalanceBand(-1, 0D);
                plan = build(children, targetHeight);
            } else if (balancing == 2) {
                balancing = 0;
                plan = balance(plan);
            } else return plan;
        }
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
            "Some columns inside other columns did not find a stable place and keep an approximate one.",
            OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(owner), "nested columns");
        // Rows divided for other columns than their own would repeat their headers in the wrong place.
        if (ReleaseUnplacedColumnFloats(owner) | ReleaseColumnRows(owner)) plan = build(layout(), targetHeight);
        // Without their rows, floats that held these can have registered only now.
        if (ReleaseUnplacedColumnFloats(owner)) plan = build(layout(), targetHeight);
        return plan;
    }
}
