using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Qualifies ordinary outer column flows for physical-page planning.</summary>
    private bool CanPaginateColumnRegion(IElement element, HtmlRenderBoxStyle style) =>
        (style.ColumnFill == "auto" || !style.MaxHeight.HasValue)
        && CanUseOuterColumnPageFlow(element, style, reportsMovingAlignment: style.ColumnFill == "auto");

    /// <summary>
    /// Ends the columns of the last page at the same height. The pages before it are full, because their content
    /// continues on the next page.
    /// </summary>
    private MultiColumnPlan BalanceLastColumnBand(IReadOnlyList<HtmlRenderFlowBlock> blocks, MultiColumnPlan plan,
        ColumnPageBands pageBands, int count, Func<MultiColumnPlan> rebuild) {
        int band = pageBands.BandForColumn(plan.ColumnCount - 1);
        int firstColumn = band * count;
        int columns = firstColumn + count;
        if (count <= 1 || plan.ColumnCount > columns) return plan;
        MultiColumnFragment[] last = plan.Fragments.Where(fragment => fragment.Column >= firstColumn).ToArray();
        double full = pageBands.Height(firstColumn);
        double smallest = Math.Min(full, last.Sum(fragment => fragment.Height) / count);
        // A positioned box that the page cannot hold fills its columns.
        IReadOnlyList<(HtmlRenderFlowBlock Block, double Extent)> positioned = ResolveContinuedColumnBoxes(blocks);
        Func<MultiColumnPlan> fill = rebuild;
        // Only the last page changes, so the search starts with the block that reaches it. Notes, figures and forced
        // breaks depend on what is above.
        if (last.Length > 0 && _footnoteEntries.Count == 0 && _columnEdgeFloatEntries.Count == 0
            && ResolveColumnFlowBreaks(blocks).Forced.Count == 0) {
            HtmlRenderFlowBlock block = last[0].Block;
            MultiColumnFragment entry = plan.Fragments.First(fragment => ReferenceEquals(fragment.Block, block));
            int firstBlock = 0;
            while (!ReferenceEquals(blocks[firstBlock], block)) firstBlock++;
            fill = () => BuildMultiColumnPlan(blocks, full, int.MaxValue, throwOnLimit: true, pageBands: pageBands,
                balanceVisibleOverflow: true, initialColumn: entry.Column, initialY: entry.Y, firstBlock: firstBlock);
        }
        // A height that is too small needs columns on a page that the result does not have.
        pageBands.IgnoresLaterPages = true;
        try {
            MultiColumnPlan result = Search(fill);
            return Fits(result, pageBands.Height(firstColumn)) ? result : Search(rebuild);
        } finally {
            pageBands.IgnoresLaterPages = false;
        }

        MultiColumnPlan Search(Func<MultiColumnPlan> build) {
            double lower = smallest;
            double upper = full;
            for (int iteration = 0; iteration < 24 && upper - lower > 0.0001D; iteration++) {
                double candidate = (lower + upper) / 2D;
                pageBands.BalanceBand(band, candidate);
                if (Fits(build(), candidate)) upper = candidate;
                else lower = candidate;
            }
            pageBands.BalanceBand(band, upper);
            MultiColumnPlan found = rebuild();
            // The search ends near the height of the content. What follows needs the exact one to fill its own page.
            double exact = found.Fragments.Where(fragment => fragment.Column >= firstColumn)
                .Select(fragment => fragment.Y + ColumnFragmentExtent(fragment)).DefaultIfEmpty(0D).Max();
            if (exact == upper || Math.Abs(exact - upper) > 0.001D) return found;
            pageBands.BalanceBand(band, exact);
            return rebuild();
        }
        bool Fits(MultiColumnPlan candidate, double height) => candidate.ColumnCount <= columns
            && candidate.Fragments.All(fragment => fragment.Column < firstColumn
                || fragment.Y + ColumnFragmentExtent(fragment) <= height + 0.0001D)
            && FitsContinuedColumnBoxes(candidate, positioned, height, columns, pageBands);
    }

    private double ColumnFragmentExtent(MultiColumnFragment fragment) =>
        fragment.Start <= 0.0001D && fragment.End >= fragment.Block.Height - 0.0001D
            ? ResolveColumnInFlowExtent(fragment.Block) : fragment.Height + fragment.Below;

    private void ReportMovingColumns(IElement columns) => _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.PagePseudoGeometryPending,
        "Multi-column pagination retains its source layout inside a container whose vertical alignment can move when column height changes.",
        OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(columns));

    /// <summary>Checks the shared source and ancestor assumptions for outer page flow.</summary>
    private bool CanUseOuterColumnPageFlow(IElement element, HtmlRenderBoxStyle style, bool reportsMovingAlignment = true) {
        if (_options.Mode != HtmlRenderMode.Paged || _activeColumnOwner != null
            || style.WritingMode != "horizontal-tb"
            || (style.OverflowX != "visible" || style.OverflowY != "visible") && HasBoundedHeight(style)
            || EstablishesTransformedContainingBlock(style)) return false;
        HtmlRenderBoxStyle childStyle = style;
        bool moves = false;
        for (IElement? parent = element.ParentElement; parent != null; parent = parent.ParentElement) {
            if (!_layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? ancestor)) continue;
            if (ancestor.WritingMode != "horizontal-tb" || ancestor.OverflowY != "visible" && HasBoundedHeight(ancestor)
                || EstablishesTransformedContainingBlock(ancestor)) return false;
            bool columnFlex = (ancestor.Display == "flex" || ancestor.Display == "inline-flex")
                && (ancestor.FlexDirection == "column" || ancestor.FlexDirection == "column-reverse");
            bool flexOrGrid = ancestor.Display == "flex" || ancestor.Display == "inline-flex"
                || ancestor.Display == "grid" || ancestor.Display == "inline-grid";
            string alignment = columnFlex ? ancestor.JustifyContent
                : ResolveFlexAlignment(childStyle.AlignSelf, ancestor.AlignItems);
            bool startsAtStableEdge = alignment == "normal" || alignment == "start" || alignment == "flex-start"
                || !columnFlex && alignment == "stretch";
            if (flexOrGrid && (childStyle.MarginTopAuto || childStyle.MarginBottomAuto
                || columnFlex && (ancestor.FlexDirection != "column" || ancestor.FlexWrap != "nowrap")
                || !startsAtStableEdge)) {
                // Rows that divide their items keep the places of these. The columns can follow their pages there.
                if (!columnFlex && parent.Children.Length > 1) {
                    moves = true;
                    childStyle = ancestor;
                    continue;
                }
                if (reportsMovingAlignment) ReportMovingColumns(element);
                return false;
            }
            childStyle = ancestor;
        }
        if (moves) _movingRowColumns.Add(element); else _movingRowColumns.Remove(element);
        return true;
    }

    private ColumnPageBands? ResolveColumnPageBands(IElement element, double width, double? declaredHeight, int requestedCount) {
        ColumnPaginationContext? context;
        if (!_pagedColumnContexts.TryGetValue(element, out context)) {
            ColumnPaginationAttempt? attempt = _columnPaginationAttempt;
            if (attempt == null || !ReferenceEquals(attempt.Element, element)
                || attempt.Boundary.RemainingHeight <= 0.0001D || attempt.Boundary.FragmentStart > 0.0001D) return null;
            context = new ColumnPaginationContext(attempt.Boundary, attempt.PageNumber, attempt.Geometry,
                attempt.PageHeight, width, attempt.PageName, attempt.UnfragmentedHeight) { KeepsWidth = attempt.KeepsWidth };
        }
        // Short fixed-height sets retain their established overflow contract.
        // Their inline overflow is independent of the physical page fragment.
        bool intrinsicAllocation = _layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? style)
            && style.IntrinsicColumnHeightAllocation;
        // A page break takes its content to another page, whatever the height of the box.
        bool pageBreaks = _columnPageBreakRegions.Contains(element);
        if (Math.Abs(context.Width - width) > 0.0001D
            || !intrinsicAllocation && !pageBreaks && declaredHeight.HasValue && declaredHeight.Value < context.PageHeight - 0.0001D) return null;
        if (_columnEdgeFloatEntries.Values.Any(entry => ReferenceEquals(entry.Owner, element)
            && entry.Body.Height >= context.PageHeight - 0.0001D)) return null;
        bool reservations = _footnoteEntries.Values.Any(entry => ReferenceEquals(entry.ColumnOwner, element))
            || _columnEdgeFloatEntries.Values.Any(entry => ReferenceEquals(entry.Owner, element));
        return new ColumnPageBands(this, context, requestedCount,
            !intrinsicAllocation && !reservations && !pageBreaks ? declaredHeight : null,
            pageBreaks && !intrinsicAllocation ? declaredHeight : null);
    }

    /// <summary>
    /// Separates logical column capacity from the mapped block advance. Two
    /// columns consume two source slices but share one physical page band.
    /// </summary>
    private sealed class ColumnPageBands {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly int _count;
        private readonly double? _declaredExtent;
        private readonly double _maximumHeight;
        private readonly HashSet<int> _validated = new();
        private int _balancedBand = -1;
        private double _balancedHeight;

        internal ColumnPageBands(HtmlRenderLayoutEngine engine, ColumnPaginationContext context, int count,
            double? declaredExtent = null, double? maximumHeight = null) {
            _engine = engine;
            Context = context;
            _count = count;
            _declaredExtent = declaredExtent;
            _maximumHeight = maximumHeight ?? double.PositiveInfinity;
            FirstHeight = Math.Min(context.PageHeight, context.Boundary.RemainingHeight);
        }

        /// <summary>The bands of columns inside other columns, which end where the columns around them end.</summary>
        internal ColumnPageBands(HtmlRenderLayoutEngine engine, NestedColumnFlow nested, int count) {
            _engine = engine;
            Context = null!;
            Nested = nested;
            _count = count;
            _maximumHeight = double.PositiveInfinity;
            FirstHeight = nested.FirstHeight;
        }

        // Where each band starts, and the heights of the pages after the first one.
        private readonly List<double> _starts = new() { 0D };
        private readonly Dictionary<int, double> _pageHeights = new();
        internal NestedColumnFlow? Nested { get; }
        internal ColumnPaginationContext Context { get; }
        internal double FirstHeight { get; private set; }
        internal double FreshHeight => Nested?.Height(1) ?? BandHeight(1);
        /// <summary>Whether the first columns have less room than their page.</summary>
        internal bool StartsBelowPageTop => FirstHeight < (Nested?.Height(1) ?? Context.PageHeight) - 0.0001D;
        internal bool DeferredFirstBand { get; private set; }
        /// <summary>Whether pages after the balanced one are left alone while its height is searched.</summary>
        internal bool IgnoresLaterPages { get; set; }

        internal void DeferFirstBand() {
            FirstHeight = FreshHeight;
            DeferredFirstBand = true;
            _starts.RemoveRange(1, _starts.Count - 1);
            _pageHeights.Clear();
            _lastBand = null;
            _validated.Clear();
        }

        /// <summary>Ends the columns of the last page at a height below the end of the page.</summary>
        internal void BalanceBand(int band, double height) {
            _balancedBand = band;
            _balancedHeight = height;
        }

        /// <summary>Gives the balanced page more height while it is below the height of the page.</summary>
        internal bool GrowBalancedBand(double factor) {
            if (_balancedBand < 0 || _balancedHeight * factor >= BandHeight(_balancedBand) - 0.0001D) return false;
            _balancedHeight *= factor;
            return true;
        }

        internal double Height(int column) {
            ValidateBand(BandForColumn(column));
            return PlannedHeight(column);
        }

        /// <summary>The height of a column that the content may not reach, so that its page does not have to exist.</summary>
        internal double PlannedHeight(int column) {
            int band = BandForColumn(column);
            double physical = Math.Min(_maximumHeight, BandHeight(band));
            if (band == _balancedBand) physical = Math.Min(physical, _balancedHeight);
            return _declaredExtent.HasValue
                ? Math.Max(0.01D, Math.Min(physical, _declaredExtent.Value - Start(band))) : physical;
        }

        /// <summary>The height of a band on its page, whatever its content needs.</summary>
        private double BandHeight(int band) {
            if (band == 0) return FirstHeight;
            if (Nested != null) return Nested.Height(band + (DeferredFirstBand ? 1 : 0));
            if (_pageHeights.TryGetValue(band, out double height)) return height;
            // Pages behind the limit are never reached.
            int page = PageNumber(band);
            height = page > _engine._options.MaxPages ? Context.PageHeight : _engine.ColumnPageHeight(page, Context.PageName);
            _pageHeights.Add(band, height);
            return height;
        }

        private int PageNumber(int band) => Context.PageNumber + band + (DeferredFirstBand ? 1 : 0);

        private double? _lastBand;
        private double LastBand => _lastBand ??= _declaredExtent.HasValue ? BandAt(_declaredExtent.Value) : double.PositiveInfinity;

        /// <summary>The band that a height from the top of the columns ends in.</summary>
        private int BandAt(double height) {
            int band = 0;
            for (double end = FirstHeight; end < height - 0.0001D && band < _engine._options.MaxPages; end += BandHeight(band)) {
                _engine.ChargeLayoutOperation("column page bands");
                band++;
            }
            return band;
        }

        internal int BandForColumn(int column) => (int)Math.Min(column / _count, LastBand);
        internal int NextPageColumn(int column) => (BandForColumn(column) + 1) * _count;

        /// <summary>The first column after a page break. A break to a left or right page can leave one page empty.</summary>
        internal int NextPageColumn(int column, HtmlPageBreakTarget target) {
            int next = NextPageColumn(column);
            // The columns that are left on the page around a nested set stay empty.
            if (Nested != null) return (Nested.NextPage(BandForColumn(column) + (DeferredFirstBand ? 1 : 0), target) - (DeferredFirstBand ? 1 : 0)) * _count;
            int page = Context.PageNumber + next / _count + (DeferredFirstBand ? 1 : 0) + _engine._options.PageNumberOffset;
            return target == HtmlPageBreakTarget.Left && page % 2 != 0 || target == HtmlPageBreakTarget.Right && page % 2 == 0
                ? next + _count : next;
        }

        /// <summary>Whether a box fits the columns of a whole page, but not those that are left from here.</summary>
        internal bool MovesToNextPage(int column, bool hasContentAbove, double available, double height) {
            int band = BandForColumn(column);
            if (band >= LastBand || ColumnInBand(column) == 0 && !hasContentAbove
                && (band > 0 || !StartsBelowPageTop)) return false;
            double rest = available + (_count - 1 - ColumnInBand(column)) * Height(column);
            return height > rest + 0.0001D && height <= _count * BandHeight(band + 1) + 0.0001D;
        }

        internal bool EndsPage(int column) => ColumnInBand(column) == _count - 1 && (Nested == null || Nested.EndsPage(BandForColumn(column)));

        internal int ColumnInBand(int column) => column - BandForColumn(column) * _count;

        internal double Start(int band) {
            band = (int)Math.Min(band, LastBand);
            while (_starts.Count <= band) _starts.Add(_starts[_starts.Count - 1] + BandHeight(_starts.Count - 1));
            return _starts[band];
        }

        // A finite final fragment has no later full-height column to defer to.
        // Oversized atomic content must still make progress in that fragment.
        internal double FreshHeightForColumn(int column) {
            int band = BandForColumn(column);
            // Content that starts a whole page has nothing above it that could stay there without it.
            double fresh = Nested != null ? FreshHeight : BandHeight(band == 0 && StartsBelowPageTop ? 1 : band);
            if (!_declaredExtent.HasValue) return fresh;
            double later = band < LastBand
                ? Math.Min(BandHeight(band + 1), _declaredExtent.Value - Start(band + 1)) : 0D;
            return Math.Max(Height(column), later);
        }

        // Entering another column consumes the preceding column's available
        // height, including line-fitting slack. Following siblings cannot use
        // that slack as though the column set ended at its final painted line.
        internal double MinimumBoxExtent(int columns) => ColumnInBand(columns - 1) > 0
            ? Start(BandForColumn(columns - 1)) + Height(columns - 1) : 0D;

        internal void ValidateExtent(double height) {
            int last = BandAt(height);
            for (int band = 0; band <= last; band++) ValidateBand(band);
        }

        private void ValidateBand(int band) {
            if (IgnoresLaterPages && band > _balancedBand || !_validated.Add(band)) return;
            _engine.CheckCancellation();
            _engine.ChargeLayoutOperation("column physical page geometry");
            if (Nested != null) return;
            if (PageNumber(band) > _engine._options.MaxPages)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxPages", _engine._options.MaxPages, message: "HTML rendering exceeded the configured maximum page count.");
        }
    }

    /// <summary>The room that the body has on a page.</summary>
    private double ColumnPageHeight(int pageNumber, string? pageName) =>
        ResolvePageBodyContentHeight(pageNumber, _pageRules.ResolveGeometry(pageNumber, pageName, _options));
}
