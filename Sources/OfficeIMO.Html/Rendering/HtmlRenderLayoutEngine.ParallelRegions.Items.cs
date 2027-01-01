using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>
    /// Divides the items of a region at the pages they reach. Returns the new place of each row and the divided items,
    /// or nothing when the region starts on the next page. The items keep their width on pages of another width.
    /// </summary>
    private DividedParallelRegion? DivideParallelItems(IElement element) {
        if (!_parallelRegionContexts.TryGetValue(element, out ParallelRegionContext? context)
            || !_parallelRegions.TryGetValue(element, out ParallelRegion? region)) return null;
        var pages = new ParallelPages(this, context);
        IReadOnlyList<ParallelRow> rows = region.Rows;
        ILookup<int, int> startingItems = Enumerable.Range(0, region.Items.Count).ToLookup(index => region.Items[index].Row);
        ILookup<int, int> endingItems = Enumerable.Range(0, region.Items.Count).ToLookup(index => region.Items[index].EndRow - 1);
        // The subgrids that span each row and start above it.
        ILookup<int, int> sharedItems = Enumerable.Range(0, region.Items.Count).Where(index => IsRowSubgrid(region.Items[index].Element))
            .SelectMany(index => Enumerable.Range(region.Items[index].Row + 1, region.Items[index].EndRow - region.Items[index].Row - 1).Select(row => (row, index)))
            .ToLookup(entry => entry.row, entry => entry.index);
        HtmlPageBreakTarget[] breaks = ResolveParallelRowBreaks(region);
        var starts = new double[rows.Count];
        var ends = new double[rows.Count];
        var divided = new DividedParallelItem[region.Items.Count];
        double previousEnd = 0D;
        ForgetSubgridRowExtras(region);
        bool shrinks = false;
        for (int row = 0; row < rows.Count; row++) {
            CheckCancellation();
            ChargeLayoutOperation("parallel row page planning");
            double start = row == 0 ? rows[0].Start : previousEnd + rows[row].Start - rows[row - 1].Start - rows[row - 1].Size;
            if (row > 0 && breaks[row] != HtmlPageBreakTarget.None) {
                start = pages.After(previousEnd, breaks[row]).Start;
            } else if (row > 0 && region.DropsGapsAtPageTop && pages.At(start).Index > pages.At(previousEnd, endsHere: true).Index) {
                start = pages.At(start).Start;
            }
            ParallelPage page = pages.At(start);
            bool canMove = row > 0 ? start > page.Start + 0.0001D : context.CanMove;
            if (canMove && !CanStartParallelRow(region, row, startingItems[row], start, page, breaks[row + 1])) {
                if (row == 0) {
                    // The page before has no room for the first content, so the whole region goes to the next one.
                    _movedParallelRegions[element] = page.Number;
                    return null;
                }
                start = pages.After(start, HtmlPageBreakTarget.Page).Start;
            }
            if (sharedItems[row].Any()) {
                AlignSharedRows(start);
                // When a subgrid starts the row on the next page, the row starts there in all of them.
                double lowest = sharedItems[row].Max(index => SharedRowPlace(region, region.Items[index], divided[index], row) ?? start);
                if (lowest > start + 0.01D) AlignSharedRows(start = lowest);
            }
            starts[row] = start;

            void AlignSharedRows(double place) {
                foreach (int index in sharedItems[row]) divided[index] = AlignSharedRow(region, region.Items[index], divided[index], row, place, pages);
            }

            foreach (int index in startingItems[row]) {
                if (DivideParallelItem(region.Items[index], start + region.Items[index].Offset, pages) is not { } item) return Reject();
                divided[index] = item;
            }
            // Columns that are filled one after the other were one long column before the pages divided them.
            // Grid rows keep that height, as in browsers, but flex lines end with their items.
            bool isShorter = _layoutStyles[element].Display is "flex" or "inline-flex" && !rows[row].IsFixed && !_layoutStyles[element].MinHeight.HasValue && endingItems[row].Any()
                && endingItems[row].All(index => region.Items[index].Row == row)
                && endingItems[row].Any(index => HoldsSequentialColumns(region.Items[index].Element));
            shrinks |= isShorter;
            double end = isShorter ? start : start + rows[row].Size;
            if (!rows[row].IsFixed) {
                foreach (int index in endingItems[row]) end = Math.Max(end, divided[index].Start + divided[index].Height);
            }
            if (row + 1 < rows.Count) {
                double gap = rows[row + 1].Start - rows[row].Start - rows[row].Size;
                foreach (int index in sharedItems[row + 1])
                    if (EarliestSharedRowPlace(region, region.Items[index], divided[index], row + 1) is { } place) end = Math.Max(end, place - gap);
            }
            foreach (int index in endingItems[row]) {
                if (FillParallelRow(region.Items[index], divided[index], end, pages) is { } filled) divided[index] = filled;
            }
            ends[row] = previousEnd = end;
        }
        ForgetSubgridRowExtras(region);
        foreach (DividedParallelItem item in divided) item.ReportLosses(this);
        double extent = Math.Max(previousEnd, divided.Max(item => item.Start + item.Block.PagedPaintExtent));
        return new DividedParallelRegion(starts, ends, divided.Select(item => item.Block).ToArray(), pages.EndsBefore(extent), breaks[0], breaks[rows.Count]) { Shrinks = shrinks };

        DividedParallelRegion? Reject() {
            ForgetSubgridRowExtras(region);
            // Regions inside were divided for places that no longer apply.
            ForgetColumnSiblings();
            ForgetNestedParallelRegions(element);
            return null;
        }
    }

    private HtmlPageBreakTarget[] ResolveParallelRowBreaks(ParallelRegion region) {
        var before = new HtmlPageBreakTarget[region.Rows.Count + 1];
        var after = new HtmlPageBreakTarget[region.Rows.Count + 1];
        foreach (ParallelItem item in region.Items) {
            Request(before, item.Row, item.Block.BreakBefore);
            Request(after, item.EndRow, item.Block.BreakAfter);
            foreach (HtmlRenderForcedBreak cut in item.Block.ForcedBreaks) {
                ChargeLayoutOperation("parallel row page breaks");
                if (cut.Edge == HtmlRenderBreakEdge.Leading) Request(before, item.Row, cut.Target);
                else if (cut.Edge == HtmlRenderBreakEdge.Trailing) Request(after, item.EndRow, cut.Target);
            }
        }
        // The page side that the lower row asks for wins over the one after the upper row.
        return after.Zip(before, Combine).ToArray();

        static void Request(HtmlPageBreakTarget[] requests, int row, HtmlPageBreakTarget target) => requests[row] = Combine(requests[row], target);

        static HtmlPageBreakTarget Combine(HtmlPageBreakTarget earlier, HtmlPageBreakTarget later) =>
            IsForcedPageBreak(later) ? CombineForcedPageTargets(earlier, later) : earlier;
    }

    private static bool IsMoved(HtmlComputedStyle computed, string property) =>
        computed.GetValue(property).Trim() is { Length: > 0 } value && !value.Equals("none", StringComparison.OrdinalIgnoreCase);

    /// <summary>An item with the content that overflows it. A break above an image that a transform moved keeps the image whole.</summary>
    private HtmlRenderFlowBlock PageParallelItem(HtmlRenderFlowBlock block) {
        if (_options.Mode != HtmlRenderMode.Paged) return block;
        block = block.ForPagination();
        if (!(_hasTransforms ??= _computedStyles.Elements.Values.Any(computed => IsMoved(computed, "transform") || IsMoved(computed, "translate")))) return block;
        List<ParallelBounds>? moved = null;
        foreach (ParallelBounds image in ParallelPaintBounds(block.Visuals, imagesOnly: true)) {
            int next = UpperBound(block.BreakOffsets, image.Top + 0.0001D);
            if (image.Bottom > block.Height + 0.0001D || next < block.BreakOffsets.Count && block.BreakOffsets[next] < image.Bottom - 0.0001D) (moved ??= new()).Add(image);
        }
        if (moved == null) return block;
        return block.WithVisuals(block.Visuals, height: Math.Max(block.Height, moved.Max(image => image.Bottom)),
            breakOffsets: block.BreakOffsets.Concat(moved.Select(image => image.Top))
                .Where(offset => !moved.Any(image => offset > image.Top + 0.0001D && offset < image.Bottom - 0.0001D)).ToArray(),
            avoidBreakRanges: block.AvoidBreakRanges.Concat(moved.Where(image => image.Bottom > 0.0001D)
                .Select(image => new HtmlRenderAvoidBreakRange(Math.Max(0D, image.Top), image.Bottom, Scope: HtmlFragmentationScope.Page))).ToArray());
    }

    /// <summary>Whether every item that starts on this page has room for its first content, and the rows it stays with do.</summary>
    private bool CanStartParallelRow(ParallelRegion region, int row, IEnumerable<int> items, double start, ParallelPage page, HtmlPageBreakTarget breakAfter) {
        double source = region.Rows[row].Start;
        // A forced break after the row wins over keeping it with the next one.
        if (breakAfter == HtmlPageBreakTarget.None) foreach (HtmlRenderAvoidBreakRange keep in region.Keeps) {
            ChargeLayoutOperation("parallel rows kept together");
            if ((keep.Scope & HtmlFragmentationScope.Page) != 0 && Math.Abs(keep.Start - source) <= 0.0001D && keep.End - keep.Start <= page.Height + 0.0001D
                && start + keep.End - keep.Start > page.End + 0.0001D) return false;
        }
        return items.All(index => CanStartParallelItem(region.Items[index], start + region.Items[index].Offset, page));
    }

    private bool CanStartParallelItem(ParallelItem item, double start, ParallelPage page) {
        double available = page.End - start;
        ChargeLayoutOperation("parallel item page start");
        // Pages can divide the empty end of an item anywhere.
        if (available <= 0.0001D || item.Block.Height <= available + 0.0001D
            || !item.Block.AvoidBreakInside && LastAtomicParallelVisualBottom(item.Block.Visuals) <= available + 0.0001D) return true;
        if (item.Block.AvoidBreakInside && item.Block.Height <= page.Height + 0.0001D) return false;
        if (PlanPagedFragment(item.Block, 0D, available, page.Height, canForceFragment: false, startsPage: false) is { } fragment
            && fragment.End > 0.0001D) return true;
        // Columns are filled again for the page.
        if (item.Element != null && PagedColumnsInside(item.Element).Any(columns => IsOpenColumnRegion(columns)
            && _pagedColumnRegions[columns].FirstColumnContentExtent is { } extent && TryResolveParallelContentStart(columns, item.Element, out double top)
            && top - LeadingEdges(columns) + extent <= available + 0.0001D)) return true;
        // The rows of a region inside the item have no common place for a break, but their items can have their own.
        return item.Element != null && _parallelRegionsInside.TryGetValue(item.Element, out List<IElement>? inside)
            && inside.Any(nested => IsOpenParallelRegion(nested) && TryResolveParallelContentStart(nested, item.Element, out double top)
                && top < available - 0.0001D && _parallelRegions[nested] is var region
                && region.Items.Where(child => child.Row == 0).All(child => CanStartParallelItem(child, start + top + child.Offset, page)));
    }

    /// <summary>Divides one item at the pages it reaches from its place on. Null when it cannot advance.</summary>
    private DividedParallelItem? DivideParallelItem(ParallelItem item, double start, ParallelPages pages) {
        ParallelPage page = pages.At(start);
        // An item that its page holds completely stays as it is.
        if (item.Block.Height <= page.End - start + 0.0001D && !HasInteriorPageBreak(item.Block)
            // The page breaks between boxes in columns show only when the pages divide them.
            && !PagedColumnsInside(item.Element).Any(columns => _columnPageBreakRegions.Contains(columns) && IsOpenColumnRegion(columns))
            && !(item.Element != null && _subgridRowExtras.ContainsKey(item.Element)))
            return new DividedParallelItem(start, item.Height, ParallelItemBlock(item.Block, item.Block.Visuals, item.Height, item.Block.Height, item.Block.RunningStringAssignments)) { Pages = new[] { (page, 0) } };
        HtmlRenderBoxStyle style = NaturalParallelStyle(item);
        DividedParallelItem? divided = DivideParallelItem(item, style, start, pages, null);
        if (divided == null || !HasFixedParallelHeight(item.Style)) return divided;
        // A box with its own height keeps it. The pages take its repeated groups and the room they leave from the empty end.
        // Other limits let it grow with its divided content.
        double height = item.Height;
        if (!item.Style.ExplicitHeight.HasValue && item.Style.OverflowY == "visible") {
            height = Math.Max(height, ReferenceEquals(style, item.Style) && !item.Style.AspectRatio.HasValue
                ? divided.PlaceOf(divided.SourceContentEnd) + item.Style.MarginBottom + item.Style.BorderBottomWidth + item.Style.PaddingBottom : divided.Height);
            if (item.Style.MaxHeight is { } maximum)
                height = Math.Max(item.Height, Math.Min(height, maximum + item.Style.MarginTop + item.Style.MarginBottom + (item.Style.BorderBox ? 0D : item.Style.VerticalInsets)));
        }
        // Cloned edges at the pages come on top of the height, as they do for blocks.
        double source = divided.SourceAt(height + divided.ClonedEdges);
        if (item.Style.OverflowY == "visible" && Math.Abs(source - divided.FlowHeight) > 0.0001D
            && DivideParallelItem(item, WithParallelHeight(item.Style, source, source >= divided.FlowHeight), start, pages, divided) is { } sized) divided = sized;
        return divided.WithHeight(height + divided.ClonedEdges);
    }

    private static bool HasFixedParallelHeight(HtmlRenderBoxStyle style) => !style.AutoHeightLayoutStretch
        && (style.ExplicitHeight.HasValue || style.MaxHeight.HasValue || style.MinHeight.HasValue || style.AspectRatio.HasValue);

    private HtmlRenderBoxStyle WithParallelHeight(HtmlRenderBoxStyle style, double outerHeight, bool holdsContent) {
        style = style.Clone();
        style.ExplicitHeight = Math.Max(0.01D, outerHeight - style.MarginTop - style.MarginBottom - (style.BorderBox ? 0D : style.VerticalInsets));
        style.MinHeight = style.MaxHeight = style.AspectRatio = null;
        style.AutoHeightLayoutStretch = holdsContent;
        if (holdsContent && HasMultiColumnLayout(style)) style.IntrinsicColumnHeightAllocation = true;
        return style;
    }

    /// <summary>Repeated headers and footers make a row taller. Stretched items follow, so that their backgrounds reach its end.</summary>
    private DividedParallelItem? FillParallelRow(ParallelItem item, DividedParallelItem divided, double end, ParallelPages pages) {
        // The boxes in a subgrid are stretched here, once the places of its rows are known.
        if (end - divided.Start - divided.Height <= 0.0001D && !(divided.Source != null && IsRowSubgrid(item.Element)) || !item.Style.AutoHeightLayoutStretch || !item.Style.ExplicitHeight.HasValue
            // More height would move the rows of a table that is the item itself.
            || item.Style.Display is "table" or "inline-table") return null;
        DividedParallelItem? natural = divided.Source != null ? divided : DivideParallelItem(item, NaturalParallelStyle(item), divided.Start, pages, null);
        if (natural == null) return null;
        HtmlRenderBoxStyle filledStyle = WithParallelHeight(item.Style, natural.SourceAt(end - natural.Start), holdsContent: true);
        double[] places = NestedParallelPlaces(item);
        DividedParallelItem? filled = DivideParallelItem(item, filledStyle, natural.Start, pages, natural);
        if (filled != null && filled.ClonedEdges > natural.ClonedEdges + 0.0001D) {
            // The edges of cloned boxes on the added pages are part of the row's height.
            filledStyle = WithParallelHeight(item.Style, natural.SourceAt(end - natural.Start) - filled.ClonedEdges + natural.ClonedEdges, holdsContent: true);
            filled = DivideParallelItem(item, filledStyle, natural.Start, pages, natural);
        }
        if (filled == null || places.Length == 0 || NestedParallelPlaces(item).Zip(places, (after, before) => Math.Abs(after - before) <= 0.0001D).All(same => same)) return filled;
        // The height moved rows inside the item, for example centered ones, so their pages end elsewhere.
        ForgetNestedParallelRegions(item.Element!);
        filled = DivideParallelItem(item, filledStyle, natural.Start, pages, null);
        if (filled != null && filled.Start + filled.Height <= end + 0.0001D) return filled;
        ForgetNestedParallelRegions(item.Element!);
        return DivideParallelItem(item, NaturalParallelStyle(item), natural.Start, pages, null);
    }

    private double[] NestedParallelPlaces(ParallelItem item) =>
        item.Element == null ? Array.Empty<double>()
            : (_parallelRegionsInside.TryGetValue(item.Element, out List<IElement>? inside) ? inside.Where(_projectedParallelRegions.ContainsKey) : Array.Empty<IElement>())
                .Concat(PagedColumnsInside(item.Element).Where(_pagedColumnContexts.ContainsKey))
                .Select(nested => TryResolveParallelContentStart(nested, item.Element, out double top) ? top : 0D).ToArray();

    private void ForgetNestedParallelRegions(IElement element) {
        ReopenColumnRegions(element);
        if (!_parallelRegionsInside.TryGetValue(element, out List<IElement>? inside)) return;
        foreach (IElement nested in inside) {
            if (ReferenceEquals(nested, element)) continue;
            _parallelRegionContexts.Remove(nested);
            _projectedParallelRegions.Remove(nested);
        }
    }

    /// <summary>The empty end of an item would repeat with the footer of its table, so items with tables start from their own height.</summary>
    private static HtmlRenderBoxStyle NaturalParallelStyle(ParallelItem item) {
        HtmlRenderBoxStyle style = item.Style;
        bool isStretched = style.AutoHeightLayoutStretch && style.ExplicitHeight.HasValue;
        if (!isStretched && (style.OverflowY != "visible" || !HasFixedParallelHeight(style)
            || item.Block.ContinuationGroups.Count == 0 && item.Block.TrailingGroups.Count == 0)) return style;
        style = style.Clone();
        style.ExplicitHeight = null;
        style.AutoHeightLayoutStretch = false;
        if (!isStretched) style.MinHeight = style.MaxHeight = style.AspectRatio = null;
        return style;
    }

    private DividedParallelItem? DivideParallelItem(ParallelItem item, HtmlRenderBoxStyle style, double start, ParallelPages pages, DividedParallelItem? natural) {
        var floats = item.Element != null && ContainsFloatingDescendant(item.Element, item.Block.Width, style, 1);
        ParallelPage page = pages.At(start);
        HtmlRenderFlowBlock Layout() {
            IElement? outer = _naturalSubgrid;
            // The shared rows of a subgrid would hold empty room below their content, which a table would repeat with its footer.
            _naturalSubgrid = style.ExplicitHeight.HasValue || !IsRowSubgrid(item.Element) ? null : item.Element;
            try {
                return item.Layout(style, floats
                    ? new PagedFloatBoundary(page.End - start, pages.After(page.Start + 0.001D, HtmlPageBreakTarget.Page).Height) : null);
            } finally {
                _naturalSubgrid = outer;
            }
        }
        HtmlRenderFlowBlock laidOut = Layout();
        HtmlRenderFlowBlock block = Prepare(laidOut);
        // Pages can divide the empty end of an item anywhere.
        bool endsAnywhere = EndsAnywhere(block);
        double contentEnd = endsAnywhere ? ParallelContentEnd(block) : double.PositiveInfinity;
        if (natural != null) {
            HtmlRenderFlowBlock known = natural.Source!;
            // Another height can also move content, for example a centered table. Its groups then no longer match.
            if (!block.ContinuationGroups.Select(group => group.StartsAfter).SequenceEqual(known.ContinuationGroups.Select(group => group.StartsAfter))
                || !block.TrailingGroups.Select(group => group.ContentEndsAt).SequenceEqual(known.TrailingGroups.Select(group => group.ContentEndsAt))) return null;
            contentEnd = ParallelContentEnd(known);
            // Footers keep their natural height instead of taking the empty end with them to every page.
            block = QualifySharedTableRepetition(block.WithTrailingGroups(known.TrailingGroups));
            // Stretched boxes hide the empty ends of shared rows, but the pages still end there.
            if (IsRowSubgrid(item.Element) && natural.SourceBreaks.Count > 0)
                block = block.WithVisuals(block.Visuals, block.Height, continuationGroups: known.ContinuationGroups, breakOffsets: block.BreakOffsets.Concat(natural.SourceBreaks).Distinct().OrderBy(cut => cut).ToArray());
        }
        var visuals = new List<HtmlRenderVisual>();
        var parts = new List<(ParallelPage Page, int First)> { (page, 0) };
        var sourceBreaks = new List<double>();
        var fragments = new List<(double Source, double Place, double Size)>();
        var losses = new List<(HtmlRenderFlowBlock Block, PagedBlockFragment Fragment)>();
        var assignments = new List<HtmlCssRunningStringAssignment>();
        var consumedBoundaries = new HashSet<object>();
        foreach (HtmlRenderForcedBreak cut in block.ForcedBreaks) if (cut.Edge != HtmlRenderBreakEdge.Interior) consumedBoundaries.Add(cut.Boundary);
        double offset = 0D, y = start, end = start, clonedEdges = 0D;
        while (offset < block.Height - 0.0001D) {
            CheckCancellation();
            ChargeLayoutOperation("parallel item page fragment");
            double available = page.End - y;
            bool atTop = y <= page.Start + 0.0001D;
            HtmlPageBreakTarget next = HtmlPageBreakTarget.Page;
            bool continues = false;
            if (natural == null && TryDivideNestedRegion(item, block, offset, y, page, Layout) is { } relaid) {
                laidOut = relaid;
                relaid = Prepare(relaid);
                CarryConsumedForcedBreaks(block, relaid, offset, consumedBoundaries);
                block = relaid;
                // The rows inside can take more room than before.
                endsAnywhere = EndsAnywhere(block);
                contentEnd = endsAnywhere ? ParallelContentEnd(block) : double.PositiveInfinity;
                continue;
            }
            // Below its content a taller item is empty, so it can fill any space. Cloned boxes keep room for their edges in it.
            DividedBoxes? clones = ResolveDividedBoxes(block) is { Clones: true } divided ? divided : null;
            double edgesAbove = clones != null && atTop && offset > 0.0001D ? clones.Above(offset) : 0D;
            double emptyEnd = EmptyEnd(block, clones, offset, available - edgesAbove);
            if (emptyEnd <= offset + 0.0001D) {
                clones = null;
                edgesAbove = 0D;
                emptyEnd = Math.Min(block.Height, offset + available);
            }
            PagedBlockFragment? fragment = offset <= 0.0001D && !atTop && block.AvoidBreakInside && block.Height <= page.Height + 0.0001D
                    && block.Height > available + 0.0001D ? null
                : offset >= contentEnd - 0.0001D || endsAnywhere && contentEnd <= (clones == null ? offset + available : emptyEnd) + 0.0001D
                ? new PagedBlockFragment(null, null, emptyEnd, available - edgesAbove, false, false, false, null) { EdgesAbove = edgesAbove, RepeatsEdges = clones != null, StartsPage = atTop }
                : PlanPagedFragment(block, offset, available, page.Height, canForceFragment: atTop, consumedBoundaries: consumedBoundaries, startsPage: atTop);
            if (fragment != null && (fragment.End > offset + 0.0001D || fragment.AuthoredBreak != null)) {
                if (fragment.SuppressedHeader || fragment.SuppressedFooter || fragment.Forced) losses.Add((block, fragment));
                double sourceEnd = fragment.End < contentEnd - 0.0001D ? fragment.End
                    : Math.Max(fragment.End, EmptyEnd(block, fragment.RepeatsEdges ? clones : null, offset, fragment.Available));
                if (sourceEnd > offset + 0.0001D) {
                    IReadOnlyList<HtmlRenderVisual> body = SliceBlockVisuals(block, offset, sourceEnd, fragment, out bool placedHeader, out bool placedFooter);
                    if (fragment.Header != null) {
                        if (!placedHeader) AppendParallelPaint(visuals, fragment.Header.Visuals, y - start + fragment.EdgesAbove);
                        y += fragment.HeaderHeight;
                    }
                    y += fragment.EdgesAbove;
                    if (clones != null && fragment.RepeatsEdges) clonedEdges += fragment.EdgesAbove + (sourceEnd < block.Height - 0.0001D ? clones.Below(sourceEnd) : 0D);
                    AppendParallelPaint(visuals, body, y - start);
                    foreach (HtmlCssRunningStringAssignment assignment in block.RunningStringAssignments) {
                        ChargeLayoutOperation("parallel item running strings");
                        if (assignment.Offset >= offset - 0.0001D && assignment.Offset < sourceEnd - 0.0001D)
                            assignments.Add(assignment.Translate(y - start - offset));
                    }
                    fragments.Add((offset, y - start, sourceEnd - offset));
                    y += sourceEnd - offset;
                    offset = sourceEnd;
                    if (fragment.Footer != null) {
                        if (!placedFooter) AppendParallelPaint(visuals, fragment.Footer.Visuals, y - start);
                        y += fragment.FooterHeight;
                        if (offset >= fragment.Footer.ContentEndsAt - 0.0001D) {
                            AppendAnchorsBelowFooter(block, fragment.Footer, visuals, y - start);
                            offset = fragment.Footer.SourceEndsAt;
                            // Content after the last footer of a table can use the rest of the page.
                            continues = fragment.AuthoredBreak == null;
                        }
                    }
                    end = y;
                }
                if (fragment.AuthoredBreak is { } authored && offset < block.Height - 0.0001D) {
                    ConsumePagedForcedBreak(block, authored, consumedBoundaries);
                    // The breaks after and before two neighbors share one place.
                    IReadOnlyList<int> entries = HtmlRenderForcedBreakBoundaryIndex.Of(block.ForcedBreaks, authored.Boundary, out int inspected);
                    next = entries.Count < 2 ? authored.Target : FoldForcedPageBoundary(block.ForcedBreaks, entries[0], block.ForcedBreaks.Count, out inspected).Target;
                    ChargeLayoutOperations(inspected, "parallel item page boundary");
                    continues = false;
                }
            } else if (atTop) return null;
            if (offset >= block.Height - 0.0001D) break;
            sourceBreaks.Add(offset);
            if (continues && y < page.End - 0.0001D) continue;
            page = pages.After(page.Start + 0.001D, next);
            parts.Add((page, visuals.Count));
            y = page.Start;
            if (next == HtmlPageBreakTarget.Page && !HasForcedBoundaryAt(block, offset)) offset = SkipUnpaintedLeadingMarginAtPageStart(block, offset);
        }
        double height = Math.Max(0.01D, end - start);
        return new DividedParallelItem(start, height, ParallelItemBlock(block, visuals, height, height, assignments)) {
            Source = block, SourceContentEnd = ParallelContentEnd(block), SourceBreaks = sourceBreaks, Losses = losses, Fragments = fragments, FlowHeight = laidOut.Height, Pages = parts, ClonedEdges = clonedEdges
        };

        static double EmptyEnd(HtmlRenderFlowBlock source, DividedBoxes? clones, double from, double room) =>
            from + room >= source.Height - 0.0001D ? source.Height : from + room - (clones?.BelowContent(from + room) ?? 0D);

        static bool EndsAnywhere(HtmlRenderFlowBlock source) => !source.AvoidBreakInside && source.ForcedBreaks.Count == 0
            && source.ContinuationGroups.Count == 0 && source.TrailingGroups.Count == 0;

        // An item can contain floats or text beside its table, which its footer must not skip.
        HtmlRenderFlowBlock Prepare(HtmlRenderFlowBlock source) => QualifySharedTableRepetition(PageParallelItem(source));
    }

    private static bool HasForcedBoundaryAt(HtmlRenderFlowBlock block, double offset) =>
        block.ForcedBreaks.Any(cut => Math.Abs(cut.Offset - offset) <= 0.0001D);

    private static bool HasInteriorPageBreak(HtmlRenderFlowBlock block) =>
        block.ForcedBreaks.Any(cut => cut.Edge == HtmlRenderBreakEdge.Interior && IsForcedPageBreak(cut.Target));

    /// <summary>An item in its final place. The breaks around it belong to its row, and pages end only where the region says.</summary>
    private static HtmlRenderFlowBlock ParallelItemBlock(HtmlRenderFlowBlock source, IEnumerable<HtmlRenderVisual> visuals, double height, double extent,
        IEnumerable<HtmlCssRunningStringAssignment> assignments) => new(source.Width, height, visuals, HtmlPageBreakTarget.None, HtmlPageBreakTarget.None,
            avoidBreakInside: false, source.Source, pageName: source.PageName, stackingZIndex: source.StackingZIndex, stackingSourceOrder: source.StackingSourceOrder,
            ownerElement: source.OwnerElement, runningStringAssignments: assignments, layoutViewportWidth: source.LayoutViewportWidth,
            layoutViewportHeight: source.LayoutViewportHeight, pagedPaintExtent: extent) { FirstItemBaseline = source.FirstItemBaseline };

    private double ParallelContentEnd(HtmlRenderFlowBlock block) => block.ContinuationGroups.Select(group => group.EndsAt)
        .Concat(block.TrailingGroups.Select(group => group.SourceEndsAt)).Append(LastAtomicParallelVisualBottom(block.Visuals)).Max();

    /// <summary>Divides a region inside an item for the page that the item has reached, and lays out the item again.</summary>
    private HtmlRenderFlowBlock? TryDivideNestedRegion(ParallelItem item, HtmlRenderFlowBlock block, double offset, double y, ParallelPage page,
        Func<HtmlRenderFlowBlock> layout) {
        if (item.Element == null || _parallelRelayoutOwner == null || HasTooManyParallelLayouts(_parallelRelayoutOwner)) return null;
        double available = page.End - y;
        IElement? columns = FindItemColumns(item.Element, block, offset, available, out double columnsStart);
        IReadOnlyList<IElement> inside = _parallelRegionsInside.TryGetValue(item.Element, out List<IElement>? nestedRegions) ? nestedRegions : Array.Empty<IElement>();
        var regions = new List<(double Start, IElement Element)>();
        foreach (IElement nested in inside) {
            ChargeLayoutOperation("nested parallel region positions");
            if (IsOpenParallelRegion(nested) && !IsInsideDividedRegion(nested, item.Element)
                && TryResolveParallelContentStart(nested, item.Element, out double top)) regions.Add((top, nested));
        }
        regions = regions.OrderBy(region => region.Start).ThenBy(region => ElementDepth(region.Element)).ToList();
        bool hasRegion = TryFindParallelRegion(regions, block, offset, available, page.Number, page.Height, out IElement? target, out double contentStart);
        if (columns != null && (!hasRegion || columnsStart < contentStart)) return DivideItemColumns(columns, y + columnsStart - offset, page, layout);
        if (!hasRegion) return null;
        double start = y + contentStart - offset;
        return DivideParallelRegion(target!, new ParallelRegionContext(page.End - start, page.Number, page.Geometry, page.Name,
            CanMove: start - LeadingEdges(target!) > page.Start + 0.0001D), layout);
    }

    private void AppendParallelPaint(List<HtmlRenderVisual> target, IReadOnlyList<HtmlRenderVisual> visuals, double offset) {
        foreach (HtmlRenderVisual visual in visuals) {
            foreach (HtmlRenderVisual _ in EnumeratePageFloatVisuals(new[] { visual })) {
                CheckCancellation();
                ChargeLayoutOperation("parallel item fragment paint");
            }
            target.Add(visual.Translate(0D, offset, target.Count));
        }
    }

    /// <summary>The places of the pages below the top of the content of a region.</summary>
    private sealed class ParallelPages {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly ParallelRegionContext _context;
        private readonly List<ParallelPage> _pages = new();

        internal ParallelPages(HtmlRenderLayoutEngine engine, ParallelRegionContext context) {
            _engine = engine;
            _context = context;
            double height = context.ColumnHeights?.Invoke(0) ?? engine.ResolvePageBodyContentHeight(context.PageNumber, context.Geometry);
            _pages.Add(new ParallelPage(0, context.PageNumber, context.Remaining - height, context.Remaining, height, context.Geometry, context.PageName));
        }

        internal ParallelPage At(double offset, bool endsHere = false) {
            double reached = endsHere ? offset - 0.0002D : offset + 0.0001D;
            while (_pages[_pages.Count - 1].End <= reached) Add();
            int low = 0, high = _pages.Count - 1;
            while (low < high) {
                int middle = low + ((high - low) >> 1);
                if (_pages[middle].End <= reached) low = middle + 1; else high = middle;
            }
            return _pages[low];
        }

        /// <summary>The ends of the pages that lie above an offset.</summary>
        internal double[] EndsBefore(double offset) {
            At(offset, endsHere: true);
            return _pages.Select(page => page.End).Where(end => end < offset - 0.0001D).ToArray();
        }

        /// <summary>The next page, or the one after it when a break asks for the other side.</summary>
        internal ParallelPage After(double offset, HtmlPageBreakTarget target) {
            ParallelPage page = At(offset, endsHere: true);
            do {
                if (page.Index == _pages.Count - 1) Add();
                page = _pages[page.Index + 1];
            } while (_engine._options.FlowPlacement == null && target is HtmlPageBreakTarget.Left or HtmlPageBreakTarget.Right
                && ((page.Number + _engine._options.PageNumberOffset) % 2 != 0) != (target == HtmlPageBreakTarget.Right));
            return page;
        }

        private void Add() {
            ParallelPage last = _pages[_pages.Count - 1];
            int number = last.Number + 1;
            if (_context.ColumnHeights == null && number > _engine._options.MaxPages)
                throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxPages", _engine._options.MaxPages, message: "HTML rendering exceeded the configured maximum page count.");
            _engine.CheckCancellation();
            _engine.ChargeLayoutOperation("parallel region pages");
            string? name = _context.PageNames != null ? _context.PageNames(number) : _context.PageName;
            HtmlCssPageGeometry geometry = _engine._pageRules.ResolveGeometry(number, name, _engine._options);
            double height = _context.ColumnHeights?.Invoke(last.Index + 1) ?? _engine.ResolvePageBodyContentHeight(number, geometry);
            _pages.Add(new ParallelPage(last.Index + 1, number, last.End, last.End + height, height, geometry, name));
        }
    }

    private sealed record ParallelPage(int Index, int Number, double Start, double End, double Height, HtmlCssPageGeometry Geometry, string? Name);

    private sealed record DividedParallelRegion(double[] RowStarts, double[] RowEnds, IReadOnlyList<HtmlRenderFlowBlock> Items,
        IReadOnlyList<double> PageEnds, HtmlPageBreakTarget BreakBefore, HtmlPageBreakTarget BreakAfter) {
        /// <summary>Whether the rows can end above the end of the unbroken ones.</summary>
        internal bool Shrinks { get; init; }

        /// <summary>Breaks inside the items have their pages already. The ones around the first and the last row remain.</summary>
        internal IReadOnlyList<HtmlRenderForcedBreak> ForcedBreaks(double contentY) {
            var breaks = new List<HtmlRenderForcedBreak>(2);
            if (BreakBefore != HtmlPageBreakTarget.None)
                breaks.Add(new HtmlRenderForcedBreak(contentY + RowStarts[0], BreakBefore, edge: HtmlRenderBreakEdge.Leading));
            if (BreakAfter != HtmlPageBreakTarget.None)
                breaks.Add(new HtmlRenderForcedBreak(contentY + RowEnds[RowEnds.Length - 1], BreakAfter, edge: HtmlRenderBreakEdge.Trailing, isAfter: true));
            return breaks;
        }
    }

    private sealed class DividedParallelItem {
        internal DividedParallelItem(double start, double height, HtmlRenderFlowBlock block) {
            Start = start;
            Height = height;
            Block = block;
        }
        internal double Start { get; }
        internal double Height { get; }
        internal HtmlRenderFlowBlock Block { get; }
        /// <summary>The unbroken block, when pages divide the item.</summary>
        internal HtmlRenderFlowBlock? Source { get; init; }
        /// <summary>The pages of the item, each with the index of its first visual.</summary>
        internal IReadOnlyList<(ParallelPage Page, int First)> Pages { get; init; } = Array.Empty<(ParallelPage, int)>();
        internal double SourceContentEnd { get; init; }
        /// <summary>The height of the unbroken box without the content that overflows it.</summary>
        internal double FlowHeight { get; init; }
        /// <summary>The room that cloned boxes took for the edges they repeat at the pages.</summary>
        internal double ClonedEdges { get; init; }
        internal IReadOnlyList<(double Source, double Place, double Size)> Fragments { get; init; } = Array.Empty<(double, double, double)>();
        internal IReadOnlyList<double> SourceBreaks { get; init; } = Array.Empty<double>();
        internal IReadOnlyList<(HtmlRenderFlowBlock Block, PagedBlockFragment Fragment)> Losses { get; init; } = Array.Empty<(HtmlRenderFlowBlock, PagedBlockFragment)>();

        internal DividedParallelItem WithHeight(double height) => new(Start, height,
            ParallelItemBlock(Block, Block.Visuals, height, Block.PagedPaintExtent, Block.RunningStringAssignments)) {
            Source = Source, SourceContentEnd = SourceContentEnd, SourceBreaks = SourceBreaks, Losses = Losses, Fragments = Fragments, FlowHeight = FlowHeight, Pages = Pages, ClonedEdges = ClonedEdges
        };

        /// <summary>The height of the unbroken box that ends at a height of the divided one.</summary>
        internal double SourceAt(double height) {
            if (height >= Height - 0.0001D) return Source!.Height + height - Height;
            (double source, double place, double size) = Fragments.LastOrDefault(fragment => fragment.Place <= height + 0.0001D);
            return source + Math.Min(size, height - place);
        }

        /// <summary>The place of a position in the unbroken box.</summary>
        internal double PlaceOf(double offset) {
            (double source, double place, _) = Fragments.LastOrDefault(fragment => fragment.Source < offset - 0.0001D);
            return place + offset - source;
        }

        /// <summary>The place of a box that starts at a position in the unbroken box, below the end of a page above it.</summary>
        internal double StartOf(double offset) {
            if (Fragments.Count == 0) return offset;
            (double source, double place, _) = Fragments.LastOrDefault(fragment => fragment.Source <= offset + 0.0001D);
            return place + offset - source;
        }

        internal void ReportLosses(HtmlRenderLayoutEngine engine) {
            foreach ((HtmlRenderFlowBlock block, PagedBlockFragment fragment) in Losses) engine.ReportPagedFragmentLoss(block, fragment);
            if (Source != null) foreach (double sourceBreak in SourceBreaks) engine.ReportSharedTableRepetitionLoss(Source, sourceBreak);
        }
    }
}
