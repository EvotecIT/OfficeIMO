using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderFlowBlock {
    internal const double ZeroHeightFlowCarrierAdvance = 0.01D;

    internal HtmlRenderFlowBlock(
        double width,
        double height,
        IEnumerable<HtmlRenderVisual> visuals,
        HtmlPageBreakTarget breakBefore,
        HtmlPageBreakTarget breakAfter,
        bool avoidBreakInside,
        string source,
        IEnumerable<double>? breakOffsets = null,
        IEnumerable<double>? lineBreakOffsets = null,
        int orphans = 2,
        int widows = 2,
        IEnumerable<HtmlRenderLineBreakGroup>? lineBreakGroups = null,
        IEnumerable<HtmlRenderContinuationGroup>? continuationGroups = null,
        IEnumerable<HtmlRenderTrailingGroup>? trailingGroups = null,
        IEnumerable<HtmlRenderVisual>? continuationVisuals = null,
        double continuationHeight = 0D,
        double continuationStartsAfter = 0D,
        string? pageName = null,
        int? stackingZIndex = null,
        int stackingSourceOrder = 0,
        bool hasCollapsibleMargins = false,
        double collapsibleMarginTop = 0D,
        double collapsibleMarginBottom = 0D,
        IElement? ownerElement = null,
        bool collapsesThrough = false,
        double? unclampedHeight = null,
        IEnumerable<HtmlCssRunningStringAssignment>? runningStringAssignments = null,
        IEnumerable<HtmlInlineBreakProgress>? inlineBreakProgress = null,
        int inlineContinuationStart = 0,
        bool supportsInlineContinuationReflow = false,
        IEnumerable<HtmlRenderForcedBreak>? forcedBreaks = null,
        double layoutViewportWidth = double.NaN,
        double layoutViewportHeight = double.NaN,
        double leadingFlowAdjustment = 0D,
        HtmlCollapsedMargin? collapsibleMarginTopGroup = null,
        HtmlCollapsedMargin? collapsibleMarginBottomGroup = null,
        IEnumerable<HtmlRenderAvoidBreakRange>? avoidBreakRanges = null,
        double? pagedPaintExtent = null,
        IEnumerable<HtmlRenderBreakRange>? safeBreakRanges = null) {
        avoidBreakRanges = HtmlRenderSequences.NullIfEmpty(avoidBreakRanges);
        forcedBreaks = HtmlRenderSequences.NullIfEmpty(forcedBreaks);
        lineBreakOffsets = HtmlRenderSequences.NullIfEmpty(lineBreakOffsets);
        lineBreakGroups = HtmlRenderSequences.NullIfEmpty(lineBreakGroups);
        continuationGroups = HtmlRenderSequences.NullIfEmpty(continuationGroups);
        trailingGroups = HtmlRenderSequences.NullIfEmpty(trailingGroups);
        runningStringAssignments = HtmlRenderSequences.NullIfEmpty(runningStringAssignments);
        inlineBreakProgress = HtmlRenderSequences.NullIfEmpty(inlineBreakProgress);
        Width = width;
        Height = height;
        PagedPaintExtent = pagedPaintExtent.HasValue && !double.IsNaN(pagedPaintExtent.Value) && !double.IsInfinity(pagedPaintExtent.Value)
            ? Math.Max(height, pagedPaintExtent.Value)
            : height;
        UnclampedHeight = unclampedHeight.HasValue && !double.IsNaN(unclampedHeight.Value) && !double.IsInfinity(unclampedHeight.Value)
            ? unclampedHeight.Value
            : height;
        Visuals = new List<HtmlRenderVisual>(visuals);
        BreakBefore = breakBefore;
        BreakAfter = breakAfter;
        AvoidBreakInside = avoidBreakInside;
        AvoidBreakInsideScope = avoidBreakInside ? HtmlFragmentationScope.All : HtmlFragmentationScope.None;
        Source = source;
        // The block ends are offsets too; zero keeps its own entry when the extent is also zero.
        var offsets = new List<double>(4) { 0D };
        if (PagedPaintExtent.CompareTo(0D) != 0) offsets.Add(PagedPaintExtent);
        if (breakOffsets != null) {
            foreach (double offset in breakOffsets) {
                if (offset > 0D && offset < PagedPaintExtent && !double.IsNaN(offset) && !double.IsInfinity(offset)) offsets.Add(offset);
            }
        }

        BreakOffsets = SortDistinct(offsets);
        SafeBreakRanges = HtmlRenderBreakRange.Normalize(safeBreakRanges ?? Array.Empty<HtmlRenderBreakRange>(), PagedPaintExtent);
        AvoidBreakRanges = avoidBreakRanges == null
            ? Array.Empty<HtmlRenderAvoidBreakRange>()
            : new List<HtmlRenderAvoidBreakRange>(avoidBreakRanges)
                .Where(range => range.Start >= -0.0001D && range.End <= PagedPaintExtent + 0.0001D && range.End > range.Start + 0.0001D)
                .ToList()
                .AsReadOnly();
        ForcedBreaks = forcedBreaks == null
            ? Array.Empty<HtmlRenderForcedBreak>()
            : new List<HtmlRenderForcedBreak>(forcedBreaks)
                .Where(item => item.Target != HtmlPageBreakTarget.None
                    && !double.IsNaN(item.Offset)
                    && !double.IsInfinity(item.Offset)
                    && item.Offset >= -0.0001D
                    && item.Offset <= PagedPaintExtent + 0.0001D)
                .OrderBy(item => item.Offset)
                .ToList()
                .AsReadOnly();
        List<double>? lineOffsets = null;
        bool hasImplicitFinalLine = false;
        if (lineBreakOffsets != null) {
            foreach (double offset in lineBreakOffsets) {
                if (offset <= 0D || double.IsNaN(offset) || double.IsInfinity(offset)) continue;
                if (offset < PagedPaintExtent - 0.0001D) (lineOffsets ??= new List<double>()).Add(offset);
                else if (offset <= PagedPaintExtent + 0.0001D) hasImplicitFinalLine = true;
            }
        }

        IReadOnlyList<double> resolvedLineOffsets = lineOffsets == null ? Array.Empty<double>() : SortDistinct(lineOffsets);
        int resolvedOrphans = Math.Max(1, orphans);
        int resolvedWidows = Math.Max(1, widows);
        var groups = lineBreakGroups == null ? null : new List<HtmlRenderLineBreakGroup>(lineBreakGroups);
        if ((groups == null || groups.Count == 0) && resolvedLineOffsets.Count > 0) (groups ??= new List<HtmlRenderLineBreakGroup>(1)).Add(new HtmlRenderLineBreakGroup(
            resolvedLineOffsets, resolvedOrphans, resolvedWidows, hasImplicitFinalLine,
            start: 0D,
            end: hasImplicitFinalLine ? PagedPaintExtent : resolvedLineOffsets[resolvedLineOffsets.Count - 1]));
        LineBreakGroups = groups == null || groups.Count == 0 ? Array.Empty<HtmlRenderLineBreakGroup>() : groups.AsReadOnly();
        double repeatedHeight = Math.Max(0D, continuationHeight);
        double repeatedStartsAfter = Math.Max(0D, continuationStartsAfter);
        var repeatedGroups = continuationGroups == null ? null : new List<HtmlRenderContinuationGroup>(continuationGroups);
        if ((repeatedGroups == null || repeatedGroups.Count == 0) && continuationVisuals != null && repeatedHeight > 0D) {
            IReadOnlyList<HtmlRenderVisual> repeatedVisuals = new List<HtmlRenderVisual>(continuationVisuals).AsReadOnly();
            if (repeatedVisuals.Count > 0) {
                (repeatedGroups ??= new List<HtmlRenderContinuationGroup>()).Add(
                    new HtmlRenderContinuationGroup(repeatedStartsAfter, height, repeatedHeight, repeatedVisuals));
            }
        }

        ContinuationGroups = repeatedGroups == null || repeatedGroups.Count == 0
            ? Array.Empty<HtmlRenderContinuationGroup>() : repeatedGroups.AsReadOnly();
        TrailingGroups = trailingGroups == null
            ? Array.Empty<HtmlRenderTrailingGroup>() : new List<HtmlRenderTrailingGroup>(trailingGroups).AsReadOnly();
        PageName = pageName == null || string.IsNullOrWhiteSpace(pageName) ? null : pageName.Trim();
        StackingZIndex = stackingZIndex;
        StackingSourceOrder = stackingSourceOrder;
        HasCollapsibleMargins = hasCollapsibleMargins;
        CollapsibleMarginTop = collapsibleMarginTop;
        CollapsibleMarginBottom = collapsibleMarginBottom;
        CollapsibleMarginTopGroup = collapsibleMarginTopGroup ?? new HtmlCollapsedMargin(collapsibleMarginTop);
        CollapsibleMarginBottomGroup = collapsibleMarginBottomGroup ?? new HtmlCollapsedMargin(collapsibleMarginBottom);
        OwnerElement = ownerElement;
        CollapsesThrough = collapsesThrough;
        RunningStringAssignments = runningStringAssignments == null
            ? Array.Empty<HtmlCssRunningStringAssignment>()
            : new List<HtmlCssRunningStringAssignment>(runningStringAssignments).AsReadOnly();
        InlineBreakProgress = inlineBreakProgress == null
            ? Array.Empty<HtmlInlineBreakProgress>()
            : new List<HtmlInlineBreakProgress>(inlineBreakProgress).AsReadOnly();
        InlineContinuationStart = Math.Max(0, inlineContinuationStart);
        SupportsInlineContinuationReflow = supportsInlineContinuationReflow;
        LayoutViewportWidth = layoutViewportWidth;
        LayoutViewportHeight = layoutViewportHeight;
        LeadingFlowAdjustment = leadingFlowAdjustment;
    }

    internal double Width { get; }
    internal double Height { get; }
    /// <summary>Sorts offsets ascending without duplicates, as a sorted set of the same values would.</summary>
    private static IReadOnlyList<double> SortDistinct(List<double> values) {
        if (values.Count > 1) {
            values.Sort();
            int write = 1;
            for (int read = 1; read < values.Count; read++) {
                if (values[read].CompareTo(values[write - 1]) != 0) values[write++] = values[read];
            }
            if (write < values.Count) values.RemoveRange(write, values.Count - write);
        }
        return values.AsReadOnly();
    }

    // Fragment allocation remains nonnegative even when normal flow moves back.
    internal double PagedPaintExtent { get; }
    internal double UnclampedHeight { get; }
    /// <summary>
    /// Signed distance to the following normal-flow sibling. Negative margins
    /// can move that sibling above this block's entry without making its paint
    /// or fragmentation allocation negative.
    /// </summary>
    internal double NormalFlowAdvance => RetainsZeroHeightFlowCarrier && UnclampedHeight == 0D
        ? ZeroHeightFlowCarrierAdvance : UnclampedHeight;
    /// <summary>
    /// Retains the established dispatch slot of a zero-height float/specialized
    /// paint carrier. This role is never inferred for a real box cancelled by margins.
    /// </summary>
    internal bool RetainsZeroHeightFlowCarrier { get; set; }
    internal IReadOnlyList<HtmlRenderVisual> Visuals { get; }
    internal HtmlPageBreakTarget BreakBefore { get; }
    internal HtmlPageBreakTarget BreakAfter { get; }
    internal bool AvoidBreakInside { get; }
    /// <summary>Retains column-only keeps independently of the page-effective legacy flag.</summary>
    internal HtmlFragmentationScope AvoidBreakInsideScope { get; set; }
    internal string Source { get; }
    internal IReadOnlyList<double> BreakOffsets { get; }
    /// <summary>Closed source-coordinate intervals that can supply page-break candidates.</summary>
    internal IReadOnlyList<HtmlRenderBreakRange> SafeBreakRanges { get; }
    internal IReadOnlyList<HtmlRenderAvoidBreakRange> AvoidBreakRanges { get; }
    internal IReadOnlyList<HtmlRenderForcedBreak> ForcedBreaks { get; }
    internal IReadOnlyList<HtmlRenderLineBreakGroup> LineBreakGroups { get; }
    internal IReadOnlyList<HtmlRenderContinuationGroup> ContinuationGroups { get; }
    internal IReadOnlyList<HtmlRenderTrailingGroup> TrailingGroups { get; }
    internal string? PageName { get; }
    internal int? StackingZIndex { get; }
    internal int StackingSourceOrder { get; }
    internal bool HasCollapsibleMargins { get; }
    internal double CollapsibleMarginTop { get; }
    internal double CollapsibleMarginBottom { get; }
    internal HtmlCollapsedMargin CollapsibleMarginTopGroup { get; }
    internal HtmlCollapsedMargin CollapsibleMarginBottomGroup { get; }
    internal IElement? OwnerElement { get; }
    /// <summary>Stable first DOM node for an anonymous ordinary source replay; element boxes retain their real owner.</summary>
    internal INode? SourceEntryNode { get; set; }
    internal bool CollapsesThrough { get; }
    internal IReadOnlyList<HtmlCssRunningStringAssignment> RunningStringAssignments { get; }
    internal IReadOnlyList<HtmlInlineBreakProgress> InlineBreakProgress { get; }
    internal int InlineContinuationStart { get; }
    internal bool SupportsInlineContinuationReflow { get; }
    internal double LayoutViewportWidth { get; }
    internal double LayoutViewportHeight { get; }
    internal double LeadingFlowAdjustment { get; }
    /// <summary>Destination-only space inserted before this source, excluded from its authored keep.</summary>
    internal double PagedSourceEntryGap { get; set; }
    // Stamped on the final ordinary LayoutElement result, for its immediate inline
    // consumer. Derived/specialized blocks remain unqualified rather than guessed empty.
    internal bool KnownNoInFlowLineBoxes { get; set; }
    // Ordinary content can have zero used height while outer margins remain
    // positive. Preserve that fact through margin removal and paint grouping.
    internal bool HasZeroHeightOrdinaryContent { get; set; }
    /// <summary>First baseline of a flex or grid container, which comes from one of its items instead of its topmost text.</summary>
    internal double? FirstItemBaseline { get; set; }

    /// <summary>Outer block advance before physical column-page projection, when available.</summary>
    internal double? UnfragmentedHeight { get; set; }

    /// <summary>The vertical margins inside the height of a measured block, with those of its content that collapse through it.</summary>
    internal double MeasuredMargins { get; set; }

    /// <summary>Where the first content of columns ends. Columns continue on the next page after it, whatever stands beside it.</summary>
    internal double? FirstColumnContentExtent { get; set; }

    /// <summary>Full in-flow paint metrics for visible column overflow, independent of this box's normal advance.</summary>
    internal HtmlRenderFlowBlock? ColumnOverflowContent { get; set; }

    private HtmlRenderFlowBlock CopyLayoutFacts(HtmlRenderFlowBlock block, double unfragmentedAdjustment = 0D,
        double? columnOverflowLeadingAdjustment = null) {
        block.AvoidBreakInsideScope = AvoidBreakInsideScope;
        block.RetainsZeroHeightFlowCarrier = RetainsZeroHeightFlowCarrier;
        block.HasZeroHeightOrdinaryContent = HasZeroHeightOrdinaryContent;
        block.FirstItemBaseline = FirstItemBaseline - (columnOverflowLeadingAdjustment ?? 0D);
        block.FirstColumnContentExtent = FirstColumnContentExtent - (columnOverflowLeadingAdjustment ?? 0D);
        block.PagedSourceEntryGap = PagedSourceEntryGap;
        block.SourceEntryNode = SourceEntryNode;
        block.UnfragmentedHeight = UnfragmentedHeight.HasValue
            ? Math.Max(0D, UnfragmentedHeight.Value + unfragmentedAdjustment) : null;
        if (ColumnOverflowContent is { } overflow) {
            HtmlRenderFlowBlock adjusted = columnOverflowLeadingAdjustment.HasValue
                ? overflow.AdjustLeadingFlowSpace(columnOverflowLeadingAdjustment.Value) : overflow;
            block.ColumnOverflowContent = adjusted.WithVisuals(block.Visuals);
        }
        return block;
    }

    internal HtmlRenderFlowBlock WithLayoutViewport(double width, double height) =>
        CopyLayoutFacts(CanShareNormalizedFacts
            ? new HtmlRenderFlowBlock(this, Visuals, width, height)
            : new HtmlRenderFlowBlock(
            Width,
            Height,
            Visuals,
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets,
            lineBreakGroups: LineBreakGroups,
            continuationGroups: ContinuationGroups,
            trailingGroups: TrailingGroups,
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: UnclampedHeight,
            runningStringAssignments: RunningStringAssignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks,
            layoutViewportWidth: width,
            layoutViewportHeight: height,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges,
            pagedPaintExtent: PagedPaintExtent,
            safeBreakRanges: SafeBreakRanges));

    internal HtmlRenderFlowBlock TranslateRelativePaint(double offsetX, double offsetY) =>
        CopyLayoutFacts(new HtmlRenderFlowBlock(
            Width,
            Height,
            Visuals.Select(visual => visual.TranslateRelativePaint(offsetX, offsetY, visual.PaintOrder)),
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets,
            lineBreakGroups: LineBreakGroups,
            continuationGroups: ContinuationGroups.Project(group => group.TranslatePaint(offsetX, offsetY)),
            trailingGroups: TrailingGroups.Project(group => group.TranslatePaint(offsetX, offsetY)),
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: UnclampedHeight,
            runningStringAssignments: RunningStringAssignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks,
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges,
            pagedPaintExtent: PagedPaintExtent,
            safeBreakRanges: SafeBreakRanges));

    internal HtmlRenderFlowBlock WithStacking(int zIndex, int sourceOrder) {
        var context = new HtmlRenderStackingContext(zIndex, sourceOrder);
        return CopyLayoutFacts(new HtmlRenderFlowBlock(
            Width,
            Height,
            Visuals.Select(visual => visual.WithStackingContext(context)),
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets,
            lineBreakGroups: LineBreakGroups,
            continuationGroups: ContinuationGroups,
            trailingGroups: TrailingGroups,
            pageName: PageName,
            stackingZIndex: zIndex,
            stackingSourceOrder: sourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: UnclampedHeight,
            runningStringAssignments: RunningStringAssignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks,
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges,
            pagedPaintExtent: PagedPaintExtent,
            safeBreakRanges: SafeBreakRanges));
    }

    internal HtmlRenderFlowBlock WithVisuals(IEnumerable<HtmlRenderVisual> visuals, double? pagedPaintExtent = null,
        double pagedBreakTranslation = 0D, IEnumerable<HtmlRenderContinuationGroup>? continuationGroups = null,
        IEnumerable<HtmlRenderTrailingGroup>? trailingGroups = null, double? width = null, double? height = null,
        IEnumerable<HtmlRenderForcedBreak>? forcedBreaks = null,
        IEnumerable<double>? breakOffsets = null, IEnumerable<HtmlRenderAvoidBreakRange>? avoidBreakRanges = null) =>
        CopyLayoutFacts(CanShareNormalizedFacts && !width.HasValue && !height.HasValue
            && !pagedPaintExtent.HasValue && pagedBreakTranslation <= 0D
            && continuationGroups == null && trailingGroups == null && forcedBreaks == null && breakOffsets == null && avoidBreakRanges == null
            ? new HtmlRenderFlowBlock(this, visuals, LayoutViewportWidth, LayoutViewportHeight)
            : new HtmlRenderFlowBlock(
            width ?? Width,
            height ?? Height,
            visuals,
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            breakOffsets ?? (pagedBreakTranslation > 0D
                ? BreakOffsets.Select(offset => offset > 0.0001D ? offset + pagedBreakTranslation : offset)
                    .Concat(new[] { pagedBreakTranslation })
                : BreakOffsets),
            lineBreakGroups: pagedBreakTranslation > 0D
                ? LineBreakGroups.Project(group => group.Translate(pagedBreakTranslation))
                : LineBreakGroups,
            continuationGroups: continuationGroups ?? ContinuationGroups,
            trailingGroups: trailingGroups ?? TrailingGroups,
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: height ?? UnclampedHeight,
            runningStringAssignments: RunningStringAssignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: forcedBreaks ?? ForcedBreaks,
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: avoidBreakRanges ?? (pagedBreakTranslation > 0D
                ? AvoidBreakRanges.Project(range => range.Translate(pagedBreakTranslation))
                : AvoidBreakRanges),
            pagedPaintExtent: pagedPaintExtent ?? PagedPaintExtent,
            safeBreakRanges: pagedBreakTranslation > 0D
                ? SafeBreakRanges.Project(range => range.Translate(pagedBreakTranslation))
                : SafeBreakRanges));

    internal HtmlRenderFlowBlock ForPagination() {
        if (PagedPaintExtent <= Height + 0.0001D) return this;
        return CopyLayoutFacts(new HtmlRenderFlowBlock(
            Width,
            PagedPaintExtent,
            Visuals,
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets,
            lineBreakGroups: LineBreakGroups,
            continuationGroups: ContinuationGroups,
            trailingGroups: TrailingGroups,
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: UnclampedHeight,
            runningStringAssignments: RunningStringAssignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks,
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges,
            safeBreakRanges: SafeBreakRanges));
    }

    internal HtmlRenderFlowBlock AdjustLeadingFlowSpace(double adjustment) {
        if (Math.Abs(adjustment) <= 0.0001D) return this;
        double adjustedUnclampedHeight = UnclampedHeight - adjustment;
        double adjustedHeight = RetainsZeroHeightFlowCarrier && adjustedUnclampedHeight == 0D
            ? ZeroHeightFlowCarrierAdvance : Math.Max(0D, adjustedUnclampedHeight);
        double adjustedPaintExtent = PagedPaintExtent > Math.Max(0D, UnclampedHeight) + 0.0001D
            ? Math.Max(adjustedHeight, PagedPaintExtent - adjustment) : adjustedHeight;
        return CopyLayoutFacts(new HtmlRenderFlowBlock(
            Width,
            adjustedHeight,
            Visuals.Select((visual, index) => visual.Translate(0D, -adjustment, index)),
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets.Select(offset => offset - adjustment),
            lineBreakGroups: LineBreakGroups.Project(group => group.Translate(-adjustment)),
            continuationGroups: ContinuationGroups.Project(group => group.Translate(0D, -adjustment)),
            trailingGroups: TrailingGroups.Project(group => group.Translate(0D, -adjustment)),
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: adjustedUnclampedHeight,
            runningStringAssignments: RunningStringAssignments.Project(assignment => assignment.Translate(-adjustment)),
            inlineBreakProgress: InlineBreakProgress.Project(progress => progress.Translate(-adjustment)),
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks.Project(item => item.Translate(-adjustment)),
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment + adjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges.Project(range =>
                range with { Start = Math.Max(0D, range.Start - adjustment), End = range.End - adjustment }),
            pagedPaintExtent: adjustedPaintExtent,
            safeBreakRanges: SafeBreakRanges.Project(range => range.Translate(-adjustment))), -adjustment,
            columnOverflowLeadingAdjustment: adjustment);
    }

    internal HtmlRenderFlowBlock WithCollapsibleMargins(double top, double bottom, IElement ownerElement,
        bool collapsesThrough = false, HtmlCollapsedMargin? topGroup = null, HtmlCollapsedMargin? bottomGroup = null) =>
        CopyLayoutFacts(CanShareNormalizedFacts
            ? new HtmlRenderFlowBlock(this, top, bottom, ownerElement, collapsesThrough, topGroup, bottomGroup)
            : new HtmlRenderFlowBlock(
            Width,
            Height,
            Visuals,
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets,
            lineBreakGroups: LineBreakGroups.Project(group => bottom > 0.0001D
                && Math.Abs(group.End - (Height - bottom)) <= 0.0001D
                    ? group.WithFinalLineMarginBreak() : group),
            continuationGroups: ContinuationGroups,
            trailingGroups: TrailingGroups,
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: true,
            collapsibleMarginTop: top,
            collapsibleMarginBottom: bottom,
            ownerElement: ownerElement,
            collapsesThrough: collapsesThrough,
            unclampedHeight: UnclampedHeight,
            runningStringAssignments: RunningStringAssignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks,
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: topGroup,
            collapsibleMarginBottomGroup: bottomGroup,
            avoidBreakRanges: AvoidBreakRanges,
            pagedPaintExtent: PagedPaintExtent,
            safeBreakRanges: SafeBreakRanges));

    internal HtmlRenderFlowBlock WithRunningStringAssignments(IEnumerable<HtmlCssRunningStringAssignment> assignments) =>
        CopyLayoutFacts(new HtmlRenderFlowBlock(
            Width,
            Height,
            Visuals,
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets,
            lineBreakGroups: LineBreakGroups,
            continuationGroups: ContinuationGroups,
            trailingGroups: TrailingGroups,
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: UnclampedHeight,
            runningStringAssignments: assignments,
            inlineBreakProgress: InlineBreakProgress,
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks,
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges,
            pagedPaintExtent: PagedPaintExtent,
            safeBreakRanges: SafeBreakRanges));

    internal HtmlRenderFlowBlock AdjustTrailingFlowSpace(double adjustment) {
        if (Math.Abs(adjustment) <= 0.0001D) return this;
        double adjustedUnclampedHeight = UnclampedHeight - adjustment;
        double adjustedHeight = RetainsZeroHeightFlowCarrier && adjustedUnclampedHeight == 0D
            ? ZeroHeightFlowCarrierAdvance : Math.Max(0D, adjustedUnclampedHeight);
        // Removing a trailing margin changes advance without translating paint.
        // A retained overhang therefore keeps its original painted endpoint.
        double adjustedPaintExtent = PagedPaintExtent > Math.Max(0D, UnclampedHeight) + 0.0001D
            ? Math.Max(adjustedHeight, PagedPaintExtent)
            : Math.Max(adjustedHeight, PagedPaintExtent - adjustment);
        return CopyLayoutFacts(new HtmlRenderFlowBlock(
            Width,
            adjustedHeight,
            Visuals,
            BreakBefore,
            BreakAfter,
            AvoidBreakInside,
            Source,
            BreakOffsets.Where(offset => offset <= adjustedPaintExtent + 0.0001D),
            lineBreakGroups: LineBreakGroups,
            continuationGroups: ContinuationGroups,
            trailingGroups: TrailingGroups,
            pageName: PageName,
            stackingZIndex: StackingZIndex,
            stackingSourceOrder: StackingSourceOrder,
            hasCollapsibleMargins: HasCollapsibleMargins,
            collapsibleMarginTop: CollapsibleMarginTop,
            collapsibleMarginBottom: CollapsibleMarginBottom,
            ownerElement: OwnerElement,
            collapsesThrough: CollapsesThrough,
            unclampedHeight: adjustedUnclampedHeight,
            runningStringAssignments: RunningStringAssignments.Where(assignment => assignment.Offset <= adjustedPaintExtent + 0.0001D),
            inlineBreakProgress: InlineBreakProgress.Where(progress => progress.Offset <= adjustedPaintExtent + 0.0001D),
            inlineContinuationStart: InlineContinuationStart,
            supportsInlineContinuationReflow: SupportsInlineContinuationReflow,
            forcedBreaks: ForcedBreaks.Where(item => item.Offset <= adjustedPaintExtent + 0.0001D),
            layoutViewportWidth: LayoutViewportWidth,
            layoutViewportHeight: LayoutViewportHeight,
            leadingFlowAdjustment: LeadingFlowAdjustment,
            collapsibleMarginTopGroup: CollapsibleMarginTopGroup,
            collapsibleMarginBottomGroup: CollapsibleMarginBottomGroup,
            avoidBreakRanges: AvoidBreakRanges.Project(range => range.WithEnd(Math.Min(range.End, adjustedPaintExtent))),
            pagedPaintExtent: adjustedPaintExtent,
            safeBreakRanges: SafeBreakRanges), -adjustment);
    }
}

internal readonly record struct HtmlRenderAvoidBreakRange(double Start, double End, bool Soft = false,
    HtmlFragmentationScope Scope = HtmlFragmentationScope.All) {
    /// <summary>The range is taller than a page: it starts on a new one and is divided from there.</summary>
    internal bool StartsPage { get; init; }
    internal HtmlRenderAvoidBreakRange Translate(double offset) => this with { Start = Start + offset, End = End + offset };
    internal HtmlRenderAvoidBreakRange WithEnd(double end) => this with { End = end };
}

internal sealed class HtmlRenderForcedBreak {
    internal HtmlRenderForcedBreak(double offset, HtmlPageBreakTarget target, string? pageName = null, bool changesPageName = false,
        object? boundary = null, HtmlRenderBreakEdge edge = HtmlRenderBreakEdge.Interior,
        bool isAfter = false, bool projected = false, bool advancesFollowingFlow = false, double gapBefore = 0D) {
        Offset = offset;
        Target = target;
        PageName = pageName;
        ChangesPageName = changesPageName;
        Boundary = boundary ?? new object();
        Edge = edge;
        IsAfter = isAfter;
        Projected = projected;
        AdvancesFollowingFlow = advancesFollowingFlow;
        GapBefore = gapBefore;
    }

    internal double Offset { get; }
    internal HtmlPageBreakTarget Target { get; }
    internal string? PageName { get; }
    internal bool ChangesPageName { get; }
    // Distinct empty siblings can share an offset; their flow boundaries cannot.
    internal object Boundary { get; }
    internal HtmlRenderBreakEdge Edge { get; }
    /// <summary>Retains authored after provenance when before and after controls share a sibling boundary.</summary>
    internal bool IsAfter { get; }
    /// <summary>The source offset already includes the page-entry spacing for this event.</summary>
    internal bool Projected { get; }
    /// <summary>A realized after boundary must advance constrained following flow.</summary>
    internal bool AdvancesFollowingFlow { get; }
    /// <summary>The empty gap between rows that ends at this break.</summary>
    internal double GapBefore { get; }

    internal HtmlRenderForcedBreak Translate(double offset) => new HtmlRenderForcedBreak(Offset + offset, Target, PageName, ChangesPageName, Boundary, Edge, IsAfter, Projected, AdvancesFollowingFlow, GapBefore);
    internal HtmlRenderForcedBreak AtBoundary(double offset, object boundary, HtmlRenderBreakEdge edge) =>
        new HtmlRenderForcedBreak(offset, Target, PageName, ChangesPageName, boundary, edge, IsAfter, Projected, AdvancesFollowingFlow, GapBefore);
    /// <summary>Marks an authored boundary whose destination spacing is now represented in the retained source.</summary>
    internal HtmlRenderForcedBreak ProjectAt(double offset, bool forceFollowingFlow = false) =>
        new HtmlRenderForcedBreak(offset, Target, PageName, ChangesPageName, Boundary, Edge, IsAfter, projected: true,
            advancesFollowingFlow: AdvancesFollowingFlow || forceFollowingFlow);
}

internal enum HtmlRenderBreakEdge { Interior, Leading, Trailing }

internal sealed class HtmlRenderContinuationGroup {
    internal HtmlRenderContinuationGroup(double startsAfter, double endsAt, double height, IEnumerable<HtmlRenderVisual> visuals) {
        StartsAfter = startsAfter;
        EndsAt = endsAt;
        Height = height;
        Visuals = new List<HtmlRenderVisual>(visuals).AsReadOnly();
    }

    internal double StartsAfter { get; }
    internal double EndsAt { get; }
    internal double Height { get; }
    internal IReadOnlyList<HtmlRenderVisual> Visuals { get; }

    internal bool AppliesAt(double offset) => offset >= StartsAfter - 0.0001D && offset < EndsAt - 0.0001D;

    internal HtmlRenderContinuationGroup Translate(double offsetX, double offsetY) =>
        new HtmlRenderContinuationGroup(
            StartsAfter + offsetY,
            EndsAt + offsetY,
            Height,
            Visuals.Select((visual, index) => visual.Translate(offsetX, 0D, index)));

    internal HtmlRenderContinuationGroup TranslatePaint(double offsetX, double offsetY) =>
        new HtmlRenderContinuationGroup(
            StartsAfter,
            EndsAt,
            Height,
            Visuals.Select(visual => visual.TranslateRelativePaint(offsetX, offsetY, visual.PaintOrder)));
}

internal sealed class HtmlRenderTrailingGroup {
    internal HtmlRenderTrailingGroup(double startsAt, double contentEndsAt, double sourceEndsAt, double height, IEnumerable<HtmlRenderVisual> visuals, double tail = 0D) {
        StartsAt = startsAt;
        ContentEndsAt = contentEndsAt;
        SourceEndsAt = sourceEndsAt;
        Height = height;
        Tail = tail;
        Visuals = new List<HtmlRenderVisual>(visuals).AsReadOnly();
    }

    internal double StartsAt { get; }
    internal double ContentEndsAt { get; }
    internal double SourceEndsAt { get; }
    internal double Height { get; }
    /// <summary>The part of the height that ends the surrounding boxes, which only follows the last occurrence.</summary>
    internal double Tail { get; }
    internal IReadOnlyList<HtmlRenderVisual> Visuals { get; }

    internal bool AppliesAt(double offset) => offset >= StartsAt - 0.0001D && offset < ContentEndsAt - 0.0001D;

    internal HtmlRenderTrailingGroup Translate(double offsetX, double offsetY, double? sourceEndsAt = null) {
        double translatedSourceEnd = SourceEndsAt + offsetY;
        double resolvedSourceEnd = sourceEndsAt ?? translatedSourceEnd;
        return new HtmlRenderTrailingGroup(
            StartsAt + offsetY,
            ContentEndsAt + offsetY,
            resolvedSourceEnd,
            Height + Math.Max(0D, resolvedSourceEnd - translatedSourceEnd),
            Visuals.Select((visual, index) => visual.Translate(offsetX, 0D, index)),
            Tail + Math.Max(0D, resolvedSourceEnd - translatedSourceEnd));
    }

    /// <summary>The occurrence on a page that more rows follow.</summary>
    internal HtmlRenderTrailingGroup WithoutTail() => Tail <= 0.0001D ? this
        : new HtmlRenderTrailingGroup(StartsAt, ContentEndsAt, SourceEndsAt, Height - Tail, Visuals);

    internal HtmlRenderTrailingGroup TranslatePaint(double offsetX, double offsetY) =>
        new HtmlRenderTrailingGroup(
            StartsAt,
            ContentEndsAt,
            SourceEndsAt,
            Height,
            Visuals.Select(visual => visual.TranslateRelativePaint(offsetX, offsetY, visual.PaintOrder)),
            Tail);
}

internal sealed class HtmlRenderLineBreakGroup {
    internal HtmlRenderLineBreakGroup(IEnumerable<double> offsets, int orphans, int widows, bool hasImplicitFinalLine = false, double start = 0D, double end = 0D, bool checkInteriorBreaks = false, bool finalLineMarginBreak = false) {
        Offsets = SortedDistinct(offsets).AsReadOnly();
        Orphans = Math.Max(1, orphans);
        Widows = Math.Max(1, widows);
        HasImplicitFinalLine = hasImplicitFinalLine;
        Start = start;
        End = end;
        CheckInteriorBreaks = checkInteriorBreaks;
        FinalLineMarginBreak = finalLineMarginBreak;
    }

    // Line offsets arrive in ascending order; only other input needs the ordering set.
    private static List<double> SortedDistinct(IEnumerable<double> offsets) {
        var values = new List<double>(offsets);
        for (int index = 1; index < values.Count; index++) {
            if (values[index - 1].CompareTo(values[index]) < 0) continue;
            return new SortedSet<double>(values).ToList();
        }
        return values;
    }

    internal IReadOnlyList<double> Offsets { get; }
    internal int Orphans { get; }
    internal int Widows { get; }
    internal bool HasImplicitFinalLine { get; }
    internal double Start { get; }
    internal double End { get; }
    internal bool CheckInteriorBreaks { get; }
    // Only this paragraph's own trailing margin can exempt its final line.
    internal bool FinalLineMarginBreak { get; }

    internal HtmlRenderLineBreakGroup WithFinalLineMarginBreak() =>
        new HtmlRenderLineBreakGroup(Offsets, Orphans, Widows, HasImplicitFinalLine, Start, End, CheckInteriorBreaks, finalLineMarginBreak: true);

    internal HtmlRenderLineBreakGroup WithInteriorBreaks() =>
        new HtmlRenderLineBreakGroup(Offsets, Orphans, Widows, HasImplicitFinalLine, Start, End, checkInteriorBreaks: true, finalLineMarginBreak: FinalLineMarginBreak);

    internal HtmlRenderLineBreakGroup Translate(double offset) =>
        new HtmlRenderLineBreakGroup(Offsets.Select(value => value + offset), Orphans, Widows, HasImplicitFinalLine, Start + offset, End + offset, CheckInteriorBreaks, FinalLineMarginBreak);
}


internal readonly struct HtmlFloatExclusion {
    internal HtmlFloatExclusion(double x, double y, double width, double height, string side,
        IReadOnlyList<HtmlRenderBreakRange>? gaps = null, AngleSharp.Dom.IElement? element = null) {
        X = x;
        Y = y;
        Width = width;
        Height = height;
        Side = side;
        Gaps = gaps;
        Element = element;
    }

    internal double X { get; }
    internal double Y { get; }
    internal double Width { get; }
    internal double Height { get; }
    internal string Side { get; }
    internal double Right => X + Width;
    internal double Bottom => Y + Height;
    /// <summary>The empty places below the parts of a float that goes on in the next column, by their distance from its top.</summary>
    internal IReadOnlyList<HtmlRenderBreakRange>? Gaps { get; }
    internal AngleSharp.Dom.IElement? Element { get; }
    internal HtmlFloatExclusion Shift(double x, double y) => new HtmlFloatExclusion(X + x, Y + y, Width, Height, Side, Gaps, Element);

    /// <summary>The parts of the height that the content of the float takes.</summary>
    internal IEnumerable<HtmlRenderBreakRange> ContentRanges() {
        double start = Y;
        foreach (HtmlRenderBreakRange gap in Gaps ?? Array.Empty<HtmlRenderBreakRange>()) {
            yield return new HtmlRenderBreakRange(start, Y + gap.Start);
            start = Y + gap.End;
        }
        yield return new HtmlRenderBreakRange(start, Bottom);
    }
}

internal readonly struct HtmlInlineBreakProgress {
    internal HtmlInlineBreakProgress(double offset, int logicalCharacters, IElement? ownerElement = null, bool isBlockEntry = false, double pageStartDiscardableMargin = 0D, bool isBlockExit = false, bool isFlexGap = false, int columnPart = 0) {
        Offset = offset;
        LogicalCharacters = logicalCharacters;
        OwnerElement = ownerElement;
        IsBlockEntry = isBlockEntry;
        IsBlockExit = isBlockExit;
        PageStartDiscardableMargin = pageStartDiscardableMargin;
        IsFlexGap = isFlexGap;
        ColumnPart = columnPart;
    }

    internal double Offset { get; }
    internal int LogicalCharacters { get; }
    internal IElement? OwnerElement { get; }
    internal bool IsBlockEntry { get; }
    // Completed-child margins carry discard metadata, never a resume target.
    internal bool IsBlockExit { get; }
    internal double PageStartDiscardableMargin { get; }
    // Discard metadata for an authored flex gap; never a content resume target.
    internal bool IsFlexGap { get; }
    // Headings that span columns divide their content into parts. The characters count from the start of one.
    internal int ColumnPart { get; }

    internal HtmlInlineBreakProgress InColumnPart(int part) =>
        new(Offset, LogicalCharacters, OwnerElement, IsBlockEntry, PageStartDiscardableMargin, IsBlockExit, IsFlexGap, part);
    internal HtmlInlineBreakProgress Translate(double offset) =>
        new(Offset + offset, LogicalCharacters, OwnerElement, IsBlockEntry, PageStartDiscardableMargin, IsBlockExit, IsFlexGap, ColumnPart);
}
