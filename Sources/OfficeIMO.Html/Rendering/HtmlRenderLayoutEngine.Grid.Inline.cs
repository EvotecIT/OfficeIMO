using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddInlineGridRun(
        IElement element,
        double availableWidth,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        HtmlRenderBoxStyle inlineStyle,
        string? link,
        double inheritedPaintOffsetX,
        double inheritedPaintOffsetY,
        ICollection<HtmlInlineRun> runs) {
        using var pageBoundaries = new DescendantPageBoundaryScope(this, retainsPageBoundaries: false);
        HtmlRenderBoxStyle gridStyle = BlockifyFlexItemStyle(ResolveIntrinsicWidths(element, inlineStyle, availableWidth, depth));
        double outerWidth = ResolveInlineGridWidth(element, availableWidth, gridStyle, depth + 1);
        if (!gridStyle.ExplicitWidth.HasValue) {
            gridStyle = gridStyle.Clone();
            double targetBoxWidth = Math.Max(0.01D, outerWidth - gridStyle.MarginLeft - gridStyle.MarginRight);
            gridStyle.ExplicitWidth = gridStyle.BorderBox
                ? targetBoxWidth
                : Math.Max(0.01D, targetBoxWidth - gridStyle.HorizontalInsets);
        }

        HtmlRenderFlowBlock atomic = LayoutElement(element, outerWidth, gridStyle, parentStyle, depth + 1);
        runs.Add(new HtmlInlineRun(
            atomic,
            inlineStyle,
            link,
            HtmlRenderStyleResolver.DescribeSource(element),
            inheritedPaintOffsetX,
            inheritedPaintOffsetY,
            element,
            atomicBaseline: ResolveInlineBoxBaseline(atomic, inlineStyle)));
    }

    private double ResolveInlineGridWidth(IElement element, double availableWidth, HtmlRenderBoxStyle style, int depth) =>
        ResolveIntrinsicGridWidths(element, availableWidth, style, depth, clampToAvailable: !style.HasIntrinsicWidths).Maximum;

    private (double Minimum, double Maximum) ResolveIntrinsicGridWidths(IElement element, double availableWidth, HtmlRenderBoxStyle style, int depth, bool clampToAvailable = true) =>
        ResolveNestedWidths(NestedMeasurementKind.GridOuterWidths, element, availableWidth, style, depth, clampToAvailable ? 1 : 0,
            (Engine: this, element, availableWidth, style, depth, clampToAvailable),
            static call => call.Engine.ResolveIntrinsicGridWidthsCore(call.element, call.availableWidth, call.style, call.depth, call.clampToAvailable));

    private (double Minimum, double Maximum) ResolveIntrinsicGridWidthsCore(IElement element, double availableWidth, HtmlRenderBoxStyle style, int depth, bool clampToAvailable) {
        double availableOuterWidth = Math.Max(1D, availableWidth);
        double availableBoxWidth = Math.Max(1D, availableOuterWidth - style.MarginLeft - style.MarginRight);
        if (style.ExplicitWidth.HasValue) {
            double definite = clampToAvailable
                ? Math.Min(availableOuterWidth, style.MarginLeft + ResolveBoxWidth(availableBoxWidth, style) + style.MarginRight)
                : ResolveGridMeasuredContribution(style, style.ExplicitWidth.Value - (style.BorderBox ? style.HorizontalInsets : 0D));
            return (definite, definite);
        }

        if (!TryCollectFlexItems(element, availableOuterWidth, style, depth, captureRunningElements: false,
            out List<FlexItem> formattingItems, out _, registerOutOfFlowElements: false)) return (availableOuterWidth, availableOuterWidth);
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        // The final layout knows the width that percentages and automatic repeats need, and reports what it does not support.
        _measuresGridColumns = true;
        List<GridTrack> tracks = ParseGridTracks(style.GridTemplateColumns, availableBoxWidth, percentageReferenceIsDefinite: false, style, source, "grid-template-columns");
        double? declaredContentHeight = ResolveGridDeclaredContentHeight(style);
        List<GridTrack> rows = ParseGridTracks(style.GridTemplateRows, declaredContentHeight ?? 0D, declaredContentHeight.HasValue, style, source, "grid-template-rows");
        IReadOnlyDictionary<string, GridAreaDefinition> areas = ParseGridTemplateAreas(style.GridTemplateAreas, source, out int areaRowCount, out int areaColumnCount);
        IReadOnlyDictionary<string, int> columnLineNames = ParseGridLineNames(style.GridTemplateColumns);
        IReadOnlyDictionary<string, int> rowLineNames = ParseGridLineNames(style.GridTemplateRows);
        int explicitColumns = Math.Max(tracks.Count, areaColumnCount);
        int explicitRows = Math.Max(rows.Count, areaRowCount);
        columnLineNames = AddGridAreaLineNames(columnLineNames, areas, rows: false);
        rowLineNames = AddGridAreaLineNames(rowLineNames, areas, rows: true);
        List<GridItem> items = PlaceGridItems(formattingItems, explicitColumns, explicitRows, style, source, columnLineNames, rowLineNames,
            out int columnCount, out _, out int leadingColumnCount, out int leadingRowCount);
        PrependImplicitGridTracks(tracks, leadingColumnCount, style.GridAutoColumns, availableBoxWidth, false, style, source, "grid-auto-columns");
        columnLineNames = OffsetGridLineNames(columnLineNames, leadingColumnCount);
        rowLineNames = OffsetGridLineNames(rowLineNames, leadingRowCount);
        CollapseEmptyAutoFitColumns(style, items, tracks, ref columnCount);
        EnsureGridTrackCount(tracks, columnCount, style.GridAutoColumns, availableBoxWidth, percentageReferenceIsDefinite: false, style, source, "grid-auto-columns");
        _measuresGridColumns = false;
        List<GridIntrinsicContribution> contributions = CollectGridIntrinsicContributions(items, availableBoxWidth, style.ColumnGap, columnLineNames, rowLineNames, IsRightToLeft(style), depth);
        var measured = new Dictionary<FlexItem, (double Minimum, double Maximum)>();
        List<double> maximumSizes = ResolveGridIntrinsicTrackBases(tracks, contributions, availableBoxWidth, style.ColumnGap,
            includeFractionTracks: true, depth: depth, autoTracksUseMaxContent: true, measurements: measured, fractionsTakeSpanningItems: true);
        List<double> minimumSizes = ResolveGridIntrinsicTrackBases(tracks, contributions, availableBoxWidth, style.ColumnGap,
            includeFractionTracks: true, depth: depth, minimumContribution: true, measurements: measured, fractionsTakeSpanningItems: true);
        ShareGridFractionDemand(tracks, contributions, measured, minimumSizes, maximumSizes, style.ColumnGap, availableBoxWidth, depth);
        return (ResolveWidth(minimumSizes), ResolveWidth(maximumSizes));

        double ResolveWidth(IReadOnlyList<double> sizes) {
            double intrinsicContentWidth = sizes.Sum() + style.ColumnGap * CountGridBaseGaps(tracks);
            if (!clampToAvailable) return ResolveGridMeasuredContribution(style, intrinsicContentWidth);
            double intrinsicBoxWidth = intrinsicContentWidth + style.HorizontalInsets;
            var intrinsicStyle = style.Clone();
            intrinsicStyle.ExplicitWidth = intrinsicStyle.BorderBox ? intrinsicBoxWidth : intrinsicContentWidth;
            double resolvedBoxWidth = ResolveBoxWidth(availableBoxWidth, intrinsicStyle);
            double outerWidth = style.MarginLeft + resolvedBoxWidth + style.MarginRight;
            return Math.Max(1D, clampToAvailable ? Math.Min(availableOuterWidth, outerWidth) : outerWidth);
        }
    }

    /// <summary>Sizes every fractional column by the one that needs the most room for its factor.</summary>
    private void ShareGridFractionDemand(IReadOnlyList<GridTrack> tracks, IReadOnlyList<GridIntrinsicContribution> contributions,
        IReadOnlyDictionary<FlexItem, (double Minimum, double Maximum)> measured, List<double> minimumSizes, List<double> sizes, double gap,
        double availableSize, int depth) {
        bool IsFraction(int index) => tracks[index].Kind == GridTrackKind.Fraction && !tracks[index].IsCollapsed;
        int[] fractions = Enumerable.Range(0, tracks.Count).Where(IsFraction).ToArray();
        if (fractions.Length == 0) return;
        double unit = fractions.Max(index => minimumSizes[index] / Math.Max(1D, tracks[index].Value));
        foreach (GridIntrinsicContribution contribution in contributions) {
            GridItem item = contribution.Item;
            int[] spanned = Enumerable.Range(item.Column, item.ColumnSpan).ToArray();
            if (!spanned.Any(IsFraction)) continue;
            // An item across several columns has no automatic minimum there, so it may not have been measured yet.
            if (!measured.TryGetValue(item.Item, out (double Minimum, double Maximum) widths))
                widths = ResolveGridContentContributions(item.Item, availableSize, depth + 1);
            double demand = widths.Maximum + contribution.EdgeInsets - gap * (item.ColumnSpan - 1)
                - spanned.Where(index => !IsFraction(index)).Sum(index => sizes[index]);
            unit = Math.Max(unit, ResolveGridFractionUnit(tracks, minimumSizes, spanned.Where(IsFraction), demand));
        }
        foreach (int index in fractions) sizes[index] = Math.Max(minimumSizes[index], unit * tracks[index].Value);
    }
}
