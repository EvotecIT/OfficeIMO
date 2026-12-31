namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>The header above and the footer below the rows of a table in one column.</summary>
    /// <param name="Source">The block that holds the table, with the groups that can be repeated.</param>
    /// <param name="Header">The header, or null when the column starts with the table or has no room for it.</param>
    /// <param name="Footer">The footer, or null when the column shows the one of the table itself.</param>
    private sealed record ColumnTableRepeats(HtmlRenderFlowBlock Source, HtmlRenderContinuationGroup? Header, HtmlRenderTrailingGroup? Footer) {
        internal double Above => Header?.Height ?? 0D;
        internal double Below => Footer?.Height ?? 0D;
    }

    /// <summary>
    /// A header or footer that takes more than a quarter of the column in which its table starts stays in its place,
    /// as browsers do.
    /// </summary>
    private static bool IsRepeatedInColumns(double height, double tableStart, Func<double, double> columnHeightAt) =>
        height > 0D && height <= columnHeightAt(tableStart) / 4D + 0.0001D;

    /// <summary>Finds the header to repeat above the rows that continue in a column.</summary>
    private static HtmlRenderContinuationGroup? FindColumnTableHeader(HtmlRenderFlowBlock? block, double start, Func<double, double> columnHeightAt) =>
        block == null || block.ContinuationGroups.Count == 0 || start <= 0.0001D ? null
            : HtmlRenderFragmentIndex.ContinuationGroups(block, start).FirstOrDefault(group => group.AppliesAt(start)
                && group.Visuals.Count > 0 && IsRepeatedInColumns(group.Height, group.StartsAfter, columnHeightAt));

    /// <summary>Finds the footer to repeat below the rows of a table that a column end divides.</summary>
    private static HtmlRenderTrailingGroup? FindColumnTableFooter(HtmlRenderFlowBlock? block, double start, double end,
        Func<double, double> columnHeightAt) {
        if (block == null || block.TrailingGroups.Count == 0) return null;
        foreach (HtmlRenderTrailingGroup group in HtmlRenderFragmentIndex.TrailingGroups(block, start, end)) {
            if (group.Visuals.Count == 0 || end <= group.StartsAt + 0.0001D || start >= group.ContentEndsAt - 0.0001D) continue;
            HtmlRenderTrailingGroup footer = group.WithoutTail();
            if (end < Math.Min(group.SourceEndsAt, group.ContentEndsAt + footer.Height) - 0.0001D
                && IsRepeatedInColumns(footer.Height, footer.StartsAt, columnHeightAt)) return footer;
        }
        return null;
    }

    /// <summary>
    /// Ends the rows of a column where their repeated footer still fits. Without room for a row above it, the table
    /// starts in the next column, or continues without the footer when the column has nothing else.
    /// </summary>
    private double ReserveColumnTableFooter(HtmlRenderFlowBlock block, ColumnFlowBreaks source, double blockStart, double start, double end,
        double available, double maximumEnd, Func<double, double> columnHeightAt, double freshHeight, bool freshColumn, HtmlFragmentationScope scope,
        Func<double, double>? edgesBelow, out HtmlRenderTrailingGroup? footer) {
        double unreserved = end;
        while ((footer = FindColumnTableFooter(block, start, end, columnHeightAt)) != null) {
            CheckCancellation();
            ChargeLayoutOperation("column table footer");
            // A forced break can already leave the room.
            if (Math.Abs(end - maximumEnd) <= 0.0001D && end <= footer.ContentEndsAt + 0.0001D
                && end + footer.Height + (edgesBelow?.Invoke(blockStart + end) ?? 0D) <= start + available + 0.0001D) return end;
            var reserved = new HtmlRenderTrailingGroup(footer.StartsAt + blockStart, footer.ContentEndsAt + blockStart,
                footer.SourceEndsAt + blockStart, footer.Height, Array.Empty<HtmlRenderVisual>());
            double cut = Find(available - footer.Height, Math.Min(maximumEnd, footer.ContentEndsAt), reserved);
            if (cut > Math.Max(start, footer.StartsAt) + 0.0001D) return cut;
            if (footer.StartsAt <= start + 0.0001D) {
                footer = null;
                return freshColumn ? unreserved : start;
            }
            end = Find(available, Math.Min(maximumEnd, footer.StartsAt), null);
            if (end > start + 0.0001D) continue;
            footer = null;
            return freshColumn ? unreserved : start;
        }
        return end;

        double Find(double room, double limit, HtmlRenderTrailingGroup? reserved) => room <= 0.0001D ? start
            : FindFragmentEnd(source.Metrics, blockStart + start, room, blockStart + limit, freshHeight, reserved, scope,
                freshColumn, edgesBelow) - blockStart;
    }

    /// <summary>Gets the room that repeated headers and footers add to the content between two forced column breaks.</summary>
    private double ResolveRepeatedTableHeight(ColumnFlowBreaks source, ColumnForcedBoundary? before, ColumnForcedBoundary? after) {
        double height = 0D;
        if (Find(before, out double offset) is { } first)
            height += first.ContinuationGroups.FirstOrDefault(group => offset > 0.0001D && group.AppliesAt(offset))?.Height ?? 0D;
        if (Find(after, out offset) is { } last)
            height += last.TrailingGroups.FirstOrDefault(group => offset > group.StartsAt + 0.0001D && group.AppliesAt(offset))?.WithoutTail().Height ?? 0D;
        return height;

        HtmlRenderFlowBlock? Find(ColumnForcedBoundary? boundary, out double local) {
            local = 0D;
            if (boundary == null) return null;
            int index = 0;
            for (double start = 0D; index < source.Children.Count; start += source.Children[index++].Height) {
                local = boundary.Offset - start;
                if (local < source.Children[index].Height - 0.0001D) return source.RepeatedTables(index, QualifySharedTableRepetition);
            }
            return null;
        }
    }

    /// <summary>Adds the repeated header and footer to the rows of one column.</summary>
    private IReadOnlyList<HtmlRenderVisual> SliceRepeatedColumnTable(MultiColumnFragment fragment, PagedBackgroundWindow? window) {
        ColumnTableRepeats repeats = fragment.Repeats!;
        HtmlRenderSemanticGroup? header = repeats.Header == null ? null : RepeatedTable(repeats.Header.Visuals);
        HtmlRenderSemanticGroup? footer = repeats.Footer == null ? null : RepeatedTable(repeats.Footer.Visuals);
        _tablesRepeatedInsideEffects.TryGetValue(repeats.Source, out ISet<string>? owners);
        bool placesHeader = header?.StructureElementKey is { } headerOwner && owners?.Contains(headerOwner) == true;
        bool placesFooter = footer?.StructureElementKey is { } footerOwner && owners?.Contains(footerOwner) == true;
        DividedBoxes? boxes = ResolveDividedBoxes(fragment.Block);
        if (boxes != null || placesHeader || placesFooter) {
            _boxDivision = new BoxDivision(boxes, fragment.Start, fragment.End, fragment.BackgroundWindowEnd ?? fragment.End,
                fragment.RepeatsEdges, fragment.RepeatsEdges) {
                RetainsParts = true,
                Header = placesHeader ? repeats.Header : null,
                HeaderOwner = header?.StructureElementKey,
                Footer = placesFooter ? repeats.Footer : null,
                FooterOwner = footer?.StructureElementKey,
                PageHeader = repeats.Header,
                PageFooter = repeats.Footer
            };
        }
        var visuals = new List<HtmlRenderVisual>();
        if (repeats.Header != null && !placesHeader) Add(repeats.Header.Visuals, -repeats.Above);
        Add(SliceBlockVisuals(fragment.Block, fragment.Start, fragment.End, window), 0D);
        if (repeats.Footer != null && !placesFooter) Add(repeats.Footer.Visuals, fragment.End - fragment.Start);
        return OrderRepeatedTableFragmentPaint(visuals).ToArray();

        void Add(IEnumerable<HtmlRenderVisual> added, double y) {
            foreach (HtmlRenderVisual visual in added) visuals.Add(visual.Translate(0D, y, visuals.Count));
        }
    }
}
