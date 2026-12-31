namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    /// <summary>
    /// Where a floating table stands that starts above the text it follows. The next layout pass keeps the earlier text of
    /// that page clear of it. FlowTop is where its own place in the text was before that text moved.
    /// </summary>
    private readonly record struct EarlierTextTable(int Page, double Left, double Right, double Top, double Bottom, bool AllowOverlap,
        double FlowTop, EarlierTextTableState State) {
        internal bool IsNear(EarlierTextTable other) => Page == other.Page && State == other.State && AllowOverlap == other.AllowOverlap &&
            Math.Abs(Left - other.Left) <= .001D && Math.Abs(Right - other.Right) <= .001D &&
            Math.Abs(Top - other.Top) <= .001D && Math.Abs(Bottom - other.Bottom) <= .001D;
    }

    private enum EarlierTextTableState {
        /// <summary>The earlier text keeps clear of the table.</summary>
        Clears,
        /// <summary>The text then took its place in the text to a later page, which other changes can also do once.</summary>
        LeftPage,
        /// <summary>The page has no room for both, so the text stays as it is.</summary>
        NoRoom
    }

    private static bool EarlierTextTablesEqual(IReadOnlyDictionary<TableBlock, EarlierTextTable>? previous,
        IReadOnlyDictionary<TableBlock, EarlierTextTable> actual) {
        if (previous == null || previous.Count != actual.Count) return actual.Count == 0 && (previous == null || previous.Count == 0);
        foreach (var entry in actual)
            if (!previous.TryGetValue(entry.Key, out EarlierTextTable before) || !before.IsNear(entry.Value)) return false;
        return true;
    }

    private sealed partial class LayoutContext {
        internal IReadOnlyDictionary<TableBlock, EarlierTextTable>? PreviousEarlierTextTables { get; init; }
        internal Dictionary<TableBlock, EarlierTextTable> EarlierTextTables { get; } = new();

        /// <summary>Keeps the text of a new page clear of the tables that a later place in the text puts on it.</summary>
        private void RegisterEarlierTextTables() {
            if (PreviousEarlierTextTables == null || isRunningContent) return;
            foreach (EarlierTextTable table in PreviousEarlierTextTables.Values)
                if (table.State == EarlierTextTableState.Clears && table.Page == pages.Count + 1)
                    floatingTables.Add((currentPage, table.Left, table.Right, table.Top, table.Bottom, table.AllowOverlap));
        }

        /// <summary>Takes back the area kept for a table once the text reaches the table itself.</summary>
        private EarlierTextTable? TakeEarlierTextTable(TableBlock table) {
            if (PreviousEarlierTextTables == null || isRunningContent || !PreviousEarlierTextTables.TryGetValue(table, out EarlierTextTable earlier)) return null;
            if (earlier.State == EarlierTextTableState.Clears) {
                if (earlier.Page != pages.Count + 1) earlier = earlier with { State = EarlierTextTableState.LeftPage };
                else floatingTables.Remove((currentPage, earlier.Left, earlier.Right, earlier.Top, earlier.Bottom, earlier.AllowOverlap));
            }
            EarlierTextTables[table] = earlier;
            return earlier;
        }

        /// <summary>
        /// Word also keeps the text before a table or frame clear of it, where it is placed on the page and stands higher than its
        /// place in the text. Since Word 2013 layout, the whole table must fit between that place and the end of the text area.
        /// </summary>
        private void ClearEarlierTextOfTable(TableBlock table, PdfTablePosition position, PdfTableStyle style, EarlierTextTable? earlier,
            double left, double tableWidth, double height, double flowTop) {
            bool frame = KeepsFloatOnPage(position), modern = SplitsAtWordTextBottom(position);
            if (isRunningContent || activeColumnFlow != null || !position.UsesWordOutsideEdges && !frame || !position.WrapsText ||
                position.VerticalAnchor == PdfTableAnchor.Flow) return;
            bool clears = earlier is { State: EarlierTextTableState.Clears };
            if (earlier is { State: EarlierTextTableState.NoRoom }) return;
            if (!clears && (y <= flowTop + .001D || flowTop >= GetCurrentFramePageStartY() - .001D)) return;
            // Before Word 2013 layout, the text that moved leaves the table less room as well.
            double placeInText = clears && modern ? earlier!.Value.FlowTop : flowTop;
            bool fits = !modern || (position.StaysWholeOnPage || height <= placeInText - FootnoteBodyBottom + .001D) && y - height >= FootnoteBodyBottom - .001D;
            if (!fits && !clears) return;
            var outside = GetFloatingTableOutsideEdges(position, table, style);
            var distance = GetFloatingTableTextDistances(position);
            double regionLeft = left - outside.Left - distance.Left, regionRight = left + tableWidth + outside.Right + distance.Right;
            double regionTop = y + position.DistanceTop.ToPoints() + position.BorderOutsets.Top;
            double regionBottom = y - height - position.DistanceBottom.ToPoints() - position.BorderOutsets.Bottom;
            if (!ResolveFloatingTableSides(position, ref regionLeft, ref regionRight, regionTop, regionBottom, flowTop)) return;
            if (position.UsesWordOutsideEdges) regionTop += WordFloatingTableContact;
            EarlierTextTables[table] = new EarlierTextTable(pages.Count + 1, regionLeft, regionRight, regionTop, regionBottom, position.AllowOverlap,
                clears ? earlier!.Value.FlowTop : flowTop,
                !fits || earlier is { State: EarlierTextTableState.LeftPage } ? EarlierTextTableState.NoRoom : EarlierTextTableState.Clears);
        }
    }
}
