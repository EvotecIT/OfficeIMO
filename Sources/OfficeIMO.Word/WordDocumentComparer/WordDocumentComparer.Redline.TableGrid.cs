using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public static partial class WordDocumentComparer {
        // Column edges this close, in twentieths of a point, are one edge. Word's own grids differ by a few from rounding.
        private const int SameColumnEdge = 15;
        // More columns than this don't open in Word.
        private const int MaximumGridColumns = 63;
        // Far wider than any page. A damaged document can ask for more than adds up.
        private const int MaximumColumnWidth = 100_000;

        /// <summary>
        /// Gives a table that shows rows or cells of both documents one grid with the column edges of both, and lets each cell span
        /// the columns between its own edges. Rows of the original that count their columns in another grid would otherwise
        /// squeeze every column. The grid and the spans there were before are recorded, so rejecting brings them back.
        /// The pieces of a split table get the same grid.
        /// </summary>
        private static void AlignTableGrid(List<OfficeXmlNode> pieces, WordComparisonOptions options) {
            OfficeXmlNode grid = pieces[0].Child(W, "tblGrid"), previousGrid = grid.Child(W, "tblGridChange").Child(W, "tblGrid");
            List<int> columns = GridColumns(grid), previousColumns = previousGrid.Exists ? GridColumns(previousGrid) : columns;
            if (!IsUsable(columns) || !IsUsable(previousColumns)) return;
            int total = columns.Sum();

            List<OfficeXmlNode> rows = pieces.SelectMany(TableRows).ToList();
            var places = new List<(OfficeXmlNode Row, bool Removed, List<int> Edges)>();
            bool differs = false;
            foreach (OfficeXmlNode row in rows) {
                bool removed = row.Child(W, "trPr").Child(W, "del").Exists;
                List<int> spans = GridSpans(row), own = removed ? previousColumns : columns;
                int needed = spans.Sum();
                bool fits = needed <= own.Count;
                // Accepting takes these cells away and leaves the others, which then need the edited table's own columns.
                if (!fits && RowCells(row).Any(cell => cell.Child(W, "tcPr").Child(W, "cellDel").Exists)) return;
                differs |= !fits || removed && own.Count != columns.Count;
                // A row with cells of both documents follows the original's columns, so such rows keep lining up with each other.
                places.Add((row, removed, fits ? EdgesInGrid(spans, own)
                    : needed <= previousColumns.Count ? EdgesInGrid(spans, previousColumns)
                    : EdgesByWidth(row, total)));
            }
            if (!differs) return;

            var edges = new List<int> { 0 };
            foreach (int edge in places.SelectMany(place => place.Edges).Concat(EdgesInGrid(columns.Select(_ => 1).ToList(), columns)).OrderBy(edge => edge)) {
                if (edge - edges[edges.Count - 1] > SameColumnEdge) edges.Add(edge);
            }
            if (edges.Count - 1 > MaximumGridColumns) return;
            var spansOf = new List<List<int>>();
            foreach (var place in places) {
                var spans = new List<int>();
                for (int index = 1; index < place.Edges.Count; index++) {
                    int span = ColumnAt(place.Edges[index]) - ColumnAt(place.Edges[index - 1]);
                    // A cell or gap narrower than the tolerance has no column of its own.
                    if (span <= 0 && place.Edges[index] > place.Edges[index - 1]) return;
                    spans.Add(span);
                }
                spansOf.Add(spans);
            }
            // The cells of a vertical merge have to stay under each other.
            if (AlignedMerges(rows, rows.Select(GridSpans).ToList()).Except(AlignedMerges(rows, spansOf)).Any()) return;

            foreach (OfficeXmlNode table in pieces) {
                OfficeXmlNode tableBefore = Holding(table, "tblGrid");
                grid = table.Child(W, "tblGrid");
                grid.RemoveChildren(W, "gridCol");
                OfficeXmlNode change = grid.Child(W, "tblGridChange");
                for (int index = 1; index < edges.Count; index++) {
                    OfficeXmlNode column = grid.CreateElement(W, "gridCol");
                    column.SetAttribute(W, "w", (edges[index] - edges[index - 1]).ToString(System.Globalization.CultureInfo.InvariantCulture));
                    grid.InsertBefore(column, change);
                }
                TrackTableProperties(tableBefore, table, "tblGrid", options);
            }
            for (int index = 0; index < rows.Count; index++) ApplySpans(rows[index], spansOf[index], options);

            static bool IsUsable(List<int> widths) => widths.Count is > 0 and <= MaximumGridColumns && widths.All(width => width is > 0 and <= MaximumColumnWidth);

            // The last edge at or before a place, or the next one when that is nearer.
            int ColumnAt(int place) {
                int found = edges.BinarySearch(place);
                if (found >= 0) return found;
                int next = ~found;
                return next >= edges.Count || place - edges[next - 1] <= edges[next] - place ? next - 1 : next;
            }
        }

        /// <summary>The cells that continue a vertical merge right under a cell with the same columns.</summary>
        private static HashSet<OfficeXmlNode> AlignedMerges(List<OfficeXmlNode> rows, List<List<int>> spans) {
            var aligned = new HashSet<OfficeXmlNode>();
            var above = new Dictionary<int, int>();
            for (int row = 0; row < rows.Count; row++) {
                var places = new Dictionary<int, int>();
                List<OfficeXmlNode> cells = RowCells(rows[row]);
                int column = spans[row][0];
                for (int index = 0; index < cells.Count; index++) {
                    int span = spans[row][index + 1];
                    OfficeXmlNode merge = cells[index].Child(W, "tcPr").Child(W, "vMerge");
                    if (merge.Exists && WVal(merge) != "restart" && above.TryGetValue(column, out int covered) && covered == span) aligned.Add(cells[index]);
                    places[column] = span;
                    column += span;
                }
                above = places;
            }
            return aligned;
        }

        private static List<int> GridColumns(OfficeXmlNode grid) =>
            grid.Children(W, "gridCol").ToList().Select(column => int.TryParse(Int32Text(column.Attribute(W, "w")), out int width) ? width : 0).ToList();

        /// <summary>The columns a row spans: the gap before its cells, each cell, and the gap after them.</summary>
        private static List<int> GridSpans(OfficeXmlNode row) {
            OfficeXmlNode properties = row.Child(W, "trPr");
            var spans = new List<int> { Limited(properties.Child(W, "gridBefore"), 0) };
            spans.AddRange(RowCells(row).Select(cell => Limited(cell.Child(W, "tcPr").Child(W, "gridSpan"), 1)));
            spans.Add(Limited(properties.Child(W, "gridAfter"), 0));
            return spans;

            static int Limited(OfficeXmlNode count, int fallback) => Math.Min(Math.Max(fallback, GridCount(count, fallback)), MaximumGridColumns + 1);
        }

        private static List<int> EdgesInGrid(List<int> spans, List<int> columns) {
            var edges = new List<int> { 0 };
            int column = 0, place = 0;
            foreach (int span in spans) {
                for (int end = column + span; column < end; column++) place += columns[column];
                edges.Add(place);
            }
            return edges;
        }

        /// <summary>
        /// The edges of a row with cells of both documents, by the widths the cells ask for, within the width of the table.
        /// </summary>
        private static List<int> EdgesByWidth(OfficeXmlNode row, int total) {
            List<int> widths = RowCells(row).Select(cell => cell.Child(W, "tcPr").Child(W, "tcW") is var width && width.Attribute(W, "type") is null or "dxa" &&
                int.TryParse(Int32Text(width.Attribute(W, "w")), out int value) && value > 0 ? value : 0).ToList();
            int known = widths.Count(width => width > 0), average = known == 0 ? 1 : Math.Max(1, (int)(widths.Sum(width => (long)width) / known));
            for (int index = 0; index < widths.Count; index++) {
                if (widths[index] == 0) widths[index] = average;
            }
            long sum = widths.Sum(width => (long)width), place = 0;
            var edges = new List<int> { 0, 0 };
            foreach (int width in widths) {
                place += width;
                edges.Add((int)(place * total / sum));
            }
            edges.Add(total);
            return edges;
        }

        private static void ApplySpans(OfficeXmlNode row, List<int> spans, WordComparisonOptions options) {
            List<OfficeXmlNode> cells = RowCells(row);
            bool added = row.Child(W, "trPr").Child(W, "ins").Exists;
            int before = spans[0], after = spans[spans.Count - 1];
            bool changed = false;
            OfficeXmlNode rowBefore = Holding(row, "trPr");
            var cellsBefore = cells.Select(cell => Holding(cell, "tcPr")).ToList();
            foreach (var gap in new[] { (Name: "gridBefore", Count: before), (Name: "gridAfter", Count: after) }) {
                OfficeXmlNode node = row.Child(W, "trPr").Child(W, gap.Name);
                if (!node.Exists || GridCount(node, 0) == gap.Count) continue;
                node.SetAttribute(W, "val", gap.Count.ToString(System.Globalization.CultureInfo.InvariantCulture));
                changed = true;
            }
            for (int index = 0; index < cells.Count; index++) {
                OfficeXmlNode properties = cells[index].Child(W, "tcPr"), span = properties.Child(W, "gridSpan");
                if (Math.Max(1, GridCount(span, 1)) == spans[index + 1]) continue;
                changed = true;
                if (spans[index + 1] <= 1) {
                    span.Remove();
                    continue;
                }
                if (properties.IsNone) properties = cells[index].InsertBefore(cells[index].CreateElement(W, "tcPr"), cells[index].FirstChild);
                if (span.IsNone) span = properties.InsertOrdered(properties.CreateElement(W, "gridSpan"), WTcPrView.Order);
                span.SetAttribute(W, "val", spans[index + 1].ToString(System.Globalization.CultureInfo.InvariantCulture));
            }
            // Rejecting takes an added row away, so it needs no record.
            if (!changed || added) return;
            TrackTableProperties(rowBefore, row, "trPr", options);
            for (int index = 0; index < cells.Count; index++) TrackTableProperties(cellsBefore[index], cells[index], "tcPr", options);
        }

        /// <summary>An element of the same kind that holds a copy of these properties as they are now.</summary>
        private static OfficeXmlNode Holding(OfficeXmlNode owner, string properties) {
            OfficeXmlNode holder = owner.CreateElement(W, owner.LocalName), current = owner.Child(W, properties);
            if (current.Exists) holder.Append(ImportWordDiffElement(holder, current));
            return holder;
        }
    }
}
