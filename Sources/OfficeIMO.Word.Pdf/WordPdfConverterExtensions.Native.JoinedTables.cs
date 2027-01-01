using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The column edges of fixed tables that follow each other without a paragraph between them.</summary>
    private sealed class NativeJoinedColumns {
        private readonly int[] _edges;
        private readonly double[] _positions;

        private NativeJoinedColumns(OfficeXmlNode width, int[] edges, float[] columns, bool[] single) {
            Width = width;
            _edges = edges;
            Single = single;
            Columns = columns.Select(column => (double)column).ToArray();
            _positions = new double[edges.Length];
        }

        /// <summary>The preferred width of the first table, which holds for all of them.</summary>
        internal OfficeXmlNode Width { get; }
        internal double[] Columns { get; }
        /// <summary>The columns that are a whole cell somewhere, and so keep its margins.</summary>
        internal bool[] Single { get; }
        /// <summary>The first edge of the stored grids that a cell of any of the tables starts at, in points.</summary>
        internal double Start => _edges[0] / 20D;

        internal void Place(double[] widths) {
            for (int column = 0; column < widths.Length; column++) _positions[column + 1] = _positions[column] + widths[column];
        }

        /// <summary>Where an edge of a stored grid ends up. One that no cell uses falls together with the edge before it.</summary>
        internal double PositionOf(int edge) {
            int index = Array.BinarySearch(_edges, edge);
            return _positions[index >= 0 ? index : Math.Max(0, ~index - 1)];
        }

        internal static NativeJoinedColumns? Create(IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> tables) {
            var cells = new List<(int Start, int End, float Width, bool IsAuthored)>();
            var skipped = new List<(int Start, int End, float Width)>();
            var shared = new HashSet<int>();
            foreach (var (table, rows) in tables) {
                int[] grid = ReadNativeGridEdges(table);
                foreach (OfficeXmlNode row in rows) {
                    OfficeXmlNode properties = row.WChild("trPr");
                    int column = Math.Max(0, WordXml.ParseInt32(properties.ChildVal("gridBefore")) ?? 0);
                    if (column >= grid.Length) return null;
                    Skip(0, column, properties.WChild("wBefore"));
                    foreach (OfficeXmlNode cell in row.Children(WordXml.W, "tc")) {
                        OfficeXmlNode cellProperties = cell.WChild("tcPr");
                        if (cellProperties.WChild("hMerge").Exists) return null;
                        int end = column + Math.Max(1, WordXml.ParseInt32(cellProperties.ChildVal("gridSpan")) ?? 1);
                        if (end >= grid.Length) return null;
                        OfficeXmlNode width = cellProperties.WChild("tcW");
                        if (WordTableWidthNative.ResolveCellType(width) == "pct") shared.Add(grid[end]);
                        double? points = WordTableWidthNative.AbsoluteCellPoints(width);
                        cells.Add((grid[column], grid[end], (float)(points ?? (grid[end] - grid[column]) / 20D), points.HasValue));
                        column = end;
                    }
                    int after = Math.Max(0, WordXml.ParseInt32(properties.ChildVal("gridAfter")) ?? 0);
                    Skip(column, Math.Min(after, grid.Length - 1 - column) + column, properties.WChild("wAfter"));
                }

                void Skip(int start, int end, OfficeXmlNode width) {
                    if (WordTableWidthNative.ResolveType(width) == "dxa" && ConvertNativeTwipsToPoints(width.WAttr("w")) is > 0D and double points)
                        skipped.Add((grid[start], grid[end], (float)points));
                }
            }
            if (cells.Count == 0) return null;
            // As in a single table, the room that a row leaves out counts only over columns that some cell uses, and not where a percentage does.
            int first = cells.Min(cell => cell.Start), last = cells.Max(cell => cell.End);
            foreach (var (start, end, width) in skipped)
                if (Math.Min(end, last) > Math.Max(start, first) && !shared.Contains(Math.Min(end, last))) cells.Add((Math.Max(start, first), Math.Min(end, last), width, true));
            int[] edges = cells.SelectMany(cell => new[] { cell.Start, cell.End }).Distinct().OrderBy(edge => edge).ToArray();
            float[] stored = edges.Skip(1).Select((edge, index) => (edge - edges[index]) / 20F).ToArray();
            List<TableLayoutCache.FixedCellWidth> widths = cells.ConvertAll(cell => {
                int start = Array.BinarySearch(edges, cell.Start);
                return new TableLayoutCache.FixedCellWidth(start, Array.BinarySearch(edges, cell.End) - start, cell.Width, cell.IsAuthored);
            });
            var single = new bool[stored.Length];
            foreach (TableLayoutCache.FixedCellWidth cell in widths) if (cell.Span == 1) single[cell.Column] = true;
            return new NativeJoinedColumns(tables[0].Table.WChild("tblPr").WChild("tblW"), edges,
                TableLayoutCache.ResolveFixedColumns(widths, stored), single);
        }
    }

    /// <summary>
    /// Gives a fixed table the columns it shares with the fixed tables right before and after it. Word lays such tables out as one
    /// when they have the same style and reading order: cells of any of them that end at the same place of the stored grids
    /// settle one edge, and the width of the first table counts for all.
    /// </summary>
    private static void ApplyNativeJoinedTableColumns(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style,
        NativeDocumentDefaults defaults, NativeTableStyleDefaults tableStyleDefaults, double? contentWidth) {
        if (style.AutoFitColumns || style.Position != null || style.ColumnWidths == null || layout.ColumnWidths.Length == 0 || !HasNativeFixedColumns(table)) return;
        OfficeXmlNode node = table.Node(), firstRow = GetNativeLayoutRows(table)[0];
        if (!JoinsNativeTable(node, PreviousNativeTable(node)) && !JoinsNativeTable(node, NextNativeTable(node))) return;
        if (defaults.JoinedColumns?.TryGetValue((firstRow, contentWidth), out NativeJoinedColumns? joined) != true) {
            IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> tables = CollectNativeJoinedTables(table);
            joined = tables.Count > 1 ? NativeJoinedColumns.Create(tables) : null;
            joined?.Place(ResolveNativeJoinedWidths(joined, style, ResolveNativeTablePreferredWidthType(joined.Width) == "pct"
                ? GetNativePercentageReferenceWidth(table, layout, style, contentWidth, tableStyleDefaults) * GetNativeTablePreferredWidthPercent(joined.Width)
                : GetNativeTablePreferredWidth(joined.Width, contentWidth)));
            if (defaults.JoinedColumns != null)
                foreach (var part in tables) defaults.JoinedColumns[(part.Rows[0], contentWidth)] = joined;
        }
        if (joined == null) return;

        int[] grid = ReadNativeGridEdges(node);
        int first = layout.SkippedColumns, columns = layout.ColumnWidths.Length;
        if (first + columns >= grid.Length) return;
        double start = joined.PositionOf(grid[first]);
        if (start > .5D && MapNativeTableAlignment(ResolveNativeTableAlignment(table, tableStyleDefaults)) != OfficeAlignment.Left) return;
        // The tables start where the first of their cells does, however many columns this one leaves out itself.
        style.HorizontalOffset += OfficeLength.Points(start + GetNativeSkippedStart(table, joined.Start, tableStyleDefaults) -
            GetNativeSkippedStart(table, grid[first] / 20D, tableStyleDefaults));
        style.ColumnWidths = Enumerable.Range(first, columns).Select(column =>
            (OfficeLength?)OfficeLength.Points(Math.Max(.001D, joined.PositionOf(grid[column + 1]) - joined.PositionOf(grid[column])))).ToList();
        style.MaxWidth = OfficeLength.Points(style.ColumnWidths.Sum(width => width!.Value.ToPoints()) + (columns - 1) * style.CellSpacing.ToPoints());
    }

    private static double[] ResolveNativeJoinedWidths(NativeJoinedColumns joined, PdfCore.PdfTableStyle style, double? authored) {
        double minimum = style.EffectiveCellPaddingLeft + style.EffectiveCellPaddingRight + NativeMinimumCellTextWidth;
        double[] columns = joined.Columns.Select((width, column) => joined.Single[column] ? Math.Max(width, minimum) : width).ToArray();
        double total = columns.Sum();
        if (authored is not { } available || total <= 0D) return columns;
        return total > available
            ? ShrinkNativeColumnsToMinimums(columns, columns.Select(_ => minimum).ToArray(), available) ?? columns
            : columns.Select(width => width * available / total).ToArray();
    }

    /// <summary>The run of fixed rows that the table, or its rows in use, belong to: whole tables, and the last or first rows of the outer ones.</summary>
    private static IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> CollectNativeJoinedTables(WordTable table) {
        OfficeXmlNode node = table.Node();
        List<OfficeXmlNode> own = GetNativeLayoutRows(table), all = NativeTableRows(node);
        var tables = new List<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> { (node, own) };
        bool open = all.Count > 0 && own[0] == all[0];
        for (OfficeXmlNode current = node, previous; open && JoinsNativeTable(current, previous = PreviousNativeTable(current)); current = previous) {
            List<OfficeXmlNode> rows = NativeTableRows(previous);
            var joined = rows.AsEnumerable().Reverse().TakeWhile(HasNativeFixedRow).Reverse().ToList();
            if (joined.Count == 0) break;
            tables.Insert(0, (previous, joined));
            open = joined.Count == rows.Count;
        }
        open = all.Count > 0 && own[own.Count - 1] == all[all.Count - 1];
        for (OfficeXmlNode current = node, next; open && JoinsNativeTable(current, next = NextNativeTable(current)); current = next) {
            List<OfficeXmlNode> rows = NativeTableRows(next);
            var joined = rows.TakeWhile(HasNativeFixedRow).ToList();
            if (joined.Count == 0) break;
            tables.Add((next, joined));
            open = joined.Count == rows.Count;
        }
        return tables;
    }

    private static bool HasNativeFixedRow(OfficeXmlNode row) =>
        row.Parent.WChild("tblPr").WChild("tblLayout").WAttr("type") == "fixed" || HasNativeFixedColumns(row);

    private static bool JoinsNativeTable(OfficeXmlNode table, OfficeXmlNode other) {
        if (other.IsNone) return false;
        OfficeXmlNode properties = table.WChild("tblPr"), otherProperties = other.WChild("tblPr");
        return !IsNativeFloatingTablePosition(properties.WChild("tblpPr")) && !IsNativeFloatingTablePosition(otherProperties.WChild("tblpPr")) &&
            properties.ChildVal("tblStyle") == otherProperties.ChildVal("tblStyle") &&
            WordConverterNodes.IsTableRightToLeft(properties) == WordConverterNodes.IsTableRightToLeft(otherProperties) &&
            (GetNativeTableLeftIndent(properties.WChild("tblInd")) ?? 0D) == (GetNativeTableLeftIndent(otherProperties.WChild("tblInd")) ?? 0D);
    }

    private static OfficeXmlNode PreviousNativeTable(OfficeXmlNode table) {
        OfficeXmlNode node = table.PreviousSibling;
        while (IsNativeBookmarkMark(node)) node = node.PreviousSibling;
        return node.Exists && node.Is(WordXml.W, "tbl") ? node : default;
    }

    private static OfficeXmlNode NextNativeTable(OfficeXmlNode table) {
        OfficeXmlNode node = table.NextSibling;
        while (IsNativeBookmarkMark(node)) node = node.NextSibling;
        return node.Exists && node.Is(WordXml.W, "tbl") ? node : default;
    }

    private static bool IsNativeBookmarkMark(OfficeXmlNode node) =>
        node.Exists && (node.Is(WordXml.W, "bookmarkStart") || node.Is(WordXml.W, "bookmarkEnd"));

    /// <summary>The rows in use of the table with its hidden ones, whose cells size the columns like those of any other row.</summary>
    private static List<OfficeXmlNode> GetNativeLayoutRows(WordTable table) =>
        (GetNativeTableRowGroup(table)?.Rows ?? table.Rows).Select(row => row.Node()).ToList();

    private static List<OfficeXmlNode> NativeTableRows(OfficeXmlNode table) {
        var rows = new List<OfficeXmlNode>();
        foreach (OfficeXmlNode row in table.Children(WordXml.W, "tr")) rows.Add(row);
        return rows;
    }

    /// <summary>The edges of the stored grid in twips from the start of the table.</summary>
    private static int[] ReadNativeGridEdges(OfficeXmlNode table) {
        var edges = new List<int> { 0 };
        foreach (OfficeXmlNode column in table.WChild("tblGrid").Children(WordXml.W, "gridCol"))
            edges.Add(edges[edges.Count - 1] + Math.Max(0, WordXml.ParseWholeTwips(column.WAttr("w")) ?? 0));
        return edges.ToArray();
    }
}
