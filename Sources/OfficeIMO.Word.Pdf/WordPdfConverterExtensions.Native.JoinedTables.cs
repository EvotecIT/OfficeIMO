using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>The column edges of fixed tables that follow each other without a paragraph between them.</summary>
    private sealed class NativeJoinedColumns {
        private readonly long[] _edges;
        private readonly double[] _positions;

        private NativeJoinedColumns(OfficeXmlNode width, long[] edges, float[] columns, List<double?>? fractions, bool[] hasPreferences) {
            Width = width;
            _edges = edges;
            Columns = columns.Select(column => (double)column).ToArray();
            Fractions = fractions;
            Preferred = Columns.Select((column, index) => hasPreferences[index] || fractions?[index] == null ? Math.Max(.001D, column) : (double?)null).ToList();
            _positions = new double[edges.Length];
        }

        /// <summary>The preferred width of the first table, which holds for all of them.</summary>
        internal OfficeXmlNode Width { get; }
        internal double[] Columns { get; }
        /// <summary>The percentage of each column when cells have those, and the widths that other cells and columns ask for beside them.</summary>
        internal List<double?>? Fractions { get; }
        internal List<double?> Preferred { get; }
        /// <summary>The first edge of the stored grids that a cell of any of the tables starts at, in points.</summary>
        internal double Start => GetNativeGridEdgePoints(_edges[0]);

        internal void Place(double[] widths) {
            for (int column = 0; column < widths.Length; column++) _positions[column + 1] = _positions[column] + widths[column];
        }

        /// <summary>The place of an edge of a stored grid among the shared ones, or a negative number when no cell uses it.</summary>
        internal int IndexOf(long edge) => Array.BinarySearch(_edges, edge);

        /// <summary>Where an edge of a stored grid ends up. One that no cell uses falls together with the edge before it.</summary>
        internal double PositionOf(long edge) {
            int index = IndexOf(edge);
            return _positions[index >= 0 ? index : Math.Max(0, ~index - 1)];
        }

        /// <summary>The shared columns, or null when they don't fit together or a merged percentage leaves open how its columns share it.</summary>
        internal static NativeJoinedColumns? Create(IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> tables) {
            var cells = new List<(long Start, long End, float Width, bool IsAuthored, double? Percent)>();
            var skipped = new List<(long Start, long End, float Width)>();
            foreach (var (table, rows) in tables) {
                long[] grid = ReadNativeGridEdges(table);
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
                        double? points = WordTableWidthNative.AbsoluteCellPoints(width);
                        cells.Add((grid[column], grid[end], (float)(points ?? GetNativeGridEdgePoints(grid[end]) - GetNativeGridEdgePoints(grid[column])), points.HasValue,
                            GetNativeTableCellPreferredWidthPercent(width)));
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
            // As in a single table, the room that a row leaves out counts only over columns that some cell uses.
            long first = cells.Min(cell => cell.Start), last = cells.Max(cell => cell.End);
            int own = cells.Count;
            foreach (var (start, end, width) in skipped)
                if (Math.Min(end, last) > Math.Max(start, first)) cells.Add((Math.Max(start, first), Math.Min(end, last), width, true, null));
            long[] edges = cells.SelectMany(cell => new[] { cell.Start, cell.End }).Distinct().OrderBy(edge => edge).ToArray();
            float[] stored = edges.Skip(1).Select((edge, index) => (float)(GetNativeGridEdgePoints(edge) - GetNativeGridEdgePoints(edges[index]))).ToArray();
            var columns = cells.ConvertAll(cell => {
                int start = Array.BinarySearch(edges, cell.Start);
                return (Column: start, Span: Array.BinarySearch(edges, cell.End) - start, cell.Width, cell.IsAuthored, cell.Percent);
            });
            if (columns.Take(own).Any(cell => cell.Percent == null)) {
                var settled = new bool[stored.Length];
                foreach (var cell in columns.Where(cell => cell.Percent != null).OrderBy(cell => cell.Span)) {
                    if (Enumerable.Range(cell.Column, cell.Span).Count(column => !settled[column]) > 1) return null;
                    for (int column = cell.Column; column < cell.Column + cell.Span; column++) settled[column] = true;
                }
            }
            var hasPreferences = new bool[stored.Length];
            foreach (var cell in columns.Take(own))
                for (int column = cell.Column; column < cell.Column + cell.Span; column++) hasPreferences[column] |= cell.Percent == null;
            // As in a single table, percentages are shares of the whole and settle by themselves.
            return new NativeJoinedColumns(tables[0].Table.WChild("tblPr").WChild("tblW"), edges,
                TableLayoutCache.ResolveFixedColumns(columns.Where(cell => cell.Percent == null)
                    .Select(cell => new TableLayoutCache.FixedCellWidth(cell.Column, cell.Span, cell.Width, cell.IsAuthored)).ToList(), stored),
                CreateNativeColumnWidthFractions(columns.Take(own).Select(cell => (cell.Percent, cell.Column, cell.Span)).ToList(), stored.Length, hasFixedColumns: true),
                hasPreferences);
        }
    }

    /// <summary>
    /// Gives a fixed table the columns it shares with the fixed tables right before and after it. Word lays such tables out as one
    /// when they have the same style and reading order: cells of any of them that end at the same place of the stored grids
    /// settle one edge, and the width of the first table counts for all.
    /// </summary>
    private static void ApplyNativeJoinedTableColumns(WordTable table, TableLayout layout, PdfCore.PdfTableStyle style,
        NativeDocumentDefaults defaults, NativeTableStyleDefaults tableStyleDefaults, double? contentWidth, WordPdfExportOptions? options) {
        if (style.AutoFitColumns || style.Position != null || style.ColumnWidths == null && style.ImportedColumnWidthFractions == null || layout.ColumnWidths.Length == 0 || !HasNativeFixedColumns(table)) return;
        OfficeXmlNode node = table.Node(), firstRow = GetNativeLayoutRows(table)[0];
        if (!JoinsNativeTable(node, PreviousNativeTable(node)) && !JoinsNativeTable(node, NextNativeTable(node))) return;
        if (defaults.JoinedColumns?.TryGetValue((firstRow, contentWidth), out NativeJoinedColumns? joined) != true) {
            IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> tables = CollectNativeJoinedTables(table);
            joined = tables.Count > 1 ? NativeJoinedColumns.Create(tables) : null;
            if (joined == null && tables.Any(part => HasNativePercentageCells(part.Rows))) {
                // Tables with percentages that leave the shared columns open keep their own, and the others share theirs without them.
                tables = CollectNativeJoinedTables(table, withPercentages: false);
                joined = tables.Count > 1 ? NativeJoinedColumns.Create(tables) : null;
            }
            double? whole = GetNativePercentageReferenceWidth(table, layout, style, contentWidth, tableStyleDefaults);
            joined?.Place(ResolveNativeJoinedWidths(joined, GetNativeJoinedCellMinimums(joined, tables, table, layout, style, tableStyleDefaults, options), style,
                ResolveNativeTablePreferredWidthType(joined.Width) == "pct" ? whole * GetNativeTablePreferredWidthPercent(joined.Width)
                    : GetNativeTablePreferredWidth(joined.Width, contentWidth), whole));
            if (defaults.JoinedColumns != null)
                foreach (var part in tables) defaults.JoinedColumns[(part.Rows[0], contentWidth)] = joined;
        }
        if (joined == null) return;

        long[] grid = ReadNativeGridEdges(node);
        int first = layout.SkippedColumns, columns = layout.ColumnWidths.Length;
        if (first + columns >= grid.Length) return;
        double start = joined.PositionOf(grid[first]);
        if (start > .5D && MapNativeTableAlignment(ResolveNativeTableAlignment(table, tableStyleDefaults)) != OfficeAlignment.Left) return;
        // The tables start where the first of their cells does, however many columns this one leaves out itself.
        style.HorizontalOffset += OfficeLength.Points(start + GetNativeSkippedStart(table, joined.Start, tableStyleDefaults) -
            GetNativeSkippedStart(table, GetNativeGridEdgePoints(grid[first]), tableStyleDefaults));
        style.ColumnWidths = Enumerable.Range(first, columns).Select(column =>
            (OfficeLength?)OfficeLength.Points(Math.Max(.001D, joined.PositionOf(grid[column + 1]) - joined.PositionOf(grid[column])))).ToList();
        style.ImportedColumnWidthFractions = null;
        style.ColumnWidthWeights = null;
        style.AutoFitColumnPreferredWidthPoints = null;
        style.AutoFitUnspecifiedWidthToContent = false;
        style.PreserveWidth = true;
        style.AllowWidthBeyondFrame = true;
        style.MaxWidth = OfficeLength.Points(style.ColumnWidths.Sum(width => width!.Value.ToPoints()) + (columns - 1) * style.CellSpacing.ToPoints());
    }

    /// <summary>The shared widths, in which the cells of all the tables keep their margins and a point of text like those of one table.</summary>
    private static double[] ResolveNativeJoinedWidths(NativeJoinedColumns joined, IReadOnlyList<(int Row, int Start, int End, double Width)> cells,
        PdfCore.PdfTableStyle style, double? authored, double? whole) {
        var single = cells.Where(cell => cell.End == cell.Start + 1).ToList();
        double widest = GetNativeWidestTableExtent(style);
        if (widest > 0D && authored > widest) authored = widest;
        if (joined.Fractions is { } fractions) {
            double[] required = WidenNativeCellsToMinimums(single, new double[fractions.Count]);
            return WidenNativeCellsToMinimums(cells, PdfCore.PdfWriter.MeasureTableColumns(new PdfCore.PdfTableStyle {
                ImportedColumnWidthFractions = fractions,
                ColumnWidthWeights = fractions.All(value => value.HasValue) ? fractions.Select(value => value!.Value).ToList() : null,
                AutoFitColumnPreferredWidthPoints = joined.Preferred,
                AutoFitUnspecifiedWidthToContent = authored == null,
                ColumnMinWidths = required.Select(width => width > 0D ? (OfficeLength?)OfficeLength.Points(width) : null).ToList(),
                MaxWidth = (authored ?? whole) is { } extent ? OfficeLength.Points(Math.Max(required.Sum(), Math.Max(.01D, extent))) : null,
                AllowWidthBeyondFrame = true,
                PreserveWidth = true
            }, fractions.Count, NativeWidestTableExtent));
        }
        double[] columns = WidenNativeCellsToMinimums(single, joined.Columns);
        double total = columns.Sum();
        if (authored is { } available && total > available) {
            // A column that only merged cells end at keeps the margins of the table.
            double margins = style.EffectiveCellPaddingLeft + style.EffectiveCellPaddingRight + NativeMinimumCellTextWidth;
            double[] minimums = WidenNativeCellsToMinimums(single, new double[columns.Length]).Select(width => width > 0D ? width : margins).ToArray();
            columns = ShrinkNativeColumnsToMinimums(columns, minimums, available) ?? columns;
        } else if (authored is { } wider && total > 0D) {
            columns = columns.Select(width => width * wider / total).ToArray();
        }
        return WidenNativeCellsToMinimums(cells, columns);
    }

    /// <summary>What the cells of all the joined tables need, over the shared columns.</summary>
    private static List<(int Row, int Start, int End, double Width)> GetNativeJoinedCellMinimums(NativeJoinedColumns joined,
        IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> tables, WordTable table, TableLayout layout,
        PdfCore.PdfTableStyle style, NativeTableStyleDefaults defaults, WordPdfExportOptions? options) {
        var cells = new List<(int Row, int Start, int End, double Width)>();
        foreach (var (node, rows) in tables) {
            WordTable part = table;
            TableLayout partLayout = layout;
            PdfCore.PdfTableStyle partStyle = style;
            if (node != table.Node()) {
                part = new WordTable(table.Document, node, readOnly: true);
                partLayout = TableLayoutCache.GetLayout(part);
                partStyle = CreateNativeCellMarginStyle(part, partLayout, defaults, options);
            }
            long[] grid = ReadNativeGridEdges(node);
            IReadOnlyList<WordTableRow> sources = GetNativeVisibleTableRows(part);
            var joinedRows = new HashSet<OfficeXmlNode>(rows);
            foreach (var (row, start, end, width) in GetNativeCellMinimums(partLayout, partStyle, partLayout.ColumnWidths.Length)) {
                if (partLayout.SkippedColumns + end >= grid.Length || !joinedRows.Contains(sources[row].Node())) continue;
                int first = joined.IndexOf(grid[partLayout.SkippedColumns + start]), last = joined.IndexOf(grid[partLayout.SkippedColumns + end]);
                if (first >= 0 && last > first) cells.Add((row, first, last, width));
            }
        }
        return cells;
    }

    /// <summary>A style with only the cell margins of a table.</summary>
    private static PdfCore.PdfTableStyle CreateNativeCellMarginStyle(WordTable table, TableLayout layout, NativeTableStyleDefaults defaults, WordPdfExportOptions? options) {
        PdfCore.PdfTableStyle? wordStyle = ResolveNativeWordTableStyle(table, options?.PdfOptions?.HasExplicitDefaultTableStyle == true);
        PdfCore.PdfTableStyle style = wordStyle ?? CreateNativeDefaultTableStyle(options);
        style.HeaderRowCount = GetNativeTableVisualHeaderRowCount(table, layout.Rows.Count, GetNativeTableRepeatedHeaderRowCount(table, layout.Rows.Count));
        ApplyNativeTableDefaultCellMargins(table, style, wordStyle == null && options?.PdfOptions?.HasExplicitDefaultTableStyle == true, defaults);
        ApplyNativeTableConditionalPaddings(table, layout, defaults, style);
        ApplyNativeDirectCellPaddings(layout, GetNativeVisibleTableRows(table), style);
        return style;
    }

    /// <summary>The run of fixed rows that the table, or its rows in use, belong to: whole tables, and the last or first rows of the outer ones.</summary>
    private static IReadOnlyList<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> CollectNativeJoinedTables(WordTable table, bool withPercentages = true) {
        OfficeXmlNode node = table.Node();
        List<OfficeXmlNode> own = GetNativeLayoutRows(table), all = NativeTableRows(node);
        var tables = new List<(OfficeXmlNode Table, IReadOnlyList<OfficeXmlNode> Rows)> { (node, own) };
        if (!withPercentages && HasNativePercentageCells(own)) return tables;
        bool open = all.Count > 0 && own[0] == all[0];
        for (OfficeXmlNode current = node, previous; open && JoinsNativeTable(current, previous = PreviousNativeTable(current)); current = previous) {
            List<OfficeXmlNode> rows = NativeTableRows(previous);
            var joined = rows.AsEnumerable().Reverse().TakeWhile(HasNativeFixedRow).Reverse().ToList();
            if (joined.Count == 0 || !withPercentages && HasNativePercentageCells(joined)) break;
            tables.Insert(0, (previous, joined));
            open = joined.Count == rows.Count;
        }
        open = all.Count > 0 && own[own.Count - 1] == all[all.Count - 1];
        for (OfficeXmlNode current = node, next; open && JoinsNativeTable(current, next = NextNativeTable(current)); current = next) {
            List<OfficeXmlNode> rows = NativeTableRows(next);
            var joined = rows.TakeWhile(HasNativeFixedRow).ToList();
            if (joined.Count == 0 || !withPercentages && HasNativePercentageCells(joined)) break;
            tables.Add((next, joined));
            open = joined.Count == rows.Count;
        }
        return tables;
    }

    private static bool HasNativePercentageCells(IReadOnlyList<OfficeXmlNode> rows) {
        foreach (OfficeXmlNode row in rows)
            foreach (OfficeXmlNode cell in row.Children(WordXml.W, "tc"))
                if (GetNativeTableCellPreferredWidthPercent(cell.WChild("tcPr").WChild("tcW")).HasValue) return true;
        return false;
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

    /// <summary>
    /// The edges of the stored grid from the start of the table. Word keeps columns without a width apart as well, so each edge is
    /// its place in twips, and the number of such columns at that place after it.
    /// </summary>
    private static long[] ReadNativeGridEdges(OfficeXmlNode table) {
        var edges = new List<long> { 0L };
        foreach (OfficeXmlNode column in table.WChild("tblGrid").Children(WordXml.W, "gridCol")) {
            long edge = edges[edges.Count - 1];
            edges.Add(WordXml.ParseWholeTwips(column.WAttr("w")) is > 0 and int twips ? (edge / NativeGridEdgeTwip + twips) * NativeGridEdgeTwip : edge + 1L);
        }
        return edges.ToArray();
    }

    private const long NativeGridEdgeTwip = 1L << 20;

    private static double GetNativeGridEdgePoints(long edge) => edge / NativeGridEdgeTwip / 20D;
}
