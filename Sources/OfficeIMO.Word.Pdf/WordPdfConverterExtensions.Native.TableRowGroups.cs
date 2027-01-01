using System.Linq;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Consecutive rows that Word lays out as one table. While a group is in use, the converter sees only its rows and
    /// its position in place of those of the source table.
    /// </summary>
    private sealed class NativeTableRowGroup {
        internal NativeTableRowGroup(WordTable table, IReadOnlyList<WordTableRow> rows, int firstRow, OfficeXmlNode frame, bool hasFixedColumns, bool hasMergedRows, bool hasNestedTables) {
            Table = table.Node();
            Rows = rows;
            FirstRow = firstRow;
            if (frame.Exists) {
                Position = CreateNativeDetachedBodyElement(table.Document, "tblpPr");
                SetNativeFrameTablePosition(Position, frame);
            }
            HasFixedColumns = hasFixedColumns;
            HasNestedTables = hasNestedTables;
            if (hasMergedRows) RowSpans = MeasureRowSpans(rows);
        }

        internal OfficeXmlNode Table { get; }
        internal IReadOnlyList<WordTableRow> Rows { get; }

        /// <summary>The index of the first row among the visible rows of the source table.</summary>
        internal int FirstRow { get; }
        internal OfficeXmlNode Position { get; }

        /// <summary>Whether the rows keep the widths of their cells in a table that otherwise fits its columns.</summary>
        internal bool HasFixedColumns { get; }

        /// <summary>Whether the whole source table holds another one, read once for all its groups.</summary>
        internal bool HasNestedTables { get; }

        /// <summary>The rows each cell of a merged column takes within the group; a merge cut by the group starts again in it.</summary>
        internal IReadOnlyDictionary<OfficeXmlNode, int>? RowSpans { get; }

        private static Dictionary<OfficeXmlNode, int> MeasureRowSpans(IReadOnlyList<WordTableRow> rows) {
            var spans = new Dictionary<OfficeXmlNode, int>();
            var anchors = new Dictionary<int, OfficeXmlNode>();
            foreach (WordTableRow row in rows) {
                int column = Math.Max(0, WordXml.ParseInt32(row.Node().WChild("trPr").ChildVal("gridBefore")) ?? 0);
                var current = new Dictionary<int, OfficeXmlNode>();
                foreach (WordTableCell cell in row.Cells) {
                    if (IsNativeHorizontalMergeContinuation(cell)) continue;
                    if (WordTableCellSpanResolver.IsVerticalMergeContinuation(cell) && anchors.TryGetValue(column, out OfficeXmlNode anchor)) {
                        spans[anchor]++;
                        current[column] = anchor;
                    } else {
                        spans[cell.Node()] = 1;
                        current[column] = cell.Node();
                    }
                    column += GetNativeCellColumnSpan(cell);
                }
                anchors = current;
            }
            return spans;
        }
    }

    private static readonly System.Threading.AsyncLocal<NativeTableRowGroup?> ActiveNativeTableRowGroup = new();

    private static NativeTableRowGroup? GetNativeTableRowGroup(WordTable table) =>
        ActiveNativeTableRowGroup.Value is { } group && group.Table == table.Node() ? group : null;

    private static bool HasNativeNestedTables(WordTable table) =>
        GetNativeTableRowGroup(table)?.HasNestedTables ?? table.Node().ModelDescendants("tbl").Any();

    /// <summary>The floating position of the table, or of the rows in use when their own paragraphs place them.</summary>
    private static OfficeXmlNode GetNativeTablePosition(WordTable table) {
        OfficeXmlNode position = table.PropertiesNode().WChild("tblpPr");
        return position.IsNone && GetNativeTableRowGroup(table) is { } group ? group.Position : position;
    }

    /// <summary>
    /// Renders each run of rows that Word lays out as a table of its own. Rows form another table where a frame on the
    /// first paragraph of a row takes the row out of the text, and where only some rows of a table with automatic columns
    /// have fixed ones. Each such table fits its columns, draws its outer
    /// borders and formats its first and last row by itself, and a floating one starts at the same position again.
    /// </summary>
    private static void RenderNativeTableRowGroups(WordTable table, Action render) {
        IReadOnlyList<WordTableRow> rows = GetNativeVisibleTableRows(table);
        OfficeXmlNode properties = table.PropertiesNode();
        bool framed = !properties.WChild("tblpPr").Exists && table.Node().HasDescendant(WordXml.W, "framePr");
        bool mixed = properties.WChild("tblLayout").WAttr("type") != "fixed" && rows.Any(HasNativeFixedColumns);
        if (!framed && !mixed) {
            render();
            return;
        }

        var groups = new List<(OfficeXmlNode Frame, bool Fixed, List<WordTableRow> Rows)>();
        string? previous = null;
        foreach (WordTableRow row in rows) {
            OfficeXmlNode frame = framed ? GetNativeTableRowFrame(row) : default;
            bool isFixed = mixed && HasNativeFixedColumns(row);
            string key = (frame.Exists ? NativeFrameKey(frame) : string.Empty) + "\n" + isFixed;
            if (key != previous) groups.Add((frame, isFixed, new List<WordTableRow>()));
            groups[groups.Count - 1].Rows.Add(row);
            previous = key;
        }
        if (groups.Count == 0 || groups.Count == 1 && !groups[0].Frame.Exists) {
            render();
            return;
        }

        bool hasMergedRows = table.Node().HasDescendant(WordXml.W, "vMerge"), hasNestedTables = HasNativeNestedTables(table);
        NativeTableRowGroup? outer = ActiveNativeTableRowGroup.Value;
        try {
            int firstRow = 0;
            foreach (var group in groups) {
                ActiveNativeTableRowGroup.Value = new NativeTableRowGroup(table, group.Rows, firstRow, group.Frame, group.Fixed, hasMergedRows, hasNestedTables);
                render();
                firstRow += group.Rows.Count;
            }
        } finally {
            ActiveNativeTableRowGroup.Value = outer;
        }
    }

    /// <summary>Whether the table, or the rows in use of it, have columns of a fixed width instead of ones that fit their content.</summary>
    internal static bool HasNativeFixedColumns(WordTable table) =>
        table.PropertiesNode().WChild("tblLayout").WAttr("type") == "fixed" ||
        (GetNativeTableRowGroup(table) is { } group ? group.HasFixedColumns : GetNativeVisibleTableRows(table).All(HasNativeFixedColumns));

    /// <summary>
    /// Whether a row of a table with automatic columns has fixed ones: it says so itself, or the table had them before a tracked
    /// change and the row records a change of its own. Word applies the new layout to such a row once the changes are accepted.
    /// </summary>
    private static bool HasNativeFixedColumns(WordTableRow row) => HasNativeFixedColumns(row.Node());

    private static bool HasNativeFixedColumns(OfficeXmlNode node) {
        OfficeXmlNode exceptions = node.WChild("tblPrEx");
        if (exceptions.WChild("tblLayout").WAttr("type") == "fixed") return true;
        return ShowsNativeRevisionMarkup &&
            node.Parent.WChild("tblPr").WChild("tblPrChange").WChild("tblPr").WChild("tblLayout").WAttr("type") == "fixed" &&
            (node.WChild("trPr").WChild("trPrChange").Exists || exceptions.WChild("tblPrExChange").Exists ||
                HasChangedCell());

        bool HasChangedCell() {
            foreach (OfficeXmlNode cell in node.Children(WordXml.W, "tc"))
                if (cell.WChild("tcPr").WChild("tcPrChange").Exists) return true;
            return false;
        }
    }

    /// <summary>The frame on the first paragraph of a row's first cell. Word ignores one anywhere else in the row.</summary>
    private static OfficeXmlNode GetNativeTableRowFrame(WordTableRow row) {
        IReadOnlyList<WordTableCell> cells = row.Cells;
        return cells.Count > 0 && EnumerateNativeTableCellElements(cells[0]).FirstOrDefault() is WordParagraph paragraph &&
            ResolveNativeParagraphFrame(paragraph) is { Exists: true } frame && !IsNativeDropCapFrame(frame) &&
            frame.WAttr("wrap") != "notBeside" ? frame : default;
    }
}
