using System.Linq;

namespace OfficeIMO.Word.Pdf;

public static partial class WordPdfConverterExtensions {
    /// <summary>
    /// Consecutive rows that Word lays out as one table. While a group is in use, the converter sees only its rows and
    /// its position in place of those of the source table.
    /// </summary>
    private sealed class NativeTableRowGroup {
        internal NativeTableRowGroup(WordTable table, IReadOnlyList<WordTableRow> rows, int firstRow, OfficeXmlNode frame, bool hasMergedRows, bool hasNestedTables) {
            Table = table.Node();
            Rows = rows;
            FirstRow = firstRow;
            if (frame.Exists) {
                Position = CreateNativeDetachedBodyElement(table.Document, "tblpPr");
                SetNativeFrameTablePosition(Position, frame);
            }
            HasNestedTables = hasNestedTables;
            if (hasMergedRows) RowSpans = MeasureRowSpans(rows);
        }

        internal OfficeXmlNode Table { get; }
        internal IReadOnlyList<WordTableRow> Rows { get; }

        /// <summary>The index of the first row among the visible rows of the source table.</summary>
        internal int FirstRow { get; }
        internal OfficeXmlNode Position { get; }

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
    /// first paragraph of a row takes the row out of the text, and where only some rows of a table that changed from
    /// fixed to automatic columns record a change of their own. Each such table fits its columns, draws its outer
    /// borders and formats its first and last row by itself, and a floating one starts at the same position again.
    /// </summary>
    private static void RenderNativeTableRowGroups(WordTable table, Action render) {
        IReadOnlyList<WordTableRow> rows = GetNativeVisibleTableRows(table);
        OfficeXmlNode properties = table.PropertiesNode();
        bool framed = !properties.WChild("tblpPr").Exists && table.Node().HasDescendant(WordXml.W, "framePr");
        bool changed = ChangedNativeTableFromFixedToAutomatic(properties);
        if (!framed && !changed) {
            render();
            return;
        }

        var groups = new List<(OfficeXmlNode Frame, List<WordTableRow> Rows)>();
        string? previous = null;
        foreach (WordTableRow row in rows) {
            OfficeXmlNode frame = framed ? GetNativeTableRowFrame(row) : default;
            string key = (frame.Exists ? NativeFrameKey(frame) : string.Empty) + "\n" +
                (changed && row.Node().WChild("trPr").WChild("trPrChange").Exists);
            if (key != previous) groups.Add((frame, new List<WordTableRow>()));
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
                ActiveNativeTableRowGroup.Value = new NativeTableRowGroup(table, group.Rows, firstRow, group.Frame, hasMergedRows, hasNestedTables);
                render();
                firstRow += group.Rows.Count;
            }
        } finally {
            ActiveNativeTableRowGroup.Value = outer;
        }
    }

    private static bool ChangedNativeTableFromFixedToAutomatic(OfficeXmlNode properties) =>
        properties.WChild("tblPrChange").WChild("tblPr").WChild("tblLayout").WAttr("type") == "fixed" &&
        properties.WChild("tblLayout").WAttr("type") != "fixed";

    /// <summary>The frame on the first paragraph of a row's first cell. Word ignores one anywhere else in the row.</summary>
    private static OfficeXmlNode GetNativeTableRowFrame(WordTableRow row) {
        IReadOnlyList<WordTableCell> cells = row.Cells;
        return cells.Count > 0 && EnumerateNativeTableCellElements(cells[0]).FirstOrDefault() is WordParagraph paragraph &&
            ResolveNativeParagraphFrame(paragraph) is { Exists: true } frame && !IsNativeDropCapFrame(frame) &&
            frame.WAttr("wrap") != "notBeside" ? frame : default;
    }
}
