using OfficeIMO.PowerPoint.LegacyPpt.Internal;
using static OfficeIMO.PowerPoint.LegacyPpt.Internal.LegacyPptXml;

namespace OfficeIMO.PowerPoint.LegacyPpt.Write {
    internal static partial class LegacyPptWriter {
        /// <summary>
        /// The changed rows, columns, sizes and merged cells of a table. Each cell and border says which original one it comes
        /// from, or which one it resembles when its row or column is new, so that only differences have to be written.
        /// </summary>
        internal sealed class TableLayout {
            internal TableLayout(int[] columnSources, bool[] newColumns, int[] rowSources, bool[] newRows, int[] columnWidths, int[] rowHeights, int originalColumns, int originalRows) {
                OriginalColumns = originalColumns;
                OriginalRows = originalRows;
                ColumnSources = columnSources;
                NewColumns = newColumns;
                RowSources = rowSources;
                NewRows = newRows;
                ColumnWidths = columnWidths;
                RowHeights = rowHeights;
            }

            internal int OriginalColumns { get; }
            internal int OriginalRows { get; }
            internal int[] ColumnSources { get; }
            internal bool[] NewColumns { get; }
            internal int[] RowSources { get; }
            internal bool[] NewRows { get; }

            /// <summary>Gets the widths of the columns in master units.</summary>
            internal int[] ColumnWidths { get; }

            /// <summary>Gets the heights of the rows in master units.</summary>
            internal int[] RowHeights { get; }

            internal List<TableLayoutCell> Cells { get; } = new();
            internal List<TableLayoutLine> Lines { get; } = new();

            /// <summary>Gets the borders that a copy of the original cells does not state.</summary>
            internal List<TableBorderChange> Borders { get; } = new();
        }

        internal sealed class TableLayoutCell {
            internal TableLayoutCell(int endRow, int endColumn, int sourceRow, int sourceColumn, bool isNew, TableCellChange change) {
                EndRow = endRow;
                EndColumn = endColumn;
                SourceRow = sourceRow;
                SourceColumn = sourceColumn;
                IsNew = isNew;
                Change = change;
            }

            internal int Row => Change.Row;
            internal int Column => Change.Column;
            internal int EndRow { get; }
            internal int EndColumn { get; }
            internal int SourceRow { get; }
            internal int SourceColumn { get; }

            /// <summary>Gets whether the source is only a model for the cell, which another cell can also come from.</summary>
            internal bool IsNew { get; }

            internal TableCellChange Change { get; }
        }

        /// <summary>The border on one side of a place in the grid, and the original line it goes over.</summary>
        internal sealed class TableLayoutLine {
            internal TableLayoutLine(TableBorderChange border, (bool IsHorizontal, int Boundary, int Place)? source, bool isNew) {
                Border = border;
                Source = source;
                IsNew = isNew;
            }

            internal TableBorderChange Border { get; }
            internal (bool IsHorizontal, int Boundary, int Place)? Source { get; }
            internal bool IsNew { get; }
        }

        /// <summary>Gets whether the rows, columns, their sizes or the merged cells of a table differ.</summary>
        internal static bool ChangesTableLayout(OfficeXmlNode before, OfficeXmlNode after) => Describe(before) != Describe(after);

        private static string Describe(OfficeXmlNode table) {
            var text = new System.Text.StringBuilder();
            foreach (OfficeXmlNode column in table.Child(A, "tblGrid").Children(A, "gridCol").ToList()) text.Append(column.Attribute("w")).Append(',');
            foreach (OfficeXmlNode row in table.Children(A, "tr")) {
                text.Append('|').Append(row.Attribute("h"));
                foreach (OfficeXmlNode cell in row.Children(A, "tc")) {
                    text.Append(',').Append(cell.Int("rowSpan") ?? 1).Append('x').Append(cell.Int("gridSpan") ?? 1);
                    if (cell.Bool("hMerge") == true) text.Append('h');
                    if (cell.Bool("vMerge") == true) text.Append('v');
                }
            }
            return text.ToString();
        }

        /// <summary>Finds which original cells the cells of a changed grid come from, and what else changed in them.</summary>
        /// <remarks><c>canBeModel</c> says whether the original cell that starts at a row and column can be copied for a new one.</remarks>
        internal static bool TryCompareTableLayouts(PowerPointTable before, PowerPointTable after, int width, int height,
            Func<int, int, bool> canBeModel, out TableLayout? layout, out string? reason) {
            layout = null;
            if (!TryReadTableGrid(before, out TableGrid? oldGrid, out reason) || !TryReadTableGrid(after, out TableGrid? newGrid, out reason)) return false;
            OfficeXmlNode oldTable = TableElementForWrite(before.XmlElement), newTable = TableElementForWrite(after.XmlElement);
            var numbers = new Dictionary<string, int>(StringComparer.Ordinal);
            int[,] oldTexts = NumberCells(oldTable, oldGrid!, numbers, CellText), newTexts = NumberCells(newTable, newGrid!, numbers, CellText);
            int[,] oldFormats = NumberCells(oldTable, oldGrid!, numbers, CellFormat), newFormats = NumberCells(newTable, newGrid!, numbers, CellFormat);
            int oldRows = oldGrid!.RowHeights.Length, oldColumns = oldGrid.ColumnLefts.Length - 1, rows = newGrid!.RowHeights.Length, columns = newGrid.ColumnLefts.Length - 1;
            HashSet<int>[] oldRowTexts = Enumerable.Range(0, oldRows).Select(row => new HashSet<int>(Enumerable.Range(0, oldColumns).Select(column => oldTexts[row, column]))).ToArray();
            int[] rowSources = PairInOrder(oldRows, rows, (from, to) => Enumerable.Range(0, columns).Count(column => oldRowTexts[from].Contains(newTexts[to, column])),
                (from, to) => oldColumns == columns && Enumerable.Range(0, columns).All(column => oldFormats[from, column] == newFormats[to, column]));
            int[] columnSources = PairInOrder(oldColumns, columns, (from, to) => Enumerable.Range(0, rows).Count(row => rowSources[row] >= 0 && oldTexts[rowSources[row], from] == newTexts[row, to]),
                (from, to) => Enumerable.Range(0, rows).All(row => rowSources[row] < 0 || oldFormats[rowSources[row], from] == newFormats[row, to]));
            bool[] newRows = rowSources.Select(source => source < 0).ToArray(), newColumns = columnSources.Select(source => source < 0).ToArray();
            UseNeighbors(rowSources);
            UseNeighbors(columnSources);
            layout = new TableLayout(columnSources, newColumns, rowSources, newRows,
                ReadSizes(oldTable.Child(A, "tblGrid").Children(A, "gridCol").ToList(), newTable.Child(A, "tblGrid").Children(A, "gridCol").ToList(), "w", width),
                ReadSizes(oldTable.Children(A, "tr").ToList(), newTable.Children(A, "tr").ToList(), "h", height), oldColumns, oldRows);

            TableGridCell[,] oldOwners = Owners(oldGrid, oldRows, oldColumns), newOwners = Owners(newGrid, rows, columns);
            foreach (TableGridCell cell in newGrid.Cells) {
                TableGridCell source = oldOwners[rowSources[cell.Row], columnSources[cell.Column]];
                bool isNew = newRows[cell.Row] || newColumns[cell.Column] || source.Row != rowSources[cell.Row] || source.Column != columnSources[cell.Column];
                if (isNew && !canBeModel(source.Row, source.Column)) {
                    TableGridCell? other = oldGrid.Cells.FirstOrDefault(item => canBeModel(item.Row, item.Column));
                    if (other == null) {
                        reason = "None of its original cells can be a model for a new one.";
                        return false;
                    }
                    source = other;
                }
                if (!TryCompareTableCells(before, source, after, cell, out TableCellChange change, out string? cellReason)) {
                    reason = $"The cell in row {cell.Row + 1}, column {cell.Column + 1} has {cellReason}.";
                    return false;
                }
                if (!CoveredCellsMatch(cell)) {
                    reason = CoveredCellReason(cell);
                    return false;
                }
                layout.Cells.Add(new TableLayoutCell(cell.EndRow, cell.EndColumn, source.Row, source.Column, isNew, change));
            }
            return TryCompareTableLines(after, oldTable, newTable, oldGrid, newGrid, newOwners, layout, out reason);

            // The borders around a merged cell are compared with the lines of the table.
            bool CoveredCellsMatch(TableGridCell merged) {
                for (int row = merged.Row; row < merged.EndRow; row++) {
                    for (int column = merged.Column; column < merged.EndColumn; column++) {
                        if (row == merged.Row && column == merged.Column) continue;
                        OfficeXmlNode cell = after.GetCell(row, column).Element;
                        // A new row or column is a copy of any other one, or has no formatting.
                        if (newRows[row] || newColumns[column]) {
                            if (CellFormat(cell).Trim('|').Length == 0 || CellFormat(cell) == CellFormat(merged.Cell.Element)
                                || oldFormats.Cast<int>().Contains(newFormats[row, column])) continue;
                            return false;
                        }
                        var inner = new List<string>();
                        if (column > merged.Column) inner.Add("lnL");
                        if (row > merged.Row) inner.Add("lnT");
                        if (column < merged.EndColumn - 1) inner.Add("lnR");
                        if (row < merged.EndRow - 1) inner.Add("lnB");
                        if (!CoveredCellMatches(before.GetCell(rowSources[row], columnSources[column]).Element, cell, merged.Cell.Element, inner.ToArray())) return false;
                    }
                }
                return true;
            }
        }

        private static TableGridCell[,] Owners(TableGrid grid, int rows, int columns) {
            var owners = new TableGridCell[rows, columns];
            foreach (TableGridCell cell in grid.Cells) {
                for (int row = cell.Row; row < cell.EndRow; row++) {
                    for (int column = cell.Column; column < cell.EndColumn; column++) owners[row, column] = cell;
                }
            }
            return owners;
        }

        private static string CellText(OfficeXmlNode cell) =>
            string.Concat(cell.Child(A, "txBody").Children(A, "p").ToList().Select(static paragraph => LegacyPptXml.Digest(paragraph)));

        // Cells with the same text or format get the same number.
        private static int[,] NumberCells(OfficeXmlNode table, TableGrid grid, Dictionary<string, int> numbers, Func<OfficeXmlNode, string> describe) {
            var result = new int[grid.RowHeights.Length, grid.ColumnLefts.Length - 1];
            int row = 0;
            foreach (OfficeXmlNode rowElement in table.Children(A, "tr")) {
                int column = 0;
                foreach (OfficeXmlNode cell in rowElement.Children(A, "tc")) {
                    string text = describe(cell);
                    if (!numbers.TryGetValue(text, out int number)) numbers.Add(text, number = numbers.Count);
                    result[row, column++] = number;
                }
                row++;
            }
            return result;
        }

        /// <summary>Pairs rows or columns in their order so that most of them stay and pairs have much in common. New ones get -1.</summary>
        /// <remarks>The same format decides only between pairs that are as good otherwise.</remarks>
        private static int[] PairInOrder(int oldCount, int newCount, Func<int, int, int> countCommon, Func<int, int, bool> haveSameFormat) {
            int weight = Math.Min(oldCount, newCount) + 1;
            var best = new int[oldCount + 1, newCount + 1];
            var paired = new int[oldCount, newCount];
            for (int from = oldCount - 1; from >= 0; from--) {
                for (int to = newCount - 1; to >= 0; to--) {
                    paired[from, to] = best[from + 1, to + 1] + (1 + 2 * countCommon(from, to)) * weight + (haveSameFormat(from, to) ? 1 : 0);
                    best[from, to] = Math.Max(paired[from, to], Math.Max(best[from + 1, to], best[from, to + 1]));
                }
            }
            int[] result = Enumerable.Repeat(-1, newCount).ToArray();
            for (int from = 0, to = 0; from < oldCount && to < newCount;) {
                if (best[from, to] == paired[from, to]) result[to++] = from++;
                else if (best[from, to] == best[from + 1, to]) from++;
                else to++;
            }
            return result;
        }

        // A new row or column resembles the one before it, or else the one after it.
        private static void UseNeighbors(int[] sources) {
            for (int index = 1; index < sources.Length; index++) if (sources[index] < 0) sources[index] = sources[index - 1];
            for (int index = sources.Length - 2; index >= 0; index--) if (sources[index] < 0) sources[index] = sources[index + 1];
        }

        // Rows and columns state their sizes, unless only the frame around them changed.
        private static int[] ReadSizes(IEnumerable<OfficeXmlNode> before, IEnumerable<OfficeXmlNode> after, string attribute, int total) {
            long[] old = before.Select(item => item.Long(attribute) ?? 0L).ToArray(), current = after.Select(item => item.Long(attribute) ?? 0L).ToArray();
            double scale = old.SequenceEqual(current) ? total * 1587.5D / current.Sum() : 1D;
            var sizes = new int[current.Length];
            double end = 0D;
            int start = 0;
            for (int index = 0; index < sizes.Length; index++) {
                end += current[index] * scale;
                // Positions are rounded, and not sizes, so that the ends stay where they are.
                int next = Math.Max(start + 1, checked((int)Math.Round(end / 1587.5D, MidpointRounding.AwayFromZero)));
                sizes[index] = next - start;
                start = next;
            }
            return sizes;
        }

        private static bool TryCompareTableLines(PowerPointTable after, OfficeXmlNode oldTable, OfficeXmlNode table, TableGrid oldGrid, TableGrid newGrid, TableGridCell[,] owners,
            TableLayout layout, out string? reason) {
            Dictionary<(bool, int, int), TableGridEdge> oldEdges = oldGrid.Edges.ToDictionary(edge => (edge.IsHorizontal, edge.Boundary, edge.Place));
            OfficeXmlNode[][] oldCells = CellsOf(oldTable), cells = CellsOf(table);
            foreach (TableGridEdge edge in newGrid.Edges) {
                int last = edge.IsHorizontal ? newGrid.RowHeights.Length : newGrid.ColumnLefts.Length - 1;
                TableSide? first = edge.Boundary > 0 ? ReadSide(edge, isFirst: true) : null, second = edge.Boundary < last ? ReadSide(edge, isFirst: false) : null;
                if (first?.IsChanged == true && second?.IsChanged == true && !SameTableBorder(first.Border, second.Border)) {
                    reason = "The cells on the two sides of a shared " + (edge.IsHorizontal ? "horizontal" : "vertical")
                        + " edge have different borders, and a binary table keeps only one of them.";
                    return false;
                }
                TableSide shown = first == null ? second! : second == null ? first
                    : first.IsChanged != second.IsChanged ? first.IsChanged ? first : second
                    : ReferenceEquals(Wider(first, second), first) ? first : second;
                // The line of the other side serves when the side that shows had none.
                TableSide origin = shown.HasLine || first == null || second == null ? shown : ReferenceEquals(shown, first) ? second : first;
                if (!CanWriteTableBorder(shown.Border) && origin.OldBorder?.LineKind != shown.Border?.LineKind) {
                    reason = "A binary table keeps double borders only in their closest form, and has no diagonal borders.";
                    return false;
                }
                var change = new TableBorderChange(edge.IsHorizontal, edge.Boundary, edge.Place, shown.Border, CompareTableBorders(origin.OldBorder, shown.Border));
                layout.Lines.Add(new TableLayoutLine(change, origin.HasLine ? origin.Source : null, (first?.IsNew ?? true) && (second?.IsNew ?? true)));
                if (!States(first, shown.Border) || !States(second, shown.Border)) layout.Borders.Add(change);
            }
            reason = null;
            return true;

            static OfficeXmlNode[][] CellsOf(OfficeXmlNode table) =>
                table.Children(A, "tr").ToList().Select(static row => row.Children(A, "tc").ToList().ToArray()).ToArray();

            static bool States(TableSide? side, OfficeBorderSide? border) => side == null || side.HasLine && !side.IsMerged && SameTableBorder(side.OldBorder, border);

            static TableSide Wider(TableSide first, TableSide second) {
                if (first.Border?.IsVisible != true) return second;
                if (second.Border?.IsVisible != true) return first;
                return TableGridEdge.TotalWidth(first.Border.Value) > TableGridEdge.TotalWidth(second.Border.Value) ? first : second;
            }

            // What the cell before or after an edge says about it.
            TableSide ReadSide(TableGridEdge edge, bool isFirst) {
                int beside = isFirst ? edge.Boundary - 1 : edge.Boundary;
                int row = edge.IsHorizontal ? beside : edge.Place, column = edge.IsHorizontal ? edge.Place : beside;
                string name = edge.IsHorizontal ? isFirst ? "lnB" : "lnT" : isFirst ? "lnR" : "lnL";
                TableGridCell owner = owners[row, column];
                TableSide own = Read(row, column);
                if (owner.Row == row && owner.Column == column) return own;
                // A merged cell can state its outline itself. Until that is set, it has the one of its first cell.
                TableSide whole = Read(owner.Row, owner.Column);
                OfficeBorderSide? border = whole.IsStated && (whole.HasLine && whole.IsChanged || !own.IsStated) ? whole.Border : own.Border;
                return new TableSide(own.Source, own.HasLine, own.OldBorder, border, own.IsStated || whole.IsStated,
                    own.IsNew, !own.IsNew && (own.IsChanged || own.IsStated || whole.IsStated) && !SameTableBorder(own.OldBorder, border), isMerged: true);

                TableSide Read(int cellRow, int cellColumn) {
                    int sourceRow = layout.RowSources[cellRow], sourceColumn = layout.ColumnSources[cellColumn];
                    (bool, int, int) source = (edge.IsHorizontal, (edge.IsHorizontal ? sourceRow : sourceColumn) + (isFirst ? 1 : 0), edge.IsHorizontal ? sourceColumn : sourceRow);
                    bool hasLine = oldEdges.TryGetValue(source, out TableGridEdge old);
                    OfficeBorderSide? oldBorder = !hasLine ? null : isFirst ? old.First : old.Second;
                    bool isNew = layout.NewRows[cellRow] || layout.NewColumns[cellColumn];
                    bool isStated = cells[cellRow][cellColumn].Child(A, "tcPr").Child(A, name).Exists;
                    // A table from a PPT file has no style that could give a cell borders it does not state.
                    OfficeBorderSide? border = isStated ? SideOf(ReadTableCellBorders(after, cellRow, cellColumn), name) : null;
                    // A cell that a merged one covered before states no border until it gets one.
                    bool isChanged = !isNew && !SameTableBorder(oldBorder, border)
                        && (isStated || oldCells[sourceRow][sourceColumn].Child(A, "tcPr").Child(A, name).Exists);
                    return new TableSide(source, hasLine, oldBorder, border, isStated, isNew, isChanged, isMerged: false);
                }
            }
        }

        private static OfficeBorderSide? SideOf(OfficeBorderBox borders, string name) => name switch {
            "lnL" => borders.Left,
            "lnT" => borders.Top,
            "lnR" => borders.Right,
            _ => borders.Bottom
        };

        private sealed class TableSide {
            internal TableSide((bool, int, int) source, bool hasLine, OfficeBorderSide? oldBorder, OfficeBorderSide? border, bool isStated, bool isNew,
                bool isChanged, bool isMerged) {
                Source = source;
                HasLine = hasLine;
                OldBorder = oldBorder;
                Border = border;
                IsStated = isStated;
                IsNew = isNew;
                IsChanged = isChanged;
                IsMerged = isMerged;
            }

            internal (bool, int, int) Source { get; }

            /// <summary>Gets whether the original grid has an edge there, and not the inside of a merged cell.</summary>
            internal bool HasLine { get; }

            internal OfficeBorderSide? OldBorder { get; }
            internal OfficeBorderSide? Border { get; }
            internal bool IsStated { get; }
            internal bool IsNew { get; }
            internal bool IsChanged { get; }
            internal bool IsMerged { get; }
        }
    }
}
