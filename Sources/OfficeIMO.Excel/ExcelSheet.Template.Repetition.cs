namespace OfficeIMO.Excel {
    public partial class ExcelSheet {
        /// <summary>
        /// Where the rows of a repeated template block end up. The first item stays in place, with its extra lines
        /// inserted, so after the insertion every reference to a template row points at the first copy of that row.
        /// </summary>
        private sealed class TemplateRepetition {
            private readonly IReadOnlyList<TemplateRowGroup> _groups;
            private readonly int[] _itemStarts;
            private readonly int[][] _lineCounts;

            /// <param name="firstRow">First row of the block.</param>
            /// <param name="rowCount">Rows of the block in the template.</param>
            /// <param name="groups">Runs of rows that repeat for each entry of a list, in row order.</param>
            /// <param name="lineCounts">For each item, how often each group repeats; at least once.</param>
            internal TemplateRepetition(int firstRow, int rowCount, IReadOnlyList<TemplateRowGroup> groups, int[][] lineCounts) {
                FirstRow = firstRow;
                RowCount = rowCount;
                _groups = groups;
                _lineCounts = lineCounts;
                _itemStarts = new int[lineCounts.Length + 1];
                long next = firstRow;
                for (int item = 0; item < lineCounts.Length; item++) {
                    _itemStarts[item] = (int)next;
                    next += rowCount;
                    for (int group = 0; group < groups.Count; group++) next += (lineCounts[item][group] - 1L) * groups[group].RowCount;
                    if (next - 1L > ExcelA1.MaxRows) {
                        throw new ArgumentOutOfRangeException("rowBindings", "Template row expansion must fit inside Excel's worksheet row limit.");
                    }
                }
                _itemStarts[lineCounts.Length] = (int)next;
            }

            internal int FirstRow { get; }
            internal int RowCount { get; }
            internal int LastRow => FirstRow + RowCount - 1;
            internal int ItemCount => _lineCounts.Length;

            /// <summary>Last row of the first item, where references to the end of the block point after the insertion.</summary>
            internal int FirstItemEnd => _itemStarts[1] - 1;
            internal int End => _itemStarts[ItemCount] - 1;
            internal bool Grows => End > LastRow;

            /// <summary>Whether the copies have their rows. Until then, references still count in rows of the template.</summary>
            internal bool Inserted { get; set; }
            internal int LastBlockRow => Inserted ? End : LastRow;

            internal int GroupOf(int templateRow) {
                for (int group = 0; group < _groups.Count; group++) {
                    if (templateRow >= _groups[group].FirstRow && templateRow <= _groups[group].LastRow) return group;
                }
                return -1;
            }

            internal int Lines(int item, int templateRow) => GroupOf(templateRow) is >= 0 and int group ? _lineCounts[item][group] : 1;

            internal int GroupRowCount(int templateRow) => GroupOf(templateRow) is >= 0 and int group ? _groups[group].RowCount : 0;

            internal int GroupFirstRow(int templateRow) => GroupOf(templateRow) is >= 0 and int group ? _groups[group].FirstRow : templateRow;

            /// <summary>The worksheet row of a template row in one item and, for a row that repeats inside it, one line.</summary>
            internal int Row(int item, int templateRow, int line = 0) {
                int row = _itemStarts[item] + templateRow - FirstRow;
                for (int group = 0; group < _groups.Count && _groups[group].FirstRow <= templateRow; group++) {
                    int copies = _groups[group].LastRow < templateRow ? _lineCounts[item][group] - 1 : line;
                    row += copies * _groups[group].RowCount;
                }
                return row;
            }

            internal bool Contains(int row) => row >= FirstRow && row <= (Inserted ? FirstItemEnd : LastRow);

            /// <summary>The template row that a row of the first item was copied from.</summary>
            internal int TemplateRowAt(int row) {
                if (!Inserted) return row;
                for (int templateRow = LastRow; templateRow >= FirstRow; templateRow--) {
                    int first = Row(0, templateRow);
                    if (row < first) continue;
                    int groupRows = GroupRowCount(templateRow);
                    if (row == first || groupRows == 0) return templateRow;
                    return GroupFirstRow(templateRow) + (row - Row(0, GroupFirstRow(templateRow))) % groupRows;
                }
                return FirstRow;
            }

            /// <summary>The rows of one item that hold copies of a run of template rows, as separate areas where other rows lie between them.</summary>
            internal List<(int First, int Last)> ItemAreas(int item, int low, int high) {
                var areas = new List<(int First, int Last)>();
                AddItemAreas(areas, item, low, high);
                return areas;
            }

            /// <summary>The rows of all items that hold copies of a run of template rows.</summary>
            internal List<(int First, int Last)> Areas(int low, int high) {
                var areas = new List<(int First, int Last)>();
                if (low <= FirstRow && high >= LastRow) {
                    areas.Add((FirstRow, End));
                    return areas;
                }
                for (int item = 0; item < ItemCount; item++) AddItemAreas(areas, item, low, high);
                return areas;
            }

            private void AddItemAreas(List<(int First, int Last)> areas, int item, int low, int high) {
                int row = low;
                while (row <= high) {
                    int group = GroupOf(row);
                    if (group < 0) {
                        Add(Row(item, row), Row(item, row));
                        row++;
                        continue;
                    }
                    int last = Math.Min(high, _groups[group].LastRow);
                    for (int line = 0; line < _lineCounts[item][group]; line++) Add(Row(item, row, line), Row(item, last, line));
                    row = last + 1;
                }

                void Add(int first, int last) {
                    if (areas.Count > 0 && areas[areas.Count - 1].Last + 1 == first) areas[areas.Count - 1] = (areas[areas.Count - 1].First, last);
                    else areas.Add((first, last));
                }
            }
        }

        /// <summary>A run of template rows whose markers belong to a list of the item, so they repeat for each of its entries.</summary>
        private readonly record struct TemplateRowGroup(int FirstRow, int LastRow, string ListName) {
            internal int RowCount => LastRow - FirstRow + 1;
        }
    }
}
