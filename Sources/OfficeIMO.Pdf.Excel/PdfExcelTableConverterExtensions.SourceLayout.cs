using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Excel {
    public static partial class PdfExcelTableConverterExtensions {
        // Text that wraps in the PDF keeps its lines, with room for a wider font.
        private const double WrappedColumnRoom = 1.2D;
        private const int WrappedColumnPadding = 2;
        private const double WrappedRowPadding = 2D;
        // Short texts such as dates stay on one line, also when the PDF breaks them.
        private const double MinimumWrappedColumnWidth = 18D;

        /// <summary>A table as it goes onto its worksheet: the texts of every row and where each row stands in the PDF.</summary>
        private sealed class TableSheet {
            private readonly List<Merge> _merges = new();

            private readonly record struct Merge(int Row, int Column, int RowSpan, int ColumnSpan, bool IsCentered);

            private readonly record struct CellLook(OfficeColor? Fill, OfficeColor? Color, bool Bold, bool Italic, PdfCore.PdfLogicalTableCellBorders Borders);

            private readonly (PdfCore.PdfLogicalTable Table, int Row)?[] _sources;
            private readonly int _columnCount;

            /// <summary>
            /// Lays the table out with its header rows and merged cells as they are in the PDF. An Excel table has one header row and no
            /// merged cells, so <paramref name="keepsSource"/> is false for callers that asked for one.
            /// </summary>
            internal TableSheet(PdfCore.PdfLogicalTableContinuationGroup group, IReadOnlyList<IReadOnlyList<string>> rows, int columnCount,
                bool confirmedHeader, bool keepsSource, CancellationToken cancellationToken) {
                _columnCount = columnCount;
                Rows = rows;
                PdfCore.PdfLogicalTable primary = group.Primary.Table;
                int headerRows = confirmedHeader ? 1 : group.Data.Structure.HasHeaderRow
                    ? Math.Min(primary.Rows.Count, group.Primary.Data.Structure.BodyStartRowIndex + group.AdditionalHeaderRowCount) : 0;
                if (!keepsSource) {
                    _sources = Array.Empty<(PdfCore.PdfLogicalTable, int)?>();
                    return;
                }
                var sources = new List<(PdfCore.PdfLogicalTable Table, int Row)?>(headerRows + rows.Count);
                for (int row = 0; row < headerRows; row++) sources.Add((primary, row));
                int skipped = confirmedHeader ? 1 : 0;
                foreach (PdfCore.PdfLogicalTableExtraction segment in group.Segments) {
                    int start = segment.Data.Structure.BodyStartRowIndex + group.AdditionalHeaderRowCount + skipped;
                    skipped = 0;
                    for (int row = start; row < segment.Table.Rows.Count && sources.Count < headerRows + rows.Count; row++) sources.Add((segment.Table, row));
                }
                FindMerges(sources, headerRows);
                if (headerRows > 1 || _merges.Count > 0) {
                    IsRange = true;
                    HeaderRows = primary.Rows.Take(headerRows).Select(row => Normalize(row, columnCount)).ToArray();
                    if (_merges.Count > 0) {
                        string[][] body = rows.Select(row => Normalize(row, columnCount)).ToArray();
                        MoveMergedTexts(HeaderRows.Concat(body).ToArray());
                        Rows = body;
                    }
                } else if (headerRows == 0) {
                    // Excel names the columns of a table without a header in a row of its own.
                    sources.Insert(0, null);
                }
                _sources = sources.ToArray();
                for (int row = 0; row < _sources.Length && !HasSourceLook; row++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    for (int column = 0; column < columnCount && !HasSourceLook; column++) {
                        CellLook look = GetLook(row, column);
                        HasSourceLook = look.Fill.HasValue || look.Borders.IsDrawn;
                    }
                }
            }

            /// <summary>Whether the table is written as plain cells, because it has several header rows or merged cells.</summary>
            internal bool IsRange { get; }

            /// <summary>Whether the PDF draws the table with fills or rules of its own.</summary>
            internal bool HasSourceLook { get; }

            internal string[][] HeaderRows { get; } = Array.Empty<string[]>();

            internal IReadOnlyList<IReadOnlyList<string>> Rows { get; }

            /// <summary>The first worksheet row that holds data.</summary>
            internal int FirstBodyRow => IsRange ? HeaderRows.Length + 1 : 2;

            /// <summary>
            /// The last worksheet row that a filter can cover, or null when there is none. Closing rows whose labels run across columns,
            /// such as totals, stay out of it. Excel can't sort merged cells and filters them by their first row, so merged cells among the
            /// data leave no filter.
            /// </summary>
            internal int? FindLastFilterRow() {
                int last = HeaderRows.Length + Rows.Count;
                var closing = new HashSet<int>(_merges.Where(static merge => merge.RowSpan == 1).Select(static merge => merge.Row + 1));
                while (last > HeaderRows.Length && closing.Contains(last)) last--;
                return last == HeaderRows.Length || _merges.Exists(merge => merge.Row >= HeaderRows.Length && merge.Row < last) ? null : last;
            }

            private void FindMerges(List<(PdfCore.PdfLogicalTable Table, int Row)?> sources, int headerRows) {
                for (int row = 0; row < sources.Count; row++) {
                    (PdfCore.PdfLogicalTable table, int sourceRow) = sources[row]!.Value;
                    if (table.Layout is not { MergedCells.Count: > 0 } layout) continue;
                    // The rows of one page follow each other, but the header of the first page stands above all of them.
                    int count = 1;
                    while (row + count < sources.Count && sources[row + count] is { } next && ReferenceEquals(next.Table, table) && next.Row == sourceRow + count) count++;
                    foreach (PdfCore.PdfLogicalTableMergedCell cell in layout.MergedCells) {
                        if (cell.Row < sourceRow || cell.Row + cell.RowSpan > sourceRow + count || cell.Column + cell.ColumnSpan > _columnCount) continue;
                        int first = row + cell.Row - sourceRow;
                        if (first < headerRows && first + cell.RowSpan > headerRows) continue;
                        _merges.Add(new Merge(first, cell.Column, cell.RowSpan, cell.ColumnSpan, cell.IsCentered));
                    }
                    row += count - 1;
                }
            }

            // Excel keeps the text of a merged range in its first cell.
            private void MoveMergedTexts(string[][] texts) {
                // Excel shows one text for a merged range, so cells with several of them stay apart.
                _merges.RemoveAll(merge => {
                    int filled = 0;
                    for (int cell = 0; cell < merge.RowSpan * merge.ColumnSpan; cell++) {
                        int row = merge.Row + cell / merge.ColumnSpan;
                        if (row < texts.Length && texts[row][merge.Column + cell % merge.ColumnSpan].Length > 0) filled++;
                    }
                    return filled > 1;
                });
                foreach (Merge merge in _merges) {
                    ref string first = ref texts[merge.Row][merge.Column];
                    for (int row = merge.Row; row < Math.Min(texts.Length, merge.Row + merge.RowSpan); row++) {
                        for (int column = merge.Column; column < merge.Column + merge.ColumnSpan; column++) {
                            if (first.Length > 0 || texts[row][column].Length == 0) continue;
                            first = texts[row][column];
                            texts[row][column] = string.Empty;
                        }
                    }
                }
            }

            private static string[] Normalize(IReadOnlyList<string> row, int columnCount) {
                var values = new string[columnCount];
                for (int column = 0; column < columnCount; column++) values[column] = column < row.Count ? row[column] ?? string.Empty : string.Empty;
                return values;
            }

            private CellLook GetLook(int sheetRow, int column) {
                if (_sources[sheetRow] is not { } source) return default;
                PdfCore.PdfLogicalTableCellStyle? style = source.Table.CellStyles is { } styles && source.Row < styles.Count && column < styles[source.Row].Count
                    ? styles[source.Row][column] : null;
                PdfCore.PdfLogicalTableCellBorders borders = source.Table.Layout is { HasBorders: true } layout && column < source.Table.Columns.Count
                    ? layout.GetBorders(source.Row, column) : default;
                // Text is black unless a cell says otherwise.
                OfficeColor? color = style?.TextColor is { } text && (text.R | text.G | text.B) != 0 ? text : null;
                return new CellLook(style?.FillColor, color, style?.IsBold == true, style?.IsItalic == true, borders);
            }

            /// <summary>Gives the cells the fills, rules and font of the PDF. Cells that look alike are formatted together.</summary>
            internal void ApplyLook(ExcelSheet sheet, CancellationToken cancellationToken) {
                // The table style colours the header row of a table that has no look of its own.
                int firstRow = IsRange || HasSourceLook ? 0 : 1;
                var blocks = new Dictionary<CellLook, List<(int Row, int Column, int LastRow, int LastColumn)>>();
                for (int row = firstRow; row < _sources.Length; row++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    for (int column = 0; column < _columnCount;) {
                        CellLook look = GetLook(row, column);
                        int last = column;
                        while (last + 1 < _columnCount && GetLook(row, last + 1).Equals(look)) last++;
                        if (!look.Equals(default)) {
                            if (!blocks.TryGetValue(look, out var alike)) blocks.Add(look, alike = new List<(int, int, int, int)>());
                            // The blocks of the row above are among the last ones.
                            int nearby = Math.Min(alike.Count, _columnCount * 2);
                            int above = nearby == 0 ? -1 : alike.FindLastIndex(alike.Count - 1, nearby, block => block.LastRow == row - 1 && block.Column == column && block.LastColumn == last);
                            if (above >= 0) alike[above] = (alike[above].Row, column, row, last);
                            else alike.Add((row, column, row, last));
                        }
                        column = last + 1;
                    }
                }
                foreach (KeyValuePair<CellLook, List<(int Row, int Column, int LastRow, int LastColumn)>> alike in blocks) {
                    foreach ((int row, int column, int lastRow, int lastColumn) in alike.Value) {
                        cancellationToken.ThrowIfCancellationRequested();
                        ExcelRange range = sheet.Range(row + 1, column + 1, lastRow + 1, lastColumn + 1);
                        CellLook look = alike.Key;
                        if (look.Fill is { } fill) range.SetFillColor(fill);
                        if (look.Color is { } color) range.SetColor(color);
                        if (look.Bold) range.SetBold();
                        if (look.Italic) range.SetItalic();
                        foreach (IGrouping<PdfCore.PdfLogicalTableBorder, ExcelCellBorders> side in new[] {
                                (Border: look.Borders.Left, Side: ExcelCellBorders.Left), (Border: look.Borders.Top, Side: ExcelCellBorders.Top),
                                (Border: look.Borders.Right, Side: ExcelCellBorders.Right), (Border: look.Borders.Bottom, Side: ExcelCellBorders.Bottom)
                            }.Where(static side => side.Border.IsDrawn).GroupBy(static side => side.Border, static side => side.Side)) {
                            range.SetBorder(side.Aggregate(static (first, second) => first | second), GetBorderStyle(side.Key.Width), side.Key.Color);
                        }
                    }
                }
            }

            private static ExcelBorderStyle GetBorderStyle(double points) =>
                points <= 1.1D ? ExcelBorderStyle.Thin : points <= 2D ? ExcelBorderStyle.Medium : ExcelBorderStyle.Thick;

            internal void ApplyMerges(ExcelSheet sheet, CancellationToken cancellationToken) {
                foreach (Merge merge in _merges) {
                    cancellationToken.ThrowIfCancellationRequested();
                    ExcelRange range = sheet.Range(merge.Row + 1, merge.Column + 1, merge.Row + merge.RowSpan, merge.Column + merge.ColumnSpan).Merge();
                    if (merge.IsCentered) range.SetHorizontalAlignment(ExcelHorizontalAlignment.Center);
                    if (merge.RowSpan > 1) range.SetVerticalAlignment(ExcelVerticalAlignment.Center);
                }
            }

            /// <summary>
            /// Wraps the texts that take several lines in the PDF. Fitted columns are then no wider than the longest line in them, so that
            /// one long description does not push every other column off the screen. Texts that fit on one line stay there.
            /// </summary>
            internal void WrapLongTexts(ExcelSheet sheet, bool fitsColumns, CancellationToken cancellationToken) {
                var widths = new double[_columnCount];
                var wrapped = new List<(int Row, int Column, int Lines, string Text, int Padding)>();
                var wide = new HashSet<(int Row, int Column)>();
                foreach (Merge merge in _merges) {
                    if (merge.ColumnSpan == 1) continue;
                    for (int cell = 0; cell < merge.RowSpan * merge.ColumnSpan; cell++) wide.Add((merge.Row + cell / merge.ColumnSpan, merge.Column + cell % merge.ColumnSpan));
                }
                for (int row = 0; row < _sources.Length; row++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (_sources[row] is not { Table.Layout: { } layout } source) continue;
                    for (int column = 0; column < Math.Min(_columnCount, source.Table.Columns.Count); column++) {
                        if (wide.Contains((row, column))) continue;
                        // The buttons of the filter stand beside the headings.
                        int padding = WrappedColumnPadding + (row < FirstBodyRow - 1 ? 2 : 0);
                        string text = column < source.Table.Rows[source.Row].Count ? source.Table.Rows[source.Row][column] : string.Empty;
                        // Words that a narrow column broke are whole again.
                        int word = text.Split(' ').Max(static part => part.Length);
                        widths[column] = Math.Max(widths[column], GetWidth(Math.Max(word, layout.GetLongestLine(source.Row, column)), padding));
                        int lines = layout.GetLineCount(source.Row, column);
                        if (lines > 1) wrapped.Add((row, column, lines, text, padding));
                    }
                }
                if (wrapped.Count == 0) return;
                if (!fitsColumns) {
                    foreach ((int row, int column, _, _, _) in wrapped) sheet.Cell(row + 1, column + 1).SetWrapText();
                    return;
                }
                var wrappedColumns = new HashSet<int>(wrapped.Select(static cell => cell.Column));
                var limits = new Dictionary<int, ExcelColumnWidth>();
                foreach (ExcelColumnInfo definition in sheet.GetColumnDefinitions(cancellationToken)) {
                    if (!definition.CustomWidth || definition.StoredWidth is not double width) continue;
                    for (int column = Math.Max(1, definition.StartIndex); column <= Math.Min(_columnCount, definition.EndIndex); column++) {
                        double limit = widths[column - 1] = Math.Max(MinimumWrappedColumnWidth, widths[column - 1]);
                        if (width > limit && wrappedColumns.Contains(column - 1)) limits.Add(column, ExcelColumnWidth.Characters(limit));
                    }
                }
                // The other columns are as wide as their longest text.
                if (limits.Count == 0) return;
                sheet.ColumnWidths(limits);
                var lineCounts = new Dictionary<int, int>();
                foreach ((int row, int column, int lines, string text, int padding) in wrapped) {
                    if (!limits.ContainsKey(column + 1) || GetWidth(text.Length, padding) <= widths[column]) continue;
                    sheet.Cell(row + 1, column + 1).SetWrapText();
                    lineCounts[row + 1] = Math.Max(Math.Min(lines, CountLines(text, widths[column])), lineCounts.TryGetValue(row + 1, out int most) ? most : 1);
                }
                sheet.AutoFitRows(cancellationToken: cancellationToken);
                LimitRowHeights(sheet, lineCounts, cancellationToken);
            }

            private static double GetWidth(int characters, int padding) => Math.Ceiling(characters * WrappedColumnRoom) + padding;

            // A column can be wider than in the PDF, so that a text takes fewer lines. Capital letters are wider than digits.
            private static int CountLines(string text, double width) {
                int lines = 1;
                double used = 0D;
                foreach (string word in text.Split(' ')) {
                    double length = word.Sum(static letter => char.IsUpper(letter) ? 1.3D : 1D);
                    if (used > 0D && used + 1D + length > width) {
                        lines++;
                        used = length;
                    } else {
                        used += (used > 0D ? 1D : 0D) + length;
                    }
                }
                return lines;
            }

            // Fitted rows allow for more lines than a text takes.
            private static void LimitRowHeights(ExcelSheet sheet, Dictionary<int, int> lineCounts, CancellationToken cancellationToken) {
                List<(int Row, double Height)> rows = sheet.GetRowDefinitions().Where(static row => row.Height.HasValue)
                    .Select(static row => (row.Index, row.Height!.Value.ToPoints())).ToList();
                if (rows.Count == 0) return;
                double line = rows.Min(static row => row.Height);
                foreach ((int row, double height) in rows) {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!lineCounts.TryGetValue(row, out int lines)) continue;
                    double limit = lines * line + WrappedRowPadding;
                    if (height > limit) sheet.SetExactRowHeight(row, OfficeLength.Points(limit));
                }
            }
        }
    }
}
