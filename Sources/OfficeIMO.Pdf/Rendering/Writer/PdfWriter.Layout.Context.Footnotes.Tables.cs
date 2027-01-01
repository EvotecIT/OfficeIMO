namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Continues a table of a note, and what follows it, in another width. Null where the rest of the table cannot be wrapped again.</summary>
        private FootnoteCursor? ContinueFootnoteTable(FootnoteCursor cursor, double frameWidth) {
            if (cursor.Table is not { } position || cursor.Note.Units[cursor.Start] is not { Table: { } before, Block: TableBlock table } ||
                Continue(table) is not { } whole) return null;
            // Columns that stay as wide as they were keep their lines, and with them the exact place in the table.
            if (before.Widths.SequenceEqual(whole.Geometry.Widths)) return new FootnoteCursor(whole.Note, whole.Unit, position);
            for (int row = 0; row < position.Row; row++)
                if (GetTableCellLayouts(table, row, before.Columns).Any(cell => cell.RowSpan > position.Row - row)) return null;
            if (position.Line == 0 && !position.SpanTail && position.Cells == null) return StartRow(whole);
            return WithRemainingRow(table, before, position) is { } rest && Continue(rest) is { } part ? StartRow(part) : null;

            (PreparedFootnote Note, int Unit, PreparedTableGeometry Geometry)? Continue(TableBlock continued) {
                PreparedFootnote note = cursor.Note;
                if (GetRemainingFootnoteBlocks(cursor, note.Blocks, note.BlockStarts, note.Units.Count, continued) is not { } remaining) return null;
                PreparedFootnote next = PrepareFootnote(note.Definition, remaining, frameWidth);
                int unit = next.Units.FindIndex(candidate => ReferenceEquals(candidate.Block, continued));
                return unit >= 0 && next.Units[unit].Table is { } geometry ? (next, unit, geometry) : null;
            }

            FootnoteCursor StartRow((PreparedFootnote Note, int Unit, PreparedTableGeometry Geometry) next) =>
                new(next.Note, next.Unit, new TableFlowCursor(position.Row, 0, CreateTableSpanFlow(next.Geometry)) { Drawn = position.Drawn });
        }

        /// <summary>The same table with only the text of a row that earlier frames don't show yet. Null where the row holds more than text.</summary>
        private TableBlock? WithRemainingRow(TableBlock table, PreparedTableGeometry geometry, TableFlowCursor position) {
            int row = position.Row;
            var cells = GetTableCellLayouts(table, row, geometry.Columns);
            if (position.SpanTail || position.Cells != null || cells.Count != table.Cells[row].Count || GetTableRowFixedHeight(geometry.Style, row).HasValue ||
                cells.Any(cell => cell.RowSpan > 1 || cell.TextRotation != 0 || cell.Viewport != null || cell.Images.Count > 0 || cell.AnchoredImages.Count > 0 ||
                    cell.CheckBoxes.Count > 0 || cell.FormFields.Count > 0)) return null;
            var remaining = new PdfTableCell[cells.Count];
            for (int index = 0; index < cells.Count; index++) {
                TableCellTextLayout text = geometry.Rows.Lines[row][cells[index].Column];
                int start = Math.Min(position.Line, text.Lines.Count);
                List<PdfTableCellParagraph>? paragraphs = null;
                if (text.ParagraphRanges is { Count: > 0 } ranges) {
                    paragraphs = new List<PdfTableCellParagraph>();
                    foreach (TableCellParagraphRange range in ranges) {
                        int first = Math.Max(start, range.StartLine), end = Math.Min(text.Lines.Count, range.StartLine + range.LineCount);
                        if (first < end) paragraphs.Add(first == range.StartLine ? range.Paragraph
                            : range.Paragraph.Continue(BuildTextRunsFromWrappedLines(text.Lines, first, end - first)));
                    }
                }
                remaining[index] = table.Cells[row][index].WithRemainingText(paragraphs == null || paragraphs.Count == 0
                    ? BuildTextRunsFromWrappedLines(text.Lines, start, text.Lines.Count - start) : paragraphs.SelectMany(paragraph => paragraph.Runs), paragraphs);
            }
            PdfTableStyle style = table.GetLayoutStyle(currentOpts).Clone();
            // The earlier part of the row already has the row's minimum height.
            style.RowMinHeights = Enumerable.Range(0, table.Rows.Count).Select(index => index == row ? global::OfficeIMO.OfficeLength.Zero
                : index < (style.RowMinHeights?.Count ?? 0) ? style.RowMinHeights![index] : (global::OfficeIMO.OfficeLength?)null).ToList();
            return new TableBlock(table.Cells.Select((source, index) => index == row ? remaining : source.ToArray()), table.Alignment, style);
        }
    }
}
