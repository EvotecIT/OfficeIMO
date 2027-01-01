namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private sealed partial class LayoutContext {
        /// <summary>Preserves a fitting kept trailing group and row measurement for a kept leading block.</summary>
        private static ColumnBalanceUnit JoinColumnBalanceUnits(ColumnBalanceUnit first, ColumnBalanceUnit second) =>
            first.RowFragment == null && second.RowFragment is { } leading ?
                // The row keeps its own notes, and those before it come with its first line.
                new ColumnBalanceUnit(leading.WithSpacing(leading.Before + first.Height,
                    leading.MovedBefore + first.Height + first.ContinuationHeight, leading.After, GetUnitFootnotes(first).SelectMany(group => group)), first.SpacingBefore) :
                // A fitting last row and its next block must remain atomic, just as in ordinary table flow.
                new ColumnBalanceUnit(first.Height + second.SpacingBefore + second.Height, first.ContinuationHeight, first.SpacingBefore) {
                    NoteGroups = PdfFootnoteDefinition.AnyCreated ? GetUnitFootnotes(first).Concat(GetUnitFootnotes(second)).ToArray() : null
                };

        private static bool PackColumnBalanceRowFragment(ColumnBalanceRowFragment fragment, double height,
            int columnCount, ref int columns, ref double used, double continuationPadding = 0D, double spacingBefore = 0D,
            Action<double>? finishColumn = null, ColumnFootnotes? notes = null) {
            int start = fragment.StartLine;
            double before = fragment.Before + (used > continuationPadding + .001D ? spacingBefore : 0D);
            while (start < fragment.Rows.LineCounts[fragment.RowIndex]) {
                int remaining = fragment.Rows.LineCounts[fragment.RowIndex] - start;
                double whole = fragment.Measure(start, remaining);
                if (used + before + whole + fragment.After <= height + 0.001D) {
                    notes?.Add(fragment.GetFootnotes(start, remaining), columns == 1 && used <= continuationPadding + .001D);
                    used += before + whole + fragment.After;
                    return true;
                }
                double available = height - used - before;
                int take = fragment.Fit(start, available, used + before > continuationPadding + 0.001D);
                // The last fragment must also leave room for a kept trailing block or footer.
                if (take == remaining)
                    take = fragment.Fit(start, available, used + before > continuationPadding + 0.001D, remaining - 1);
                if (take == 0) {
                    if (used <= continuationPadding + 0.001D) return false;
                    before = start == fragment.StartLine ? fragment.MovedBefore : fragment.SplitBefore;
                } else {
                    notes?.Add(fragment.GetFootnotes(start, take), columns == 1 && used <= continuationPadding + .001D);
                    used += before + fragment.Measure(start, take);
                    start += take;
                    before = fragment.SplitBefore;
                }
                finishColumn?.Invoke(used);
                if (++columns > columnCount) return false;
                used = continuationPadding;
            }
            return true;
        }

        /// <summary>A row cursor with the same per-cell height and paragraph-boundary rules used by table painting.</summary>
        private sealed class ColumnBalanceRowFragment {
            private readonly LayoutContext owner;
            private readonly TableBlock table;
            private readonly PdfTableStyle style;
            private readonly int columnCount;
            private readonly double[] columnWidths;
            private readonly double gap;
            private readonly double fullFrameHeight;
            // The notes of the rows that are measured together with this one.
            private readonly PdfFootnoteDefinition[]? notesBefore;
            private readonly PdfFootnoteDefinition[]? notesAfter;

            public ColumnBalanceRowFragment(LayoutContext owner, TableBlock table, PdfTableStyle style, PreparedFlowTableRows rows,
                int columnCount, double[] columnWidths, double gap, int rowIndex, int startLine,
                double fullFrameHeight, double before, double movedBefore, double splitBefore, double after,
                PdfFootnoteDefinition[]? notesBefore, PdfFootnoteDefinition[]? notesAfter) {
                this.owner = owner; this.table = table; this.style = style; Rows = rows; this.columnCount = columnCount;
                this.columnWidths = columnWidths; this.gap = gap; RowIndex = rowIndex; StartLine = startLine;
                this.fullFrameHeight = fullFrameHeight; Before = before; MovedBefore = movedBefore;
                SplitBefore = splitBefore; After = after; this.notesBefore = notesBefore; this.notesAfter = notesAfter;
            }
            public PreparedFlowTableRows Rows { get; }
            public int RowIndex { get; }
            public int StartLine { get; }
            public double Before { get; }
            public double MovedBefore { get; }
            public double SplitBefore { get; }
            public double After { get; }
            public double Height => Before + Measure(StartLine, Rows.LineCounts[RowIndex] - StartLine) + After;
            public double Measure(int start, int count) => MeasurePreparedTableRowSegmentHeight(table, style, Rows,
                columnCount, columnWidths, gap, RowIndex, start, count, suppressCellObjects: false);
            public int Fit(int start, double available, bool requireDefaultFirstFragment, int? maximumLineCount = null) =>
                GetPreparedTableRowSegmentLineCountThatFits(table, style, Rows, columnCount, columnWidths, gap,
                    RowIndex, start, available, fullFrameHeight, canMoveToNextFrame: true,
                    requireDefaultFirstFragment, maximumLineCount);
            public IEnumerable<PdfFootnoteDefinition> Footnotes => GetFootnotes(StartLine, Rows.LineCounts[RowIndex] - StartLine).SelectMany(line => line);
            /// <summary>The notes of some lines of the row, line by line. Text that is turned or spans rows counts with the first line.</summary>
            public IReadOnlyList<IReadOnlyList<PdfFootnoteDefinition>> GetFootnotes(int start, int count) {
                if (!PdfFootnoteDefinition.AnyCreated || count <= 0) return Array.Empty<IReadOnlyList<PdfFootnoteDefinition>>();
                var lines = new List<PdfFootnoteDefinition>[count];
                for (int line = 0; line < count; line++) lines[line] = new List<PdfFootnoteDefinition>();
                if (start == StartLine && notesBefore != null) lines[0].AddRange(notesBefore);
                foreach (TableCellLayout cell in GetTableCellLayouts(table, RowIndex, columnCount)) {
                    if (!TableCellHasFootnotes(cell)) continue;
                    List<PdfFootnoteDefinition> visible = owner.GetMeasuredCellFootnotes(style, Rows, columnWidths, gap, RowIndex, cell, start, count, Measure(start, count)).ToList();
                    List<List<RichSeg>> text = Rows.Lines[RowIndex][cell.Column].Lines;
                    if (cell.TextRotation != 0 || cell.RowSpan > 1) {
                        if (start == 0) lines[0].AddRange(visible);
                    } else for (int line = 0; line < count && start + line < text.Count; line++)
                        lines[line].AddRange(text[start + line].Select(segment => segment.FootnoteReference).OfType<PdfFootnoteDefinition>().Where(visible.Contains));
                }
                if (start + count >= Rows.LineCounts[RowIndex] && notesAfter != null) lines[count - 1].AddRange(notesAfter);
                return lines;
            }
            public ColumnBalanceRowFragment WithSpacing(double before, double movedBefore, double after, IEnumerable<PdfFootnoteDefinition> earlierNotes) =>
                new(owner, table, style, Rows, columnCount, columnWidths, gap, RowIndex, StartLine, fullFrameHeight,
                    before, movedBefore, SplitBefore, after,
                    PdfFootnoteDefinition.AnyCreated ? earlierNotes.Concat(notesBefore ?? Array.Empty<PdfFootnoteDefinition>()).ToArray() : null, notesAfter);
        }
    }
}
