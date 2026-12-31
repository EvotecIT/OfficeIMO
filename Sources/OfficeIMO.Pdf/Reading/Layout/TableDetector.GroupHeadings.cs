namespace OfficeIMO.Pdf;

internal static partial class TableDetector {
    /// <summary>
    /// Adds the line of headings that stand over groups of columns, such as "Group" and "Company" over two years each. It has fewer
    /// texts than the table has columns, so the rows are recognized without it. Every heading has to stand over the middle of a group
    /// and all groups have to be alike, which a caption or a sentence above the table does not do.
    /// </summary>
    internal static void AttachGroupHeadings(List<PdfStructuredTable> tables, List<TextLayoutEngine.TextLine> lines, PdfUnderstandingPageContext context) {
        HashSet<PdfTextSpan>? owned = null;
        foreach (PdfStructuredTable table in tables) {
            context.ConsumeWork();
            int columnCount = table.Columns.Count;
            // A drawn frame says where the table ends.
            if (columnCount < 4 || table.Rows.Count < 3 || table.HasRuledBounds || table.HasClosedCells || table.Kind is "leaders" or "ruling-lattice" ||
                PdfLogicalTableAnalysis.CountTypedColumnHeaderRows(table.Rows, columnCount) == 0) continue;
            TextLayoutEngine.TextLine? above = null;
            context.ConsumeWork(lines.Count);
            foreach (TextLayoutEngine.TextLine line in lines) {
                if (line.Spans.Count == 0 || line.Y <= table.YTop + line.Spans[0].FontSize * 0.5D || above is not null && line.Y >= above.Y ||
                    line.XEnd < table.Columns[0].From || line.XStart > table.Columns[columnCount - 1].To) continue;
                above = line;
            }
            if (above is null || above.Y - table.YTop > above.Spans[0].FontSize * 2.2D || above.VisibleSpansByX.Any(IsQuarterTurned)) continue;
            if (owned is null) {
                owned = new HashSet<PdfTextSpan>();
                foreach (PdfStructuredTable other in tables) {
                    context.ConsumeWork(other.SourceRuns.Count);
                    owned.UnionWith(other.SourceRuns);
                }
            }
            if (above.Spans.Any(owned.Contains) || ReadGroupHeadings(table, above, context) is not { } row) continue;
            table.MutableRows.Insert(0, row);
            table.SourceRuns = above.Spans.Concat(table.SourceRuns).ToArray();
            if (table.SourceLines.Count > 0) table.SourceLines = new[] { above }.Concat(table.SourceLines).ToArray();
            table.YTop = above.Y;
            if (table.LeadingCaption?.Trim() == above.Text.Trim()) table.LeadingCaption = null;
        }
    }

    private static string[]? ReadGroupHeadings(PdfStructuredTable table, TextLayoutEngine.TextLine line, PdfUnderstandingPageContext context) {
        var headings = new List<(List<PdfTextSpan> Spans, double From, double To)>();
        foreach (PdfTextSpan span in line.VisibleSpansByX) {
            context.ConsumeWork();
            double end = span.X + Math.Max(0D, span.Advance);
            if (headings.Count > 0 && span.X - headings[headings.Count - 1].To < span.FontSize) {
                (List<PdfTextSpan> spans, double from, double to) = headings[headings.Count - 1];
                spans.Add(span);
                headings[headings.Count - 1] = (spans, from, Math.Max(to, end));
            } else headings.Add((new List<PdfTextSpan> { span }, span.X, end));
        }
        // The labels of the rows have no group.
        int columns = table.Columns.Count - 1;
        if (headings.Count < 2 || columns % headings.Count != 0 || columns == headings.Count) return null;
        int width = columns / headings.Count;
        string[] row = Enumerable.Repeat(string.Empty, table.Columns.Count).ToArray();
        for (int index = 0; index < headings.Count; index++) {
            int first = 1 + index * width, last = first + width - 1;
            double from = table.Columns[first].From, to = table.Columns[last].To;
            (List<PdfTextSpan> spans, double start, double end) = headings[index];
            if (start < from - 1D || end > to + 1D || Math.Abs((start + end) - (from + to)) / 2D > (to - from) * 0.2D) return null;
            string text = TextLayoutEngine.BuildLineText(spans, context.LayoutOptions.ToEngineOptions()).Trim();
            if (text.Length == 0 || PdfLogicalTableAnalysis.LooksLikeNumericValue(text) && !IsYearHeading(text)) return null;
            row[first] = text;
        }
        return row;
    }

    private static bool IsYearHeading(string text) => text.Length == 4 && text.All(char.IsDigit) && text[0] is '1' or '2';
}
