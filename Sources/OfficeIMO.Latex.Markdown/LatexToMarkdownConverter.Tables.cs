using System.Globalization;

namespace OfficeIMO.Latex.Markdown;

internal static partial class LatexToMarkdownConverter {
    private static TableBlock ConvertTable(
        LatexProjectionContext context,
        LatexTable source,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        var target = new TableBlock();
        ApplyColumnAlignments(context, source, target, diagnostics);
        ProjectedCell[][] rows = ReadCells(context, source, diagnostics, out long columnCount);
        int headerRows = CountHeaderRows(rows);
        // Markdown's object-tree binder pads every row to the effective column count.
        // Check the expanded shape before creating any projected cells.
        const int maximumProjectedColumns = 4096;
        long columns = Math.Max(target.Alignments.Count, columnCount);
        // Even an empty table materializes an aligned header when Reader asks for HeaderCells.
        long projectedRows = rows.Length == 0 ? (columns > 0 ? 1L : 0L)
            : rows.Length + (headerRows > 0 ? 0L : 1L);
        if (columns > maximumProjectedColumns)
            throw new System.IO.InvalidDataException("LaTeX table exceeds the Markdown projection cell limit.");
        context.ChargeProjectedTableCells(columns * projectedRows);
        ResolveRowSpans(rows, (int)columnCount, headerRows, diagnostics);
        var structuredHeaders = new List<TableCell>();
        var structuredRows = new List<IReadOnlyList<TableCell>>();
        if (headerRows == 0 && rows.Length > 0) {
            for (int index = 0; index < Math.Max(1L, columnCount); index++) {
                target.HeaderList.Add(string.Empty);
                structuredHeaders.Add(new TableCell(new IMarkdownBlock[] { new ParagraphBlock(new InlineSequence()) }));
            }
            diagnostics.Add(new LatexMarkdownConversionDiagnostic(
                "LATEXMD211", LatexMarkdownConversionOutcome.Simplified, "table-header",
                "A blank Markdown header was added because pipe tables require a header row.", source.Environment.Syntax.Span));
        }
        // Per column, the first row that no cell from above covers.
        var coveredUntil = new int[(int)columnCount];
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            context.CheckCancellation();
            var values = new List<string>();
            var cells = new List<TableCell>();
            foreach (ProjectedCell sourceCell in rows[rowIndex]) {
                context.CheckCancellation();
                if (sourceCell.IsBlank && IsCovered(sourceCell, rowIndex)) {
                    // The empty cells that a tabular row has below a merged cell belong to that cell.
                    for (int offset = 0; offset < sourceCell.ColumnSpan; offset++) {
                        if (coveredUntil[sourceCell.Column + offset] <= rowIndex) AddCell(new InlineSequence(), 1, 1, null);
                    }
                    continue;
                }
                OfficeAlignment? columnAlignment = (sourceCell.Column < target.Alignments.Count ? target.Alignments[sourceCell.Column] : null) ?? OfficeAlignment.Left;
                AddCell(LatexInlineToMarkdownConverter.Convert(context, sourceCell.Content, diagnostics), sourceCell.ColumnSpan, sourceCell.RowSpan,
                    sourceCell.Alignment == columnAlignment ? null : sourceCell.Alignment);
                for (int offset = 0; offset < sourceCell.ColumnSpan; offset++) coveredUntil[sourceCell.Column + offset] = rowIndex + sourceCell.RowSpan;
            }
            if (rowIndex == 0 && headerRows > 0) {
                target.HeaderList.AddRange(values);
                structuredHeaders.AddRange(cells);
            } else {
                target.RowList.Add(values);
                structuredRows.Add(cells);
            }

            void AddCell(InlineSequence inlines, int columnSpan, int rowSpan, OfficeAlignment? alignment) {
                using var cellDocument = MarkdownDocument.Create();
                cellDocument.Add(new ParagraphBlock(inlines));
                values.Add(cellDocument.ToMarkdown().Trim());
                cells.Add(new TableCell(new IMarkdownBlock[] { new ParagraphBlock(inlines) }) {
                    ColumnSpan = columnSpan, RowSpan = rowSpan, Alignment = alignment
                });
            }
        }
        bool IsCovered(ProjectedCell cell, int rowIndex) {
            for (int offset = 0; offset < cell.ColumnSpan; offset++) {
                if (coveredUntil[cell.Column + offset] > rowIndex) return true;
            }
            return false;
        }
        target.AdditionalHeaderRowCount = Math.Max(0, headerRows - 1);
        target.SetStructuredCells(structuredHeaders, structuredRows, target.ComputeContentSignature());
        LatexEnvironment? container = context.FindAncestorEnvironment(source.Environment, "table");
        LatexCommand? caption = context.FindDirectCommand(container, "caption");
        LatexCommand? label = context.FindDirectCommand(container, "label");
        string captionText = LatexInlineToMarkdownConverter.ReadDisplayArgument(context, caption?.GetRequiredArgument(0), diagnostics, "table-caption");
        string labelText = LatexInlineToMarkdownConverter.ReadArgumentSource(context, label?.GetRequiredArgument(0), diagnostics);
        if (!string.IsNullOrWhiteSpace(captionText) || !string.IsNullOrWhiteSpace(labelText)) {
            var attributes = string.IsNullOrWhiteSpace(captionText)
                ? null
                : new[] { new KeyValuePair<string, string?>("caption", captionText) };
            target.SetAttributes(MarkdownAttributeSet.Create(labelText, attributes: attributes));
        }
        return target;
    }

    private static ProjectedCell[][] ReadCells(LatexProjectionContext context, LatexTable source,
        List<LatexMarkdownConversionDiagnostic> diagnostics, out long columnCount) {
        var rows = new ProjectedCell[source.Rows.Count][];
        columnCount = 0;
        for (int rowIndex = 0; rowIndex < rows.Length; rowIndex++) {
            IReadOnlyList<LatexTableCell> sourceCells = source.Rows[rowIndex].Cells;
            var row = rows[rowIndex] = new ProjectedCell[sourceCells.Count];
            long column = 0;
            for (int cellIndex = 0; cellIndex < row.Length; cellIndex++) {
                context.CheckCancellation();
                row[cellIndex] = ReadCell(context, sourceCells[cellIndex].Span, diagnostics);
                row[cellIndex].Column = (int)Math.Min(column, int.MaxValue);
                column += row[cellIndex].ColumnSpan;
            }
            columnCount = Math.Max(columnCount, column);
        }
        // Rules below the last row are not a row of their own.
        if (rows.Length > 0 && rows[rows.Length - 1] is { Length: 1 } last && last[0].IsBlank && last[0].FollowsRule) Array.Resize(ref rows, rows.Length - 1);
        return rows;
    }

    // Reads the rules before a cell and the \multicolumn and \multirow commands that enclose all of its content.
    private static ProjectedCell ReadCell(LatexProjectionContext context, LatexSourceSpan span, List<LatexMarkdownConversionDiagnostic> diagnostics) {
        var cell = new ProjectedCell { Content = span };
        string text = context.Document.Source.Text;
        int start = span.Start.Offset, end = span.End.Offset;
        while (true) {
            start = SkipBlank(text, start, end);
            while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
            LatexCommand? command = start == end ? null : context.InlineCandidates(start, end).FirstOrDefault()?.Command;
            if (command == null || command.Syntax.StartOffset != start) break;
            if (command.Name is "hline" or "toprule" or "midrule" or "bottomrule" or "cline" or "cmidrule") {
                cell.FollowsRule = true;
                start = command.Syntax.EndOffset;
                if (command.Name is "cline" or "cmidrule" && command.Arguments.Count == 0) {
                    SkipRuleArgument(text, ref start, end, '(', ')');
                    SkipRuleArgument(text, ref start, end, '{', '}');
                }
                continue;
            }
            if (SkipBlank(text, command.Syntax.EndOffset, end) != end || command.GetRequiredArgument(2) is not { } content
                || !int.TryParse(command.GetRequiredArgument(0)!.Content.Trim(), NumberStyles.AllowLeadingSign, CultureInfo.InvariantCulture, out int count)) break;
            if (command.Name == "multicolumn" && count > 0 && cell.ColumnSpan == 1) {
                cell.ColumnSpan = count;
                string format = command.GetRequiredArgument(1)!.Content;
                if (format.Trim() is not ("l" or "c" or "r")) AddCellFormatDiagnostic(command, diagnostics);
                cell.Alignment = format.Replace("|", string.Empty).Trim() switch {
                    "l" => OfficeAlignment.Left, "c" => OfficeAlignment.Center, "r" => OfficeAlignment.Right, _ => null
                };
            } else if (command.Name == "multirow" && count != 0 && cell.RowSpan == 1) {
                if (command.GetRequiredArgument(1)!.Content.Trim() != "*"
                    || command.Arguments.Any(static argument => argument.IsOptional && argument.Content.Trim() != "c")) AddCellFormatDiagnostic(command, diagnostics);
                if (count > 0) cell.RowSpan = count;
                else if (count < -1) diagnostics.Add(new LatexMarkdownConversionDiagnostic(
                    "LATEXMD216", LatexMarkdownConversionOutcome.Simplified, "table-spans",
                    "A cell that is merged with the rows above it was kept as a single cell.", command.Syntax.Span));
            } else {
                break;
            }
            start = content.ContentSpan.Start.Offset;
            end = content.ContentSpan.End.Offset;
        }
        cell.Content = context.Document.Source.CreateSpan(start, end);
        cell.IsBlank = start == end;
        cell.IsBold = string.CompareOrdinal(text, start, "\\textbf", 0, "\\textbf".Length) == 0 && end - start >= "\\textbf".Length;
        return cell;
    }

    private static void AddCellFormatDiagnostic(LatexCommand command, List<LatexMarkdownConversionDiagnostic> diagnostics) =>
        diagnostics.Add(new LatexMarkdownConversionDiagnostic(
            "LATEXMD215", LatexMarkdownConversionOutcome.Simplified, "table-columns",
            "The widths, modifiers or vertical rules of a merged cell are not represented by Markdown tables.", command.GetRequiredArgument(1)!.ContentSpan));

    // Skips whitespace and comments.
    private static int SkipBlank(string text, int start, int end) {
        while (start < end && (char.IsWhiteSpace(text[start]) || text[start] == '%')) {
            if (text[start] == '%') {
                while (start < end && text[start] is not ('\r' or '\n')) start++;
            } else {
                start++;
            }
        }
        return start;
    }

    private static void SkipRuleArgument(string text, ref int start, int end, char opening, char closing) {
        if (start >= end || text[start] != opening) return;
        // The argument is a column range or a trim, so a longer search only repeats work.
        int close = text.IndexOf(closing, start, Math.Min(end - start, 256));
        if (close >= 0) start = close + 1;
    }

    // Bold rows down to the first rule are the header. Without such a rule only the first row is.
    private static int CountHeaderRows(ProjectedCell[][] rows) {
        if (rows.Length < 2 || !IsHeaderRow(rows[0])) return 0;
        int count = 1;
        // The first row that no merged cell of the rows above reaches. A blank row before it belongs to them.
        long coveredUntil = rows[0].Max(static cell => cell.RowSpan);
        while (count < rows.Length && !rows[count][0].FollowsRule &&
            (IsHeaderRow(rows[count]) || count < coveredUntil && rows[count].All(static cell => cell.IsBlank))) {
            foreach (ProjectedCell cell in rows[count]) coveredUntil = Math.Max(coveredUntil, (long)count + cell.RowSpan);
            count++;
        }
        return count < rows.Length && rows[count][0].FollowsRule ? count : 1;

        static bool IsHeaderRow(ProjectedCell[] row) => row.Any(static cell => cell.IsBold) && row.All(static cell => cell.IsBold || cell.IsBlank);
    }

    // A merged cell ends at the first row that has content of its own in one of its columns. The first header row stands alone
    // in the Markdown model, and merged cells of the ones below it end with the header.
    private static void ResolveRowSpans(ProjectedCell[][] rows, int columnCount, int headerRows, List<LatexMarkdownConversionDiagnostic> diagnostics) {
        if (!rows.Any(static row => row.Any(static cell => cell.RowSpan > 1))) return;
        // Per column, the first row below the current one with content of its own. The rows are read bottom up.
        var nextContent = new int[columnCount];
        for (int column = 0; column < columnCount; column++) nextContent[column] = rows.Length;
        for (int rowIndex = rows.Length - 1; rowIndex >= 0; rowIndex--) {
            foreach (ProjectedCell cell in rows[rowIndex]) {
                int end = rowIndex >= headerRows ? rows.Length : rowIndex == 0 ? 1 : headerRows;
                for (int offset = 0; offset < cell.ColumnSpan; offset++) end = Math.Min(end, nextContent[cell.Column + offset]);
                int declared = cell.RowSpan;
                cell.RowSpan = Math.Min(declared, end - rowIndex);
                if (cell.RowSpan < declared) diagnostics.Add(new LatexMarkdownConversionDiagnostic(
                    "LATEXMD216", LatexMarkdownConversionOutcome.Simplified, "table-spans",
                    "A merged cell was shortened because it starts in the header, reaches over a row with content in the same column or is taller than the table.", cell.Content));
            }
            foreach (ProjectedCell cell in rows[rowIndex]) {
                if (cell.IsBlank && cell.RowSpan == 1) continue;
                for (int offset = 0; offset < cell.ColumnSpan; offset++) nextContent[cell.Column + offset] = rowIndex;
            }
        }
    }

    private sealed class ProjectedCell {
        internal LatexSourceSpan Content { get; set; }
        internal int Column { get; set; }
        internal int ColumnSpan { get; set; } = 1;
        internal int RowSpan { get; set; } = 1;
        internal OfficeAlignment? Alignment { get; set; }
        internal bool IsBlank { get; set; }
        internal bool IsBold { get; set; }
        internal bool FollowsRule { get; set; }
    }

    private static void ApplyColumnAlignments(LatexProjectionContext context, LatexTable source, TableBlock target,
        List<LatexMarkdownConversionDiagnostic> diagnostics) {
        string specification = source.ColumnSpecification;
        bool rules = false, unsupported = false;
        var alignments = new List<OfficeAlignment?>();
        for (int index = 0; index < specification.Length; index++) {
            if ((index & 1023) == 0) context.CheckCancellation();
            char column = specification[index];
            if (char.IsWhiteSpace(column)) continue;
            if (column == '|') { rules = true; continue; }
            if (column == 'l') alignments.Add(OfficeAlignment.Left);
            else if (column == 'c') alignments.Add(OfficeAlignment.Center);
            else if (column == 'r') alignments.Add(OfficeAlignment.Right);
            else { unsupported = true; break; }
        }
        if (!unsupported) target.AlignmentList.AddRange(alignments);
        if (unsupported || rules) diagnostics.Add(new LatexMarkdownConversionDiagnostic(
            "LATEXMD215", LatexMarkdownConversionOutcome.Simplified, "table-columns",
            unsupported ? "The TeX column specification uses unsupported widths, modifiers, or repetition; target column alignment uses its defaults."
                : "Column alignment was retained; TeX vertical rule styling is not represented by Markdown pipe tables.",
            source.Environment.BeginCommand.GetRequiredArgument(1)?.ContentSpan ?? source.Environment.BeginCommand.Syntax.Span));
    }

}
