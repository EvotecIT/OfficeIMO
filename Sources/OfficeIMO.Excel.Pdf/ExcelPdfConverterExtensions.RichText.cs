using System.Text;

namespace OfficeIMO.Excel.Pdf {
    public static partial class ExcelPdfConverterExtensions {
        /// <summary>A piece of cell text with the style it is shown in: the cell's own, or the cell's with the font of a run.</summary>
        private readonly struct CellTextPart {
            public CellTextPart(string text, ExcelCellStyleInfo? style) {
                Text = text;
                Style = style;
            }

            public string Text { get; }
            public ExcelCellStyleInfo? Style { get; }
        }

        /// <summary>Reads the runs of the cells with mixed formatting, by cell reference, or null when there are none.</summary>
        private static Dictionary<string, IReadOnlyList<ExcelRichTextRun>>? ReadRichTextData(ExcelSheet? workbookSheet, object?[,] values,
            ExcelCellStyleInfo?[,]? styles, string?[,]? cellReferences, Lazy<bool> sharedStringsMayHaveRuns, ExcelPdfExportOptions options) {
            if (workbookSheet == null || cellReferences == null || !options.Uses(ExcelPdfWorksheetFeatures.CellStyles)) return null;
            Dictionary<string, IReadOnlyList<ExcelRichTextRun>>? result = null;
            var cache = new Dictionary<(int Index, int Font), IReadOnlyList<ExcelRichTextRun>>();
            var plainStyle = new ExcelCellStyleInfo();
            for (int row = 0; row < values.GetLength(0); row++) {
                options.CancellationToken.ThrowIfCancellationRequested();
                for (int column = 0; column < values.GetLength(1); column++) {
                    if (values[row, column] is not string { Length: > 0 } || cellReferences[row, column] is not string reference) continue;
                    (int Row, int Col) cell = ExcelA1.ParseCellRef(reference);
                    IReadOnlyList<ExcelRichTextRun> runs = workbookSheet.GetDisplayRichText(cell.Row, cell.Col,
                        GetCellStyle(styles, row, column) ?? plainStyle, sharedStringsMayHaveRuns.Value, cache);
                    if (runs.Count == 0) continue;
                    result ??= new Dictionary<string, IReadOnlyList<ExcelRichTextRun>>(StringComparer.Ordinal);
                    result[reference] = runs;
                }
            }

            return result;
        }

        /// <summary>
        /// Splits the displayed text of a cell into its runs, or returns null when the cell has one format. The words a
        /// number format puts around the text are in the font of the cell.
        /// </summary>
        private static IReadOnlyList<CellTextPart>? GetCellTextParts(IReadOnlyDictionary<string, IReadOnlyList<ExcelRichTextRun>>? richText,
            string? cellReference, string text, ExcelCellStyleInfo? style) {
            if (richText == null || cellReference == null || !richText.TryGetValue(cellReference, out IReadOnlyList<ExcelRichTextRun>? runs)) return null;
            string runText = string.Concat(runs.Select(run => run.Text));
            int start = runText.Length == 0 ? -1 : text.IndexOf(runText, StringComparison.Ordinal);
            // A format without a text placeholder shows its own words instead of the text.
            if (start < 0) return null;
            var parts = new List<CellTextPart>(runs.Count + 2);
            if (start > 0) parts.Add(new CellTextPart(text.Substring(0, start), style));
            ExcelCellStyleInfo cellStyle = style ?? new ExcelCellStyleInfo();
            foreach (ExcelRichTextRun run in runs) {
                if (run.Text.Length > 0) parts.Add(new CellTextPart(run.Text, cellStyle.CopyWithRun(run)));
            }
            int end = start + runText.Length;
            if (end < text.Length) parts.Add(new CellTextPart(text.Substring(end), style));
            return parts;
        }

        /// <summary>The parts of a cell's text, which is one part when the cell has one format.</summary>
        private static IReadOnlyList<CellTextPart> GetAllCellTextParts(SheetExportData data, int row, int column, string text, ExcelCellStyleInfo? style) =>
            GetCellTextParts(data.RichText, GetTextReference(data, row, column),
                text, style) ?? new[] { new CellTextPart(text, style) };

        /// <summary>Puts every character on a line of its own, as Excel stacks vertical text.</summary>
        private static IReadOnlyList<CellTextPart> StackCellText(IReadOnlyList<CellTextPart> parts) {
            var result = new List<CellTextPart>(parts.Count);
            foreach (CellTextPart part in parts) {
                var stacked = new StringBuilder(part.Text.Length * 2);
                System.Globalization.TextElementEnumerator elements = System.Globalization.StringInfo.GetTextElementEnumerator(part.Text);
                while (elements.MoveNext()) {
                    string element = elements.GetTextElement();
                    if (element is "\r" or "\n" or "\r\n") continue;
                    if (stacked.Length > 0 || result.Count > 0) stacked.Append('\n');
                    stacked.Append(element);
                }
                if (stacked.Length > 0) result.Add(new CellTextPart(stacked.ToString(), part.Style));
            }
            return result;
        }

        private static bool HasRichText(SheetExportData data, int row, int column) =>
            data.RichText != null && GetTextReference(data, row, column) is { } reference && data.RichText.ContainsKey(reference);

        // The text of merged cells belongs to their first cell.
        private static string? GetTextReference(SheetExportData data, int row, int column) =>
            data.MergedCells?.GetSpan(row, column)?.ImageAnchorReference ?? data.CellReferences?[row, column];
    }
}
