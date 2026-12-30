using System.Text;

namespace OfficeIMO.Excel.Utilities {
    /// <summary>A piece of cell text with the style it is shown in: the cell's own, or the cell's with the font of a run.</summary>
    internal readonly struct ExcelCellTextPart {
        public ExcelCellTextPart(string text, ExcelCellStyleInfo? style) {
            Text = text;
            Style = style;
        }

        public string Text { get; }
        public ExcelCellStyleInfo? Style { get; }

        /// <summary>
        /// Splits the displayed text of a cell into its runs, or returns null when the text is not the text of the runs. The words a
        /// number format puts around the text are in the font of the cell.
        /// </summary>
        internal static IReadOnlyList<ExcelCellTextPart>? FromRuns(IReadOnlyList<ExcelRichTextRun> runs, string text, ExcelCellStyleInfo? style) {
            string runText = string.Concat(runs.Select(run => run.Text));
            int start = runText.Length == 0 ? -1 : text.IndexOf(runText, StringComparison.Ordinal);
            // A format without a text placeholder shows its own words instead of the text.
            if (start < 0) return null;
            var parts = new List<ExcelCellTextPart>(runs.Count + 2);
            if (start > 0) parts.Add(new ExcelCellTextPart(text.Substring(0, start), style));
            ExcelCellStyleInfo cellStyle = style ?? new ExcelCellStyleInfo();
            foreach (ExcelRichTextRun run in runs) {
                if (run.Text.Length > 0) parts.Add(new ExcelCellTextPart(run.Text, cellStyle.CopyWithRun(run)));
            }
            int end = start + runText.Length;
            if (end < text.Length) parts.Add(new ExcelCellTextPart(text.Substring(end), style));
            return parts;
        }

        /// <summary>Puts every character on a line of its own, as Excel stacks vertical text.</summary>
        internal static IReadOnlyList<ExcelCellTextPart> Stack(IReadOnlyList<ExcelCellTextPart> parts) {
            var result = new List<ExcelCellTextPart>(parts.Count);
            foreach (ExcelCellTextPart part in parts) {
                var stacked = new StringBuilder(part.Text.Length * 2);
                System.Globalization.TextElementEnumerator elements = System.Globalization.StringInfo.GetTextElementEnumerator(part.Text);
                while (elements.MoveNext()) {
                    string element = elements.GetTextElement();
                    if (element is "\r" or "\n" or "\r\n") continue;
                    if (stacked.Length > 0 || result.Count > 0) stacked.Append('\n');
                    stacked.Append(element);
                }
                if (stacked.Length > 0) result.Add(new ExcelCellTextPart(stacked.ToString(), part.Style));
            }
            return result;
        }
    }
}
