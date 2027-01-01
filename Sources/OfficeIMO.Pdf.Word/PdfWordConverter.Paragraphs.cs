using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Pdf.Word {
    internal static partial class PdfWordConverter {
        /// <summary>
        /// Joins paragraphs that are one in the source: an indented first line with the lines below it, or a sentence that
        /// goes on after a full line.
        /// </summary>
        private static void JoinContinuedParagraphs(List<ImportItem> items, PdfCore.PdfLineBreakWords? words) {
            var joined = new HashSet<ImportItem>();
            ImportItem? previous = null;
            for (int index = 0; index < items.Count; index++) {
                ImportItem item = items[index];
                if (previous != null && ContinuesParagraph(previous, item)) {
                    previous.Append(item, words);
                    joined.Add(item);
                    continue;
                }
                // A line read as a caption can end within a word too.
                previous = item.Lines.Count > 0 && item.Bounds != null && (item.Kind == ImportItemKind.Paragraph ||
                    item.Kind == ImportItemKind.TextBlock && item.Lines[item.Lines.Count - 1].Text.TrimEnd().EndsWith("-", StringComparison.Ordinal)) ? item : null;
            }
            items.RemoveAll(joined.Contains);
        }

        /// <summary>
        /// Puts the labels of an icon before the text that runs beside the icon, so that they don't cut a sentence in two.
        /// They take no part in the columns of the page.
        /// </summary>
        private static void MoveSideLabels(List<ImportItem> items) {
            for (int index = 0; index + 1 < items.Count; index++) {
                ImportItem text = items[index];
                if (text.Kind != ImportItemKind.Paragraph || text.Lines.Count == 0 || text.Bounds is not ItemBounds bounds) continue;
                int end = index + 1;
                while (end < items.Count && end - index <= 3 && IsSideLabel(items[end])) items[end++].Bounds = null;
                if (end == index + 1) continue;
                int start = index;
                while (start > 0 && items[start - 1].Kind == ImportItemKind.Paragraph && items[start - 1].Lines.Count > 0 && ContinuesParagraph(items[start - 1], text)) text = items[--start];
                List<ImportItem> labels = items.GetRange(index + 1, end - index - 1);
                items.RemoveRange(index + 1, labels.Count);
                items.InsertRange(start, labels);
                index = end - 1;

                bool IsSideLabel(ImportItem item) => item.Kind is ImportItemKind.Paragraph or ImportItemKind.TextBlock or ImportItemKind.Heading && item.Lines.Count == 1 &&
                    item.Lines[0].Text.Trim() is { Length: <= 12 } value && (value == "!" || value.Length > 1 && value.All(char.IsUpper)) && item.Bounds is ItemBounds label &&
                    label.Right < bounds.Left + text.Lines[0].FontSize * 0.5D && label.Right > bounds.Left - text.Lines[0].FontSize * 4D &&
                    label.Bottom > bounds.Top && label.Top < bounds.Bottom + text.Lines[0].FontSize;
            }
        }

        private static bool ContinuesParagraph(ImportItem previous, ImportItem next) {
            if (next.Kind != ImportItemKind.Paragraph || next.Lines.Count == 0 || next.Bounds == null) return false;
            PdfCore.PdfLogicalTextBlock before = previous.Lines[previous.Lines.Count - 1], after = next.Lines[0];
            // The paragraphs of notes are read as they are. Two that follow each other can belong to different notes.
            if (before.Kind == PdfCore.PdfLogicalElementKind.Footnote || after.Kind == PdfCore.PdfLogicalElementKind.Footnote) return false;
            double size = before.FontSize;
            if (size <= 0D || Math.Abs(after.FontSize - size) > 0.5D) return false;
            double pitch = before.BaselineY - after.BaselineY;
            if (pitch <= size * 0.5D || pitch > size * 1.45D) return false;
            // The line has to be as long as the lines after it, or the paragraph ended with it.
            double right = next.Lines.Max(static line => line.XEnd);
            if (before.XEnd < right - size * 2D || before.XStart > right || after.XStart > before.XStart + size * 0.5D) return false;
            if (next.Lines.Count == 1 && after.XEnd > before.XEnd + size) return false;
            string text = before.Text.TrimEnd();
            if (text.Length == 0 || LeaderLinePattern.IsMatch(text)) return false;
            bool indented = previous.Lines.Count == 1 && before.XStart - after.XStart is double indent && indent >= size * 0.5D && indent <= size * 5D;
            if (ContinuesSentence(text, after.Text)) return true;
            // Some producers tag every line as a paragraph, so tags only separate lines that don't run on.
            bool separate = previous.Paragraph?.TaggedParagraph is int first && next.Paragraph?.TaggedParagraph is int second && first != second;
            return indented && !separate && !EndsSentence(text);
        }

        private static bool EndsSentence(string text) => text[text.Length - 1] is '.' or '!' or '?' or ':';

        /// <summary>Centres text that the page centres, in the column it stands in.</summary>
        private static void FindCenteredText(PdfCore.PdfLogicalPage page, List<ImportItem> items, List<ColumnRegion>? regions) {
            if (page.RotationDegrees != 0) return;
            (double pageWidth, _) = page.GetVisualPageSize();
            double origin = page.Geometry.EffectiveBox?.Left ?? 0D, unit = page.UserUnit.GetValueOrDefault(1D);
            double textLeft = items.Where(static item => item.Bounds != null && item.Lines.Count > 0).Select(static item => item.Bounds!.Value.Left).DefaultIfEmpty(0D).Min();
            var starts = new Dictionary<ImportItem, ColumnRegion>();
            if (regions != null) {
                foreach (ColumnRegion region in regions) {
                    if (region.First != null) starts[region.First] = region;
                }
            }
            ColumnRegion? current = null;
            foreach (ImportItem item in items) {
                if (starts.TryGetValue(item, out ColumnRegion? started)) current = started;
                if (item.Bounds is not ItemBounds bounds || item.Lines.Count == 0) continue;
                double left = textLeft, right = pageWidth - textLeft;
                if (current?.Columns.Count > 1) {
                    SourceColumn? column = current.Columns.FindLast(candidate => candidate.Left <= bounds.Left + 3D);
                    if (column == null) continue;
                    (left, right) = (column.Left, column.Right);
                }
                double center = (left + right) / 2D, tolerance = Math.Max(2D, (right - left) * 0.012D);
                item.IsCentered = bounds.Left - left >= 12D && right - bounds.Right >= 12D &&
                    item.Lines.All(line => Math.Abs(((line.XStart + line.XEnd) / 2D - origin) * unit - center) <= tolerance);
            }
        }

        /// <summary>
        /// Keeps paragraphs as close together as the source has them where that is closer than the space a Word paragraph
        /// has by default. Returns whether they are.
        /// </summary>
        private static bool ApplySourceSpacingAfter(WordParagraph paragraph, ImportItem item, ImportItem? next) {
            if (item.Bounds is not ItemBounds bounds || next?.Bounds is not ItemBounds below || below.Top < bounds.Top || below.Left >= bounds.Right || below.Right <= bounds.Left) return false;
            double gap = Math.Round(Math.Max(0D, below.Top - bounds.Bottom) * 2D) / 2D;
            if (gap >= 6D) return false;
            paragraph.SpacingAfter = OfficeLength.Points(gap);
            return true;
        }
    }
}
