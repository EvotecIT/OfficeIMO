using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        // Trailing spaces and tabs do not produce a metric-bearing wrapped
        // segment. Authored line breaks do, and must retain their own lines.
        private static bool IsNativeTrailingSpacingOnly(string text) =>
            text.All(character => character == ' ' || character == '\t');

        private static bool EndsWithNativeLineBreak(string text) =>
            text.TrimEnd(' ', '\t').EndsWith("\n", StringComparison.Ordinal);

        private static bool NeedsNativeParagraphMarkStrut(System.Collections.Generic.IEnumerable<PdfCore.PdfTextRun> runs, bool preserveEmptyLine) {
            PdfCore.PdfTextRun? finalContent = runs.LastOrDefault(run =>
                run.InlineElement != null || !IsNativeTrailingSpacingOnly(run.Text));
            return finalContent == null ? preserveEmptyLine :
                finalContent.InlineElement == null && EndsWithNativeLineBreak(finalContent.Text);
        }

        /// <summary>
        /// Whether the paragraph's last visible content is a picture. Text before it can wrap onto its own line and
        /// leave the picture alone with the paragraph mark.
        /// </summary>
        private static bool EndsWithNativePicture(System.Collections.Generic.IEnumerable<PdfCore.PdfTextRun> runs) =>
            runs.LastOrDefault(run => run.InlineElement != null || !run.IsLineBoxStrut && !string.IsNullOrWhiteSpace(run.Text))?
                .InlineElement is PdfCore.PdfInlineImage { EquationText: null, EquationSource: null };

        /// <summary>
        /// Adds the metrics of the paragraph mark to every line of pictures that a line break ends. Word spaces such a line
        /// like the last one of a paragraph: the break's own font does not count.
        /// </summary>
        private static List<PdfCore.PdfTextRun> AddNativePictureLineMarks(List<PdfCore.PdfTextRun> runs, WordParagraph paragraph,
            NativeTableStyleDefaults table, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            if (!runs.Any(run => run.InlineElement is PdfCore.PdfInlineImage) || PictureLineLeavesOutNativeMark(paragraph, table, nativeDefaults)) return runs;
            var marked = new List<PdfCore.PdfTextRun>(runs.Count + 1);
            bool endsWithPicture = false;
            foreach (PdfCore.PdfTextRun run in runs) {
                if (endsWithPicture && run.InlineElement == null && run.Text.StartsWith("\n", StringComparison.Ordinal)) {
                    PdfCore.PdfTextRun mark = CreateNativeParagraphMarkStrut(paragraph, table, nativeDefaults, nativeFontMap);
                    mark.ContributesLineBoxDescent = false;
                    marked.Add(mark);
                }
                endsWithPicture = run.InlineElement is PdfCore.PdfInlineImage { EquationText: null, EquationSource: null };
                marked.Add(run);
            }
            return marked;
        }

        /// <summary>A line of pictures on a line grid takes the rows the pictures need, whatever the size of the paragraph mark.</summary>
        private static bool PictureLineLeavesOutNativeMark(WordParagraph paragraph, NativeTableStyleDefaults table, NativeDocumentDefaults nativeDefaults) =>
            ResolveNativeParagraphLineSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table).GridPitch is > NativeUnspacedLineGridPitch;

        private static PdfCore.PdfTextRun CreateNativeParagraphMarkStrut(WordParagraph paragraph,
            NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            // Resolve a detached view of the mark through the ordinary typography
            // owner. The first text run may be empty, hidden or differently styled;
            // it cannot supply the paragraph mark's font, size or emphasis.
            WordParagraph markView = paragraph.ParagraphMarkRunView();
            // The mark of a right-to-left paragraph is complex-script text, so an empty line takes that size.
            OfficeXmlNode markProperties = GetNativeRunProperties(markView);
            if (!markProperties.WChild("rtl").Exists && !markProperties.WChild("cs").Exists && IsNativeBiDiParagraph(paragraph))
                markProperties.Append(markProperties.CreateElement(WordXml.W, "rtl"));
            PdfCore.PdfTextRun strut = CreateNativeCellTextRun(string.Empty, markView,
                tableStyleDefaults, nativeDefaults, nativeFontMap);
            strut.IsLineBoxStrut = true;
            return ApplyNativeReviewMarkup(strut, paragraph.ParagraphNode);
        }
    }
}
