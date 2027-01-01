using System.Globalization;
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
        /// Adds the font that sizes a line of pictures to every such line that a line break ends, because the break's own
        /// descent does not count there. The font is that of the picture's run since Word 2013, that of the break before.
        /// </summary>
        private static List<PdfCore.PdfTextRun> AddNativePictureLineMarks(List<PdfCore.PdfTextRun> runs, WordParagraph paragraph, IReadOnlyList<WordParagraph> source,
            IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages, NativeTableStyleDefaults table, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            if (!runs.Any(run => run.InlineElement is PdfCore.PdfInlineImage) ||
                ResolveNativeParagraphLineSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table).GridPitch is > NativeUnspacedLineGridPitch) return runs;
            bool modern = UsesModernNativeWordLayout(paragraph._document);
            var marked = new List<PdfCore.PdfTextRun>(runs.Count + 1);
            var pictureRuns = new Lazy<Dictionary<PdfCore.ImageBlock, WordParagraph>>(() => FindNativePictureRuns(source, inlineImages));
            PdfCore.PdfInlineImage? endingPicture = null;
            foreach (PdfCore.PdfTextRun run in runs) {
                if (endingPicture != null && run.InlineElement == null && run.Text.StartsWith("\n", StringComparison.Ordinal)) {
                    PdfCore.PdfTextRun mark = modern ? CreateNativePictureLineStrut(paragraph,
                        pictureRuns.Value.TryGetValue(endingPicture.Block, out WordParagraph? own) ? new[] { own } : source, table, nativeDefaults, nativeFontMap) : run.WithText(string.Empty);
                    mark.IsLineBoxStrut = true;
                    mark.ContributesLineBoxDescent = false;
                    marked.Add(mark);
                }
                endingPicture = run.InlineElement is PdfCore.PdfInlineImage { EquationText: null, EquationSource: null } picture ? picture : null;
                marked.Add(run);
            }
            return marked;
        }

        /// <summary>Finds the run that each prepared picture stands in.</summary>
        private static Dictionary<PdfCore.ImageBlock, WordParagraph> FindNativePictureRuns(IReadOnlyList<WordParagraph> source,
            IReadOnlyDictionary<OfficeXmlNode, PdfCore.PdfTextRun>? inlineImages) {
            var runs = new Dictionary<PdfCore.ImageBlock, WordParagraph>();
            if (inlineImages == null) return runs;
            foreach (WordParagraph run in source)
                foreach (WordImage image in run.EnumerateImages())
                    if (inlineImages.TryGetValue(image.OccurrenceNode(), out PdfCore.PdfTextRun? inline) && inline.InlineElement is PdfCore.PdfInlineImage picture)
                        runs[picture.Block] = run;
            return runs;
        }

        /// <summary>
        /// Whether no font sizes a line of pictures. On a line grid it takes the rows the pictures need, and under a minimum height
        /// the pictures or that minimum. The room of a line with spacing below single belongs to its pictures.
        /// </summary>
        private static bool PictureLineLeavesOutNativeMark(WordParagraph paragraph, NativeTableStyleDefaults table, NativeDocumentDefaults nativeDefaults) =>
            ResolveNativeParagraphLineSpacing(paragraph, GetNativeParagraphStyleDefaults(paragraph), nativeDefaults, table) is
                { GridPitch: > NativeUnspacedLineGridPitch } or { Rule: "atLeast" } or { Rule: null or "auto", Value: < 240D };

        /// <summary>
        /// The font that sizes a line on which wrapping leaves a paragraph's last picture alone: that of the picture's run
        /// since Word 2013, that of the paragraph mark before.
        /// </summary>
        private static PdfCore.PdfTextRun CreateNativePictureLineStrut(WordParagraph paragraph, IEnumerable<WordParagraph> runs,
            NativeTableStyleDefaults table, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            WordParagraph? picture = !UsesModernNativeWordLayout(paragraph._document) ? null
                : runs.LastOrDefault(run => !IsNativeHiddenTextRun(run, paragraph) && run.EnumerateImages().Any());
            if (picture == null) return CreateNativeParagraphMarkStrut(paragraph, table, nativeDefaults, nativeFontMap);
            PdfCore.PdfTextRun strut = CreateNativeCellTextRun(string.Empty, picture, table, nativeDefaults, nativeFontMap);
            strut.IsLineBoxStrut = true;
            return strut;
        }

        private static PdfCore.PdfTextRun CreateNativeParagraphMarkStrut(WordParagraph paragraph,
            NativeTableStyleDefaults tableStyleDefaults, NativeDocumentDefaults nativeDefaults, NativeFontMap? nativeFontMap) {
            // Resolve a detached view of the mark through the ordinary typography
            // owner. The first text run may be empty, hidden or differently styled;
            // it cannot supply the paragraph mark's font, size or emphasis.
            WordParagraph markView = paragraph.ParagraphMarkRunView();
            // The mark of a right-to-left paragraph has the complex-script size, but the complex-script font only when it is right-to-left itself.
            OfficeXmlNode markProperties = GetNativeRunProperties(markView);
            if (!markProperties.WChild("rtl").Exists && !markProperties.WChild("cs").Exists && IsNativeBiDiParagraph(paragraph)) {
                OfficeXmlNode size = markProperties.WChild("sz").Exists ? markProperties.WChild("sz") : markProperties.Append(markProperties.CreateElement(WordXml.W, "sz"));
                size.SetAttribute(WordXml.W, "val", Math.Round(2D * ResolveNativeParagraphMarkFontSize(paragraph, nativeDefaults,
                    GetNativeParagraphStyleDefaults(paragraph, tableStyleDefaults.RunStyle), tableStyleDefaults.RunStyle)).ToString(CultureInfo.InvariantCulture));
            }
            PdfCore.PdfTextRun strut = CreateNativeCellTextRun(string.Empty, markView,
                tableStyleDefaults, nativeDefaults, nativeFontMap);
            strut.IsLineBoxStrut = true;
            return ApplyNativeReviewMarkup(strut, paragraph.ParagraphNode);
        }
    }
}
