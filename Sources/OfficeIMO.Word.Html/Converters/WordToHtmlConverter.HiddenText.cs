using AngleSharp.Dom;
using System.Runtime.CompilerServices;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        private sealed class HiddenTextState {
            internal HiddenTextState(bool stylesHideText) => StylesHideText = stylesHideText;

            /// <summary>Whether any style hides text; when none does, a run's own properties decide.</summary>
            internal bool StylesHideText { get; }

            internal bool Reported { get; set; }
        }

        // One state per conversion, so an edited document is read afresh next time.
        private static readonly ConditionalWeakTable<IDocument, HiddenTextState> HiddenTextStates = new();

        private static HiddenTextState GetHiddenTextState(IDocument htmlDoc, WordDocument document) =>
            HiddenTextStates.GetValue(htmlDoc, _ => new HiddenTextState(
                WordRunFormatting.GetStylesRoot(document).DescendantElements().Any(element => element.IsW("vanish"))));

        private static bool StylesHideText(IDocument htmlDoc, WordDocument document) =>
            GetHiddenTextState(htmlDoc, document).StylesHideText;

        /// <summary>
        /// Whether Word hides a run (<c>w:vanish</c>, directly or from its styles). Word does not print
        /// hidden text and shows it only while formatting marks are on, so it is often a drafting note or a
        /// template answer the reader is not meant to see.
        /// </summary>
        private static bool IsHiddenRun(IDocument htmlDoc, WordParagraph run) {
            if (run.SdtRunNode().Exists && !run.IsPictureControl) {
                bool hasRuns = false;
                foreach (WordParagraph part in run.GetControlRuns()) {
                    hasRuns = true;
                    if (!IsHiddenRun(htmlDoc, part)) return false;
                }
                if (hasRuns) return true;
            }
            OfficeXmlNode direct = WordRunFormatting.GetDirectRunProperties(run).WChild("vanish");
            if (direct.Exists) return direct.IsOn();
            // Hiding is a toggle: the character, paragraph and table style levels combine, as in Word.
            return GetHiddenTextState(htmlDoc, run._document).StylesHideText && run.EffectiveFormatting.Hidden;
        }

        /// <summary>
        /// Whether a whole paragraph is hidden: its mark is hidden and nothing in it shows. A paragraph whose
        /// mark shows keeps its line even when all its text is hidden, as Word draws it.
        /// </summary>
        private static bool IsHiddenParagraph(IDocument htmlDoc, WordParagraph paragraph, WordHtmlExportOptions options) {
            if (!IsHiddenParagraphMark(htmlDoc, paragraph)) return false;
            // Runs leave out Office Math, so an equation is checked on the paragraph itself.
            if (paragraph._document.EquationOccurrences(paragraph.Node()).Any(item => !IsHiddenEquation(item))) return false;
            var expansion = options.ContentControlPolicy == WordContentControlExportPolicy.VisibleContent
                ? WordContentControlExpansion.AllButPictures : WordContentControlExpansion.None;
            foreach (WordParagraph run in paragraph.GetRuns(expansion)) {
                if (options.IncludeComments && run.RunNode().WChild("commentReference").Exists) return false;
                bool hasContent = (options.ContentControlPolicy == WordContentControlExportPolicy.FormControls &&
                    run.IsStructuredDocumentTag && !run.IsRepeatingSection) || !string.IsNullOrEmpty(run.Text) || run.IsImage || run.IsChart || HasGraphicContent(run) || run.IsCheckBox ||
                    run.IsDropDownList || run.IsComboBox || run.IsDatePicker || run.Footnote != null || run.Endnote != null;
                if (hasContent && !IsHiddenRun(htmlDoc, run)) return false;
            }
            return true;
        }

        // A navigation label, title or comment is plain text, but still follows the visible runs.
        private static string VisibleText(IDocument htmlDoc, IEnumerable<WordParagraph> runs, WordHtmlExportOptions options) {
            var text = new System.Text.StringBuilder();
            foreach (WordParagraph run in VisibleRuns(htmlDoc, runs, options)) {
                text.Append(VisibleRunText(htmlDoc, run, options));
            }
            return text.ToString();
        }

        private static IEnumerable<WordParagraph> ExpandedStoryRuns(IEnumerable<WordParagraph> paragraphs) =>
            paragraphs.Distinct(ParagraphElementComparer.Instance)
                .SelectMany(p => p.GetRuns(WordContentControlExpansion.AllButPictures));

        private static IEnumerable<WordParagraph> VisibleRuns(IDocument htmlDoc, IEnumerable<WordParagraph> runs, WordHtmlExportOptions options) {
            foreach (WordParagraph run in runs) {
                if (IsHiddenRun(htmlDoc, run)) ReportHiddenTextOmitted(htmlDoc, run._document, options);
                else yield return run;
            }
        }

        private static string VisibleRunText(IDocument htmlDoc, WordParagraph run, WordHtmlExportOptions options) {
            OfficeXmlNode ruby = run.RunNode().ModelChild("ruby");
            if (ruby.IsNone) return run.Text;
            // Plain text uses the base reading, without the pronunciation annotation.
            return string.Concat(VisibleRubyRuns(htmlDoc, run, ruby.ModelChild("rubyBase"), options).Select(WordParagraph.ReadVisibleText));
        }

        private static bool IsHiddenEquation(WordEquationOccurrence occurrence) {
            OfficeXmlNode math = occurrence.Equation.MathNode;
            bool hidden = false;
            foreach (OfficeXmlNode run in math.Exists ? math.Descendants(WordXml.M, "r") : Enumerable.Empty<OfficeXmlNode>()) {
                if (run.WChild("rPr").WChild("vanish").OnOff() != true) return false;
                hidden = true;
            }
            return hidden;
        }

        private static IReadOnlyList<WordEquationOccurrence> VisibleEquations(IDocument htmlDoc, WordParagraph paragraph, WordHtmlExportOptions options) {
            IReadOnlyList<WordEquationOccurrence> equations = paragraph._document.EquationOccurrences(paragraph.Node());
            if (!equations.Any(IsHiddenEquation)) return equations;
            ReportHiddenTextOmitted(htmlDoc, paragraph._document, options);
            return equations.Where(item => !IsHiddenEquation(item)).ToList();
        }

        private static bool IsHiddenParagraphMark(IDocument htmlDoc, WordParagraph paragraph) {
            OfficeXmlNode direct = paragraph.Node().WChild("pPr").WChild("rPr").WChild("vanish");
            if (direct.Exists) return direct.IsOn();
            if (!GetHiddenTextState(htmlDoc, paragraph._document).StylesHideText) return false;
            OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(paragraph._document);
            foreach (OfficeXmlNode style in WordRunFormatting.GetStyleChain(styles, paragraph.StyleId, "paragraph")) {
                OfficeXmlNode vanish = style.WChild("rPr").WChild("vanish");
                if (vanish.Exists) return vanish.IsOn();
            }
            OfficeXmlNode defaults = styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr").WChild("vanish");
            return defaults.Exists && defaults.IsOn();
        }

        private static void ReportHiddenTextOmitted(IDocument htmlDoc, WordDocument document, WordHtmlExportOptions options) {
            HiddenTextState state = GetHiddenTextState(htmlDoc, document);
            if (state.Reported) return;
            state.Reported = true;
            AddExportDiagnostic(options, "word-hidden-text-omitted",
                "Hidden Word text was left out of the HTML, as Word leaves it out of print.",
                OfficeConversionLossKind.Omission);
        }
    }
}
