using AngleSharp.Dom;
using OfficeIMO.Html;
using System.Runtime.CompilerServices;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        // Word's run size when no style or default sets one: 10 points, in half-points.
        private const int DefaultRunHalfPoints = 20;

        private sealed class KerningBaseline {
            internal KerningBaseline(bool used, bool kerned) {
                Used = used;
                Kerned = kerned;
            }

            /// <summary>Whether the styles set kerning; when they do not, only a run's own properties can kern it.</summary>
            internal bool Used { get; }

            /// <summary>Whether the document's Normal text is kerned.</summary>
            internal bool Kerned { get; }

            /// <summary>Whether a kerned run was written over unkerned Normal text, which the body must then stop kerning.</summary>
            internal bool KernedRunWritten { get; set; }
        }

        // One baseline per conversion, so an edited document is read afresh next time.
        private static readonly ConditionalWeakTable<IDocument, KerningBaseline> KerningBaselines = new();

        /// <summary>Whether the document turns on automatic hyphenation.</summary>
        private static bool DocumentHyphenates(WordDocument document) =>
            document.SettingsNode().WChild("autoHyphenation").IsOn();

        /// <summary>
        /// The document-wide hyphenation rule. Browsers hyphenate only text whose language they know,
        /// which the document language on the html element gives them.
        /// </summary>
        private static string GetDocumentTypographyCss(WordDocument document, WordHtmlExportOptions options) =>
            options.DocumentOutput.Shell == OfficeHtmlShell.Document && DocumentHyphenates(document)
                ? "body{" + AutoHyphensCss + "}"
                : string.Empty;

        private const string AutoHyphensCss = "-webkit-hyphens:auto;hyphens:auto";
        private const string ManualHyphensCss = "-webkit-hyphens:manual;hyphens:manual";

        /// <summary>Whether a paragraph keeps manual hyphenation in a document that hyphenates automatically.</summary>
        private static bool KeepsManualHyphens(WordParagraph paragraph) =>
            DocumentHyphenates(paragraph._document) && SuppressesHyphenation(paragraph);

        /// <summary>Keeps a list item, definition or caption out of the document's automatic hyphenation when its paragraph suppresses it.</summary>
        private static void ApplyManualHyphens(IDocument htmlDoc, IElement element, WordParagraph paragraph) {
            if (!KeepsManualHyphens(paragraph)) return;
            string? style = element.GetAttribute("style");
            SetOutputAttribute(htmlDoc, element, "style", string.IsNullOrEmpty(style) ? ManualHyphensCss : style!.TrimEnd(';') + ";" + ManualHyphensCss, "Paragraph:hyphenation");
        }

        /// <summary>
        /// Browsers kern by default and Word does not unless asked. Once a kerned run stands out against
        /// unkerned Normal text, the body stops kerning so the difference shows; otherwise kerning is left
        /// to the browser. A fragment has no body of its own to carry this.
        /// </summary>
        private static void ApplyBodyKerning(IDocument htmlDoc, IElement body, WordHtmlExportOptions options) {
            if (options.DocumentOutput.Shell == OfficeHtmlShell.Fragment ||
                !KerningBaselines.TryGetValue(htmlDoc, out KerningBaseline? baseline) || !baseline.KernedRunWritten) {
                return;
            }
            string? style = body.GetAttribute("style");
            SetOutputAttribute(htmlDoc, body, "style", string.IsNullOrEmpty(style) ? "font-kerning:none" : style + ";font-kerning:none", "DocumentMetadata:kerning");
        }

        /// <summary>Whether a paragraph opts out of the document's automatic hyphenation.</summary>
        private static bool SuppressesHyphenation(WordParagraph paragraph) {
            foreach (OfficeXmlNode properties in WordRunFormatting.EnumerateEffectiveParagraphPropertySources(paragraph)) {
                OfficeXmlNode suppress = properties.WChild("suppressAutoHyphens");
                if (suppress.Exists) return suppress.IsOn();
            }
            return false;
        }

        /// <summary>
        /// The kerning a run needs when it differs from the body's: Word kerns a run whose size reaches its
        /// kerning threshold. Null when the run matches the body or the document sets no kerning.
        /// </summary>
        private static string? GetRunKerningCss(IDocument htmlDoc, WordParagraph run, bool writingText) {
            KerningBaseline baseline = KerningBaselines.GetValue(htmlDoc, _ => ReadKerningBaseline(run._document));
            if (!baseline.Used && !run.RunPropertiesNode().WChild("kern").Exists) return null;
            bool kerned = IsKerned(WordRunFormatting.EnumerateEffectiveRunPropertySources(run));
            if (kerned == baseline.Kerned) return null;
            if (writingText && kerned) baseline.KernedRunWritten = true;
            return kerned ? "font-kerning:normal" : "font-kerning:none";
        }

        private static KerningBaseline ReadKerningBaseline(WordDocument document) {
            OfficeXmlNode styles = WordRunFormatting.GetStylesRoot(document);
            // A story's runs (body, headers, notes) can kern only through the styles or their own properties.
            if (!styles.DescendantElements().Any(element => element.IsW("kern"))) return new KerningBaseline(false, false);
            var sources = new List<OfficeXmlNode>();
            foreach (OfficeXmlNode style in WordRunFormatting.GetStyleChain(styles, document.ResolveBuiltInStyleId("Normal"), "paragraph")) {
                OfficeXmlNode properties = style.WChild("rPr");
                if (properties.Exists) sources.Add(properties);
            }
            OfficeXmlNode defaults = styles.WChild("docDefaults").WChild("rPrDefault").WChild("rPr");
            if (defaults.Exists) sources.Add(defaults);
            return new KerningBaseline(true, IsKerned(sources));
        }

        private static bool IsKerned(IEnumerable<OfficeXmlNode> sources) {
            int? threshold = null;
            int? size = null;
            foreach (OfficeXmlNode properties in sources) {
                threshold ??= properties.WChild("kern").WInt32("val");
                size ??= properties.WChild("sz").WInt32("val");
                if (threshold != null && size != null) break;
            }
            return threshold is int minimum && minimum > 0 && (size ?? DefaultRunHalfPoints) >= minimum;
        }
    }
}
