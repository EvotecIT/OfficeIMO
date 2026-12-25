using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        /// <summary>Enumerates visible runs, including cached field results and hyperlink runs.</summary>
        public IEnumerable<WordParagraph> GetRuns() => GetRuns(WordContentControlExpansion.None);

        /// <summary>
        /// Enumerates visible runs as <see cref="GetRuns()"/> does. An inline content control that
        /// <paramref name="expansion"/> selects yields the runs it holds, nested controls included, instead of one object
        /// for the whole control; a picture control always yields one object.
        /// </summary>
        internal IEnumerable<WordParagraph> GetRuns(WordContentControlExpansion expansion) {
            OfficeXmlNode paragraph = ParagraphNode;
            if (paragraph.IsNone) yield break;

            var visibility = WordComplexFieldRunVisibility.ForParagraph(paragraph);
            IEnumerable<WordParagraph> runs = EnumerateVisibleRuns(paragraph, paragraph, default, visibility, expansion, depth: 0);
            // Callers can edit the story as they consume these wrappers. Finish reading the owned tree before yielding.
            if (paragraph.Tree != null) runs = runs.ToList();
            foreach (WordParagraph run in runs) yield return run;
        }

        // A form field keeps its control wrapper, but its displayed value can span runs
        // with different formatting. Keep the original paragraph for style inheritance.
        internal IEnumerable<WordParagraph> GetControlRuns() {
            OfficeXmlNode content = InlineControl.Child(W, "sdtContent");
            if (content.IsNone) return Array.Empty<WordParagraph>();
            // The outer enumerator yields a control only in visible content and expands any control
            // containing field markers itself. Replaying the paragraph prefix here would lose a
            // separator already processed before the control in the same paragraph.
            return EnumerateVisibleRuns(ParagraphNode, content, default, new WordComplexFieldRunVisibility(),
                WordContentControlExpansion.AllButPictures, depth: 0);
        }

        private IEnumerable<WordParagraph> EnumerateVisibleRuns(OfficeXmlNode paragraph, OfficeXmlNode container,
            OfficeXmlNode hyperlink, WordComplexFieldRunVisibility visibility, WordContentControlExpansion expansion, int depth) {
            if (depth >= MaximumVisibleTextDepth) throw new InvalidDataException("Word inline runs exceed the supported depth.");
            foreach (OfficeXmlNode element in container.SelectedChildren()) {
                if (element.NamespaceId != W) continue;

                OfficeXmlNode nested = default;
                OfficeXmlNode link = hyperlink;
                switch (element.LocalName) {
                    case "r":
                        if (!element.IsModelElement()) break;
                        OfficeXmlNode visible = visibility.GetVisibleRun(element, out var visibleSourceChildren);
                        if (!visible.IsNone) {
                            WordParagraph run = hyperlink.IsNone ? Wrap(_document, paragraph, element)
                                : WrapHyperlink(_document, paragraph, hyperlink, element);
                            if (visible != element) run.VisibleRunNode = visible;
                            run.VisibleRunSourceChildren = visibleSourceChildren;
                            yield return run;
                        }
                        break;
                    case "ins":
                    case "moveTo":
                    case "customXml":
                    case "smartTag":
                    case "bdo":
                    case "dir":
                        nested = element;
                        break;
                    case "hyperlink":
                        nested = element;
                        link = element;
                        break;
                    case "fldSimple":
                        if (visibility.IsVisible) nested = element;
                        else visibility.ObserveDescendantRuns(element);
                        break;
                    case "sdt":
                        OfficeXmlNode content = element.Child(W, "sdtContent");
                        if (element.ContentDescendants(W, "fldChar").Count > 0 ||
                            (element.IsModelElement() && WordContentControlExpansions.Expands(expansion, element))) {
                            nested = content;
                        } else if (visibility.IsVisible && element.IsModelElement()) {
                            WordParagraph control = WrapContentControl(_document, paragraph, element);
                            control.SetInlineHyperlink(hyperlink);
                            yield return control;
                        }
                        break;
                }
                if (!nested.IsNone) {
                    foreach (WordParagraph run in EnumerateVisibleRuns(paragraph, nested, link, visibility, expansion, depth + 1))
                        yield return run;
                }
            }
        }
    }
}
