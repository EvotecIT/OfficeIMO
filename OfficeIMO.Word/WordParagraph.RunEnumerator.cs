using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Wordprocessing;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    public partial class WordParagraph {
        private IReadOnlyList<OfficeXmlNode>? _visibleInlineChildren;

        /// <summary>Enumerates visible runs, including cached field results and hyperlink runs.</summary>
        public IEnumerable<WordParagraph> GetRuns() {
            OfficeXmlNode paragraph = ParagraphNode;
            if (paragraph.IsNone) yield break;

            var visibility = WordComplexFieldRunVisibility.ForParagraph(paragraph);
            IEnumerable<WordParagraph> runs = EnumerateVisibleRuns(paragraph, paragraph, default, visibility, depth: 0);
            // Callers can edit the story as they consume these wrappers. Finish reading the owned tree before yielding.
            if (paragraph.Tree != null) runs = runs.ToList();
            foreach (WordParagraph run in runs) yield return run;
        }

        private IEnumerable<WordParagraph> EnumerateVisibleRuns(OfficeXmlNode paragraph, OfficeXmlNode container,
            OfficeXmlNode hyperlink, WordComplexFieldRunVisibility visibility, int depth) {
            if (depth >= MaximumVisibleTextDepth) throw new InvalidDataException("Word inline runs exceed the supported depth.");
            foreach (OfficeXmlNode element in container.SelectedChildren()) {
                if (element.NamespaceId != W) continue;

                OfficeXmlNode nested = default;
                OfficeXmlNode link = hyperlink;
                switch (element.LocalName) {
                    case "r":
                        if (element.IsSdk && element.SdkElement is not Run) break;
                        OfficeXmlNode visible = visibility.GetVisibleRun(element, out var visibleSourceChildren);
                        if (!visible.IsNone) {
                            WordParagraph run = hyperlink.IsNone ? Wrap(_document, paragraph, element)
                                : WrapHyperlink(_document, paragraph, hyperlink, element);
                            if (paragraph.Tree == null) {
                                run._visibleRun = visible == element ? null : visible.SdkElement as Run;
                                run._visibleRunSourceChildren = visibleSourceChildren?.Select(node => (OpenXmlElement)node.SdkElement!).ToArray();
                            } else if (visible != element) {
                                run._ownedVisibleRun = visible;
                            }
                            run._visibleInlineChildren = visibleSourceChildren;
                            yield return run;
                        }
                        break;
                    case "customXml":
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
                        if (element.ContentDescendants(W, "fldChar").Count > 0) {
                            nested = content;
                        } else if (visibility.IsVisible) {
                            if (paragraph.Tree is { } tree) {
                                WordParagraph control = CreateOwnedContentControl(_document, tree, paragraph.Node, element.Node);
                                control._ownedHyperlink = hyperlink;
                                yield return control;
                            } else if (element.SdkElement is SdtRun control) {
                                yield return new WordParagraph(_document, (Paragraph)paragraph.SdkElement!, control) {
                                    _hyperlink = hyperlink.SdkElement as Hyperlink
                                };
                            }
                        }
                        break;
                }
                if (!nested.IsNone) {
                    foreach (WordParagraph run in EnumerateVisibleRuns(paragraph, nested, link, visibility, depth + 1))
                        yield return run;
                }
            }
        }
    }
}
