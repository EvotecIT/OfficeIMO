using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word {
    // Contains private helper methods for WordParagraph.
    public partial class WordParagraph {
        /// <summary>
        /// Checks which document story owns the paragraph.
        /// This is required for image processing because each story owns its own image relationships
        /// as the location of the image matters to be able to display it properly.
        /// </summary>
        internal OfficeXmlNode StoryLocationNode() {
            for (OfficeXmlNode parent = ParagraphNode.Parent; !parent.IsNone; parent = parent.Parent) {
                if (parent.NamespaceId == W && parent.LocalName is "hdr" or "ftr" or "document" or "footnotes" or "endnotes" or "comments") {
                    return parent;
                }
            }

            throw new InvalidOperationException("Unable to determine the paragraph's document story.");
        }

        /// <summary>The paragraph element held by the SDK package, opening it for a paragraph read without it.</summary>
        internal OfficeXmlNode SdkParagraphNode => OfficeXmlNode.FromSdk(SdkParagraphElement);

        /// <summary>
        /// Returns the paragraph's run, creating one on its current tree when needed.
        /// </summary>
        internal OfficeXmlNode VerifyRunNode() {
            if (OwnedModel != null) {
                EnsureInlineRun();
                return InlineRunNode;
            }
            return SdkVerifyRunNode();
        }

        private OfficeXmlNode SdkVerifyRunNode() {
            OfficeXmlNode run = SdkInlineRunNode;
            if (!run.IsNone) return run;
            run = SdkParagraphNode.CreateElement(W, "r");
            SdkRunElement = run.SdkElement;
            return SdkParagraphNode.Append(run);
        }

        /// <summary>The run properties of a hyperlink's run, creating the run and its first child when needed.</summary>
        private static OfficeXmlNode VerifyHyperlinkRunPropertiesNode(OfficeXmlNode hyperlink, OfficeXmlNode run) {
            if (run.IsNone) run = hyperlink.Append(hyperlink.CreateElement(W, "r"));
            return run.GetOrPrependChild(W, "rPr");
        }

        /// <summary>
        /// Returns the run properties, creating the run and its first child when needed.
        /// </summary>
        internal OfficeXmlNode VerifyRunPropertiesNode() {
            if (SdkInlineRunControlElement != null) {
                OfficeXmlNode control = InlineControl;
                OfficeXmlNode content = control.ModelChild("sdtContent");
                if (content.IsNone) content = control.Append(control.CreateElement(W, "sdtContent"));
                OfficeXmlNode run = content.DescendantElements(excludeUnknownContent: true).FirstOrDefault(node => node.Is(W, "r"));
                if (run.IsNone) run = content.Append(content.CreateElement(W, "r"));
                return run.GetOrPrependChild(W, "rPr");
            }
            return SdkVerifyRunNode().GetOrPrependChild(W, "rPr");
        }

        private WordParagraph ConvertToTextWithBreaks(string text) {
            if (text.IndexOf('\n') < 0) {
                return AppendTextRun(text);
            }

            string[] lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            WordParagraph wordParagraph = this;
            for (int i = 0; i < lines.Length; i++) {
                if (i > 0) {
                    wordParagraph = AddBreak();
                }
                if (lines[i].Length > 0) {
                    wordParagraph = AppendTextRun(lines[i]);
                }
            }
            return wordParagraph;
        }

        /// <summary>Fills a new run with the text, then appends it to the paragraph held by the SDK package.</summary>
        private WordParagraph AppendTextRun(string text) {
            OfficeXmlNode paragraph = SdkParagraphNode;
            OfficeXmlNode run = paragraph.CreateElement(W, "r");
            WordParagraph textParagraph = SdkWrap(this._document, paragraph.SdkElement!, run.SdkElement!, Parent);
            textParagraph.Text = text;
            paragraph.Append(textParagraph.SdkInlineRunNode);
            return textParagraph;
        }
    }
}
