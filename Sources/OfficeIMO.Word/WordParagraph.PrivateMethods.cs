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

        /// <summary>
        /// Returns the paragraph's run, creating one on its current tree when needed.
        /// </summary>
        internal OfficeXmlNode VerifyRunNode() {
            EnsureInlineRun();
            return InlineRunNode;
        }

        /// <summary>The run properties of a hyperlink's run, creating the run and its first child when needed.</summary>
        private static OfficeXmlNode VerifyHyperlinkRunPropertiesNode(OfficeXmlNode hyperlink, OfficeXmlNode run) {
            if (run.IsNone) run = hyperlink.Append(hyperlink.CreateElement(W, "r"));
            return WordXmlNodes.EditRunProperties(run);
        }

        /// <summary>
        /// Returns the run properties, creating the run and its first child when needed.
        /// </summary>
        internal OfficeXmlNode VerifyRunPropertiesNode() {
            if (!InlineControl.IsNone) {
                OfficeXmlNode control = InlineControl;
                OfficeXmlNode content = control.ModelChild("sdtContent");
                if (content.IsNone) content = control.Append(control.CreateElement(W, "sdtContent"));
                OfficeXmlNode run = content.DescendantElements(excludeUnknownContent: true).FirstOrDefault(node => node.Is(W, "r"));
                if (run.IsNone) run = content.Append(content.CreateElement(W, "r"));
                return WordXmlNodes.EditRunProperties(run);
            }
            return WordXmlNodes.EditRunProperties(VerifyRunNode());
        }

    }
}
