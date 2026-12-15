using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class HtmlToWordConverter {
        /// <summary>
        /// A browser draws a block holding only a line break as one empty line, the same as a blank Word
        /// paragraph. Editors and the Word to HTML export write blank lines this way, so that break is
        /// the paragraph itself, not a second line inside it.
        /// </summary>
        private static bool IsBlankBlockPlaceholder(IElement lineBreak) {
            IElement? parent = lineBreak.ParentElement;
            if (parent == null || parent.LocalName is not ("p" or "div" or "blockquote" or "li" or "td" or "th" or "h1" or "h2" or "h3" or "h4" or "h5" or "h6")) {
                return false;
            }

            foreach (INode sibling in parent.ChildNodes) {
                if (ReferenceEquals(sibling, lineBreak)) {
                    continue;
                }
                if (sibling.NodeType == NodeType.Comment) {
                    continue;
                }
                if (sibling.NodeType == NodeType.Text && string.IsNullOrWhiteSpace(sibling.TextContent)) {
                    continue;
                }
                return false;
            }
            return true;
        }

        /// <summary>
        /// Whether a paragraph has nothing drawn yet, so a blank block can be the paragraph itself. A paragraph that
        /// already holds text from an enclosing block keeps the break as its separator.
        /// </summary>
        private static bool IsBlankParagraph(WordParagraph paragraph) {
            foreach (OfficeXmlNode child in paragraph.ParagraphNode.Children().ToList()) {
                if (child.IsW("pPr") || child.IsW("bookmarkStart") || child.IsW("bookmarkEnd")) {
                    continue;
                }
                if (child.IsW("r") && child.Children().ToList().All(property => property.IsW("rPr"))) {
                    continue;
                }
                return false;
            }
            return true;
        }
    }
}
