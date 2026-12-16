using OfficeIMO.OpenXml.Internal;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// Word ignores a paragraph's spacing before (or after) when the paragraph has contextual spacing
        /// (<c>w:contextualSpacing</c>, directly, from its style or from the document defaults) and the
        /// paragraph directly before (or after) it has the same paragraph style.
        /// </summary>
        private static bool SuppressesContextualSpacing(WordParagraph paragraph, bool before) {
            OfficeXmlNode node = paragraph.Node();
            WordStyleCatalog catalog = WordStyleCatalog.For(paragraph._document);
            if (!UsesContextualSpacing(node, catalog)) return false;

            OfficeXmlNode neighbour = AdjacentBlock(node, before);
            return neighbour.IsW("p") && neighbour.IsModelElement() &&
                string.Equals(ParagraphStyleId(neighbour, catalog), ParagraphStyleId(node, catalog), StringComparison.Ordinal);
        }

        /// <summary>
        /// The block Word lays out directly before (or after) <paramref name="node"/>. Block content controls, custom
        /// XML elements and compatibility branches don't change the layout, so they are looked through: the first
        /// paragraph in a control is next to the block before the control, and a paragraph before a control is next
        /// to its first block. Of a compatibility branch, only the one Word shows counts. A table cell's edge is not
        /// looked past.
        /// </summary>
        private static OfficeXmlNode AdjacentBlock(OfficeXmlNode node, bool before) {
            OfficeXmlNode current = node;
            OfficeXmlNode candidate = Sibling(node, before);
            while (true) {
                if (candidate.IsNone) {
                    // Past the end of a control's content: carry on beside the control.
                    OfficeXmlNode container = TransparentContainer(current.Parent);
                    if (container.IsNone) return OfficeXmlNode.None;
                    current = container;
                    candidate = Sibling(container, before);
                    continue;
                }

                current = candidate;
                OfficeXmlNode content = TransparentContent(candidate);
                if (content.IsNone) {
                    if (IsBlockLevel(candidate)) return candidate;
                    candidate = Sibling(candidate, before);
                    continue;
                }

                // Into the control: its first block going forwards, its last going back. An empty one is passed over.
                OfficeXmlNode edge = before ? content.LastChild : content.FirstChild;
                candidate = edge.IsNone ? Sibling(candidate, before) : edge;
            }
        }

        private static OfficeXmlNode Sibling(OfficeXmlNode node, bool before) {
            if (before) return node.PreviousSibling;
            return node.NextSibling;
        }

        /// <summary>
        /// What a block content control or custom XML element holds, or the branch of a compatibility element that Word
        /// shows; none for any other element.
        /// </summary>
        private static OfficeXmlNode TransparentContent(OfficeXmlNode element) {
            if (!element.IsModelElement()) return OfficeXmlNode.None;
            if (element.IsW("sdt")) return element.WChild("sdtContent");
            if (element.IsW("customXml")) return element;
            if (element.Is(WordXml.Mc, "AlternateContent")) return WordAlternateContentResolver.SelectBranch(element);
            return OfficeXmlNode.None;
        }

        /// <summary>
        /// The block content control, custom XML element or compatibility element that <paramref name="parent"/> is the
        /// content of, or none.
        /// </summary>
        private static OfficeXmlNode TransparentContainer(OfficeXmlNode parent) {
            if (parent.IsW("sdtContent") && parent.Parent.IsW("sdt")) return parent.Parent;
            if (parent.IsW("customXml")) return parent;
            if ((parent.Is(WordXml.Mc, "Choice") || parent.Is(WordXml.Mc, "Fallback")) && parent.Parent.Is(WordXml.Mc, "AlternateContent")) {
                return parent.Parent;
            }
            return OfficeXmlNode.None;
        }

        private static bool UsesContextualSpacing(OfficeXmlNode paragraph, WordStyleCatalog catalog) {
            if (paragraph.WChild("pPr").WChild("contextualSpacing").OnOff() is bool direct) return direct;
            foreach (OfficeXmlNode style in catalog.StyleChainNodes(ParagraphStyleId(paragraph, catalog), "paragraph")) {
                if (style.WChild("pPr").WChild("contextualSpacing").OnOff() is bool inherited) return inherited;
            }
            return catalog.DocumentDefaultsNode.WChild("pPrDefault").WChild("pPr").WChild("contextualSpacing").OnOff() == true;
        }

        private static string? ParagraphStyleId(OfficeXmlNode paragraph, WordStyleCatalog catalog) =>
            paragraph.WChild("pPr").WChild("pStyle").WVal() ?? catalog.DefaultStyleId("paragraph");

        private static bool IsBlockLevel(OfficeXmlNode element) =>
            element.IsModelElement() && (element.IsW("p") || element.IsW("tbl") || element.IsW("sdt") ||
                element.IsW("customXml") || element.IsW("sectPr") || element.IsW("altChunk"));
    }
}
