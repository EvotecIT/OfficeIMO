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

            OfficeXmlNode neighbour = before ? node.PreviousSibling : node.NextSibling;
            while (!neighbour.IsNone && !IsBlockLevel(neighbour)) {
                neighbour = before ? neighbour.PreviousSibling : neighbour.NextSibling;
            }
            return neighbour.IsW("p") && neighbour.IsModelElement() &&
                string.Equals(ParagraphStyleId(neighbour, catalog), ParagraphStyleId(node, catalog), StringComparison.Ordinal);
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
