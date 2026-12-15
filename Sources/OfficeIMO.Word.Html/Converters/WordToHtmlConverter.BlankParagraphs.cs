using AngleSharp.Dom;
using OfficeIMO.OpenXml.Internal;
using System.Globalization;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>
        /// Word draws a paragraph with nothing in it as one line at its paragraph mark's size, while a
        /// browser gives an empty block no height. A line break keeps the line, and the mark's direct
        /// font size keeps its height.
        /// </summary>
        private static void KeepBlankParagraphLine(IDocument htmlDocument, IElement element, WordParagraph paragraph) {
            // Bookmark anchors draw nothing, so a paragraph holding only them is still blank.
            if (element.Children.Any(child => !IsBookmarkElement(child) || child.HasChildNodes) || !string.IsNullOrWhiteSpace(element.TextContent)) {
                return;
            }

            OfficeXmlNode markProperties = paragraph.Node().WChild("pPr").WChild("rPr");
            if (markProperties.WChild("vanish").IsOn()) {
                return;
            }

            if (markProperties.WChild("sz").WInt32("val") is int halfPoints && halfPoints > 0) {
                string size = "font-size:" + (halfPoints / 2.0).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
                string? style = element.GetAttribute("style");
                SetOutputAttribute(element, "style", string.IsNullOrEmpty(style) ? size : style + ";" + size, "Paragraph:style");
            }

            element.AppendChild(CreateOutputElement(htmlDocument, "br"));
        }
    }
}
