using AngleSharp.Dom;
using System.Globalization;
using OfficeIMO.OpenXml.Internal;
using OfficeIMO.Word.OpenXml;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>Whether a paragraph is the frame Word keeps a drop cap in.</summary>
        private static bool IsDropCapFrame(WordParagraph paragraph) =>
            paragraph.Node().WChild("pPr").WChild("framePr").WAttr("dropCap") is "drop" or "margin";

        /// <summary>
        /// Creates the box a drop cap's letters float in at the start of the paragraph after it. A
        /// "drop" cap sits in the text with the following lines wrapped beside it; a "margin" cap hangs
        /// in the margin and leaves the text where it is. The frame's exact line spacing is the dropped
        /// height, and its horizontal spacing is the gap to the text.
        /// </summary>
        private static IElement CreateDropCapElement(IDocument htmlDoc, WordParagraph dropCap) {
            OfficeXmlNode paragraphProperties = dropCap.Node().WChild("pPr");
            OfficeXmlNode frame = paragraphProperties.WChild("framePr");
            bool inMargin = frame.WAttr("dropCap") == "margin";
            int gapTwips = Math.Max(0, frame.WInt32("hSpace") ?? 0);

            OfficeXmlNode spacing = paragraphProperties.WChild("spacing");
            string lineHeight = spacing.WAttr("lineRule") == "exact" && spacing.WInt32("line") is int lineTwips && lineTwips > 0
                ? FormatDropCapPoints(lineTwips)
                : "1";

            var styles = new List<string> { "float:left", "line-height:" + lineHeight };
            if (inMargin) {
                // A zero-width float whose letters overflow towards the margin, ending the gap before the text.
                styles.Add("width:0");
                styles.Add("display:flex");
                styles.Add("justify-content:flex-end");
                styles.Add("white-space:nowrap");
                if (gapTwips > 0) {
                    styles.Add("margin-left:-" + FormatDropCapPoints(gapTwips));
                }
            } else if (gapTwips > 0) {
                styles.Add("margin-right:" + FormatDropCapPoints(gapTwips));
            }

            var element = CreateOutputElement(htmlDoc, "span");
            SetOutputAttribute(htmlDoc, element, "class", inMargin ? "word-drop-cap word-drop-cap-margin" : "word-drop-cap", "DropCap:class");
            SetOutputAttribute(htmlDoc, element, "style", string.Join(";", styles), "DropCap:style");
            return element;
        }

        private static string FormatDropCapPoints(int twips) =>
            (twips / 20d).ToString("0.##", CultureInfo.InvariantCulture) + "pt";
    }
}
