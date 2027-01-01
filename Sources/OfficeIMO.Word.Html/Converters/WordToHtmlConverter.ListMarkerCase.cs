using OfficeIMO.Word;

namespace OfficeIMO.Word.Html {
    internal partial class WordToHtmlConverter {
        /// <summary>The capitals of a list label: the numbering level's, and what it leaves out from the paragraph mark. The item's text has no part in them.</summary>
        private static WordCapsStyle ResolveListMarkerCaps(WordParagraph paragraph, WordDocumentTraversal.ListInfo info) {
            // Bullets are symbols; a level without a number can still have a label of plain text.
            if (info.PictureBulletId.HasValue || !info.Ordered && info.NumberFormat != WordNumberFormat.None) return WordCapsStyle.None;
            WordCapsStyle mark = info.MarkerCaps.HasValue && info.MarkerSmallCaps.HasValue ? WordCapsStyle.None
                : paragraph.ParagraphMarkRunView().ResolveEffectiveCapsStyle();
            if (info.MarkerCaps ?? mark == WordCapsStyle.Caps) return WordCapsStyle.Caps;
            return info.MarkerSmallCaps ?? mark == WordCapsStyle.SmallCaps ? WordCapsStyle.SmallCaps : WordCapsStyle.None;
        }

        /// <summary>The number format that shows a label in capitals. A browser draws a list marker in one size, so small capitals are full ones.</summary>
        private static string CapitalListFormat(string format, WordCapsStyle caps) => caps == WordCapsStyle.None ? format : format switch {
            "lowerLetter" => "upperLetter",
            "lowerRoman" => "upperRoman",
            "russianLower" => "russianUpper",
            _ => format
        };

        private static List<string> HeadingNumberCapsCss(WordParagraph paragraph, WordCapsStyle caps) {
            TextLook heading = ParagraphTextLook(paragraph);
            var css = new List<string>();
            if (caps != WordCapsStyle.Caps && heading.Caps) css.Add("text-transform:none");
            if (caps == WordCapsStyle.SmallCaps && (heading.Caps || !heading.SmallCaps)) css.Add("font-variant:small-caps");
            else if (caps == WordCapsStyle.None && heading.SmallCaps) css.Add("font-variant:normal");
            return css;
        }
    }
}
