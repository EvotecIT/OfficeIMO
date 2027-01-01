namespace OfficeIMO.Word.Pdf {
    public static partial class WordPdfConverterExtensions {
        /// <summary>
        /// The quarter turn of a cell's text. A tracked change that removes the turn leaves the text turned until the change is
        /// accepted; no other cell property of before the change stays in effect.
        /// </summary>
        private static int GetNativeCellTextRotation(OfficeXmlNode cell) {
            OfficeXmlNode properties = cell.WChild("tcPr");
            string? value = properties.WChild("textDirection").WAttr("val") ?? (!ShowsNativeRevisionMarkup ? null :
                properties.WChild("tcPrChange").WChild("tcPr").WChild("textDirection").WAttr("val"));
            return GetNativeCellTextRotation(value != null && WordTextDirectionTokens.TryParse(value, out WordTextDirection direction) ? direction : null);
        }

        private static int GetNativeCellTextRotation(WordTableCell cell) => GetNativeCellTextRotation(cell.Node());

        /// <summary>Maps Word cell quarter turns to PDF's upward-positive coordinate system.</summary>
        private static int GetNativeCellTextRotation(WordTextDirection? direction) => direction switch {
            WordTextDirection.TopToBottomRightToLeft or WordTextDirection.TopToBottomRightToLeft2010 or
            WordTextDirection.TopToBottomRightToLeftRotated or WordTextDirection.TopToBottomRightToLeftRotated2010 or
            WordTextDirection.TopToBottomLeftToRightRotated or WordTextDirection.TopToBottomLeftToRightRotated2010 => -90,
            WordTextDirection.BottomToTopLeftToRight or WordTextDirection.BottomToTopLeftToRight2010 => 90,
            _ => 0
        };
    }
}
