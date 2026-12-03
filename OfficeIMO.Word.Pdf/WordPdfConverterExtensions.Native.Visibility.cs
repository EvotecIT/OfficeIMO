namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static bool GetNativeParagraphHiddenDefault(WordParagraph paragraph) =>
        GetNativeParagraphStyleDefaults(paragraph).Hidden ??
        WordStyleCatalog.For(paragraph._document).DocumentDefaultsNode().WChild("rPrDefault").WChild("rPr")
            .WChild("vanish").OnOff() ?? false;

    private static bool ShouldRenderNativeEmptyParagraphLineBox(WordParagraph paragraph) {
        // A paragraph mark inherits run defaults independently of the visible text.
        OfficeXmlNode markProperties = paragraph.Node().WChild("pPr").WChild("rPr");
        if (IsNativeParagraphMarkRemovedInView(markProperties)) return false;
        bool hiddenMark = markProperties.WChild("vanish").OnOff() ??
            GetNativeParagraphHiddenDefault(paragraph);
        return !hiddenMark;
    }

    // The final view accepts a deleted paragraph mark, so the paragraph joins the next one
    // exactly as a hidden mark does; the markup view keeps the mark and shows the deletion.
    private static bool IsNativeParagraphMarkRemovedInView(OfficeXmlNode markProperties) =>
        CurrentNativeTrackedChangeView == WordPdfTrackedChangeView.Final &&
        (markProperties.WChild("del").Exists || markProperties.WChild("moveFrom").Exists);

    private static bool IsNativeHiddenTextRun(WordParagraph paragraph, WordParagraph? fallback = null) {
        OfficeXmlNode runProperties = GetNativeRunProperties(paragraph);
        NativeCharacterStyleDefaults characterStyle = GetNativeCharacterStyleDefaults(paragraph._document, runProperties);
        return runProperties.WChild("vanish").OnOff() ??
            characterStyle.Hidden ?? GetNativeParagraphHiddenDefault(fallback ?? paragraph);
    }
}
