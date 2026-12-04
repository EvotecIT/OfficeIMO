namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    private static bool GetNativeParagraphHiddenDefault(WordParagraph paragraph) =>
        GetNativeParagraphStyleDefaults(paragraph).Hidden ??
        WordStyleCatalog.For(paragraph._document).DocumentDefaultsNode().WChild("rPrDefault").WChild("rPr")
            .WChild("vanish").OnOff() ?? false;

    private static bool ShouldRenderNativeEmptyParagraphLineBox(WordParagraph paragraph) {
        // A paragraph mark inherits run defaults independently of the visible text.
        bool hiddenMark = paragraph.Node().WChild("pPr").WChild("rPr").WChild("vanish").OnOff() ??
            GetNativeParagraphHiddenDefault(paragraph);
        return !hiddenMark;
    }

    /// <summary>
    /// Whether the run holding <paramref name="element"/> is hidden text, by the same rule as
    /// <see cref="IsNativeHiddenTextRun"/>: direct <c>w:vanish</c>, then the character style, then the paragraph defaults.
    /// </summary>
    private static bool IsNativeHiddenRunContent(WordDocument document, OfficeXmlNode element) {
        OfficeXmlNode run = default, paragraph = default;
        for (OfficeXmlNode ancestor = element; !ancestor.IsNone; ancestor = ancestor.Parent) {
            if (run.IsNone && ancestor.IsW("r")) run = ancestor;
            else if (ancestor.IsW("p")) { paragraph = ancestor; break; }
        }
        if (run.IsNone) return false;
        OfficeXmlNode runProperties = run.WChild("rPr");
        return runProperties.WChild("vanish").OnOff() ??
            GetNativeCharacterStyleDefaults(document, runProperties).Hidden ??
            (!paragraph.IsNone && GetNativeParagraphHiddenDefault(document.ParagraphView(paragraph)));
    }

    private static bool IsNativeHiddenTextRun(WordParagraph paragraph, WordParagraph? fallback = null) {
        OfficeXmlNode runProperties = GetNativeRunProperties(paragraph);
        NativeCharacterStyleDefaults characterStyle = GetNativeCharacterStyleDefaults(paragraph._document, runProperties);
        return runProperties.WChild("vanish").OnOff() ??
            characterStyle.Hidden ?? GetNativeParagraphHiddenDefault(fallback ?? paragraph);
    }
}
