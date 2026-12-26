using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Translates source paragraph justification policy without duplicating PDF line layout.</summary>
    private static void ApplyNativeParagraphJustification(PdfCore.PdfParagraphStyle style, WordParagraph paragraph,
        string? resolvedAlignment = null) {
        string? alignment = resolvedAlignment ?? ResolveNativeParagraphJustification(paragraph);
        // A right-to-left paragraph ends justified text, which Word does not stretch, at its right edge.
        style.IndentsFromRight = IsNativeBiDiParagraph(paragraph);
        style.AlignJustifiedRemainderRight = IsNativeBiDiParagraph(paragraph) && alignment != "distribute" &&
            alignment != "thaiDistribute" && MapNativeParagraphAlign(alignment) == global::OfficeIMO.OfficeAlignment.Justify;
        if (alignment != "both" && alignment != "distribute") {
            style.UseWordJustificationSpacing = style.CompressJustifiedWordSpaces = SqueezesNativeOlderSpaces(paragraph._document);
            return;
        }
        style.UseWordJustificationSpacing = true;
        // Without East Asian or WordPerfect spacing the Word 2010 and earlier layout modes only stretch the spaces of a
        // justified line; compressing them to admit one more word arrived with Word 2013 layout.
        style.CompressJustifiedWordSpaces = UsesModernNativeWordLayout(paragraph._document) ||
            UsesNativeWordPerfectJustification(paragraph._document) || SqueezesNativeOlderSpaces(paragraph._document);
        OfficeXmlNode suppression = paragraph._document
            .SettingsNode().WChild("compat").WChild("doNotExpandShiftReturn");
        style.JustifyExplicitLineBreaks = ReadNativeOnOff(suppression) != true;
        if (alignment == "distribute") {
            style.JustificationMode = PdfCore.PdfJustificationMode.Characters;
            style.JustifyExplicitLineBreaks = true;
            style.JustifyLastLine = true;
        }
    }

    /// <summary>
    /// Word 2010 and earlier layout that compresses punctuation squeezes the spaces of every line, whatever its alignment, to
    /// take one more word when the document's default East Asian font is an East Asian one.
    /// </summary>
    private static bool SqueezesNativeOlderSpaces(WordDocument document) => !UsesModernNativeWordLayout(document) &&
        !UsesNativeWordPerfectJustification(document) && CompressesNativePunctuation(document) &&
        NativeLineBreaks.IsEastAsianFont(GetNativeRunFontFamilies(document, document.StylesNode().WChild("docDefaults").WChild("rPrDefault")
            .WChild("rPr").WChild("rFonts")).EastAsia);

    private static bool CompressesNativePunctuation(WordDocument document) =>
        document.SettingsNode().WChild("characterSpacingControl").WVal() is "compressPunctuation" or "compressPunctuationAndJapaneseKana";

    // WordPerfect justification lets a justified line take a word that overflows by up to about 1.4em and squeezes the
    // line back into the frame. Word documents measured with it overflow by 1.39em and never by 1.45em.
    private const double NativeWordPerfectJustificationOverflowEms = 1.4D;

    private static bool UsesNativeWordPerfectJustification(WordDocument document) =>
        ReadNativeOnOff(document.SettingsNode().WChild("compat").WChild("wpJustification")) == true;
}
