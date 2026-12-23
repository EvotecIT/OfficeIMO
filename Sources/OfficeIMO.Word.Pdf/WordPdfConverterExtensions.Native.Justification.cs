using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Translates source paragraph justification policy without duplicating PDF line layout.</summary>
    private static void ApplyNativeParagraphJustification(PdfCore.PdfParagraphStyle style, WordParagraph paragraph,
        string? resolvedAlignment = null) {
        string? alignment = resolvedAlignment ?? ResolveNativeParagraphJustification(paragraph);
        // A right-to-left paragraph ends justified text, which Word does not stretch, at its right edge.
        style.AlignJustifiedRemainderRight = IsNativeBiDiParagraph(paragraph) && alignment != "distribute" &&
            alignment != "thaiDistribute" && MapNativeParagraphAlign(alignment) == global::OfficeIMO.OfficeAlignment.Justify;
        if (alignment != "both" && alignment != "distribute") return;
        style.UseWordJustificationSpacing = true;
        // Word 2010 and earlier layout modes only stretch the spaces of a justified line; compressing them to admit
        // one more word arrived with Word 2013 layout.
        style.CompressJustifiedWordSpaces = UsesModernNativeWordLayout(paragraph._document) ||
            UsesNativeWordPerfectJustification(paragraph._document);
        OfficeXmlNode suppression = paragraph._document
            .SettingsNode().WChild("compat").WChild("doNotExpandShiftReturn");
        style.JustifyExplicitLineBreaks = ReadNativeOnOff(suppression) != true;
        if (alignment == "distribute") {
            style.JustificationMode = PdfCore.PdfJustificationMode.Characters;
            style.JustifyExplicitLineBreaks = true;
            style.JustifyLastLine = true;
        }
    }

    // WordPerfect justification lets a justified line take a word that overflows by up to about 1.4em and squeezes the
    // line back into the frame. Word documents measured with it overflow by 1.39em and never by 1.45em.
    private const double NativeWordPerfectJustificationOverflowEms = 1.4D;

    private static bool UsesNativeWordPerfectJustification(WordDocument document) =>
        ReadNativeOnOff(document.SettingsNode().WChild("compat").WChild("wpJustification")) == true;
}
