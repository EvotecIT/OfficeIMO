using System.Globalization;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf;


public static partial class WordPdfConverterExtensions {
    /// <summary>Word's automatic turned rows use the first paragraph mark's horizontal line box, rather than its turned visible runs.</summary>
    private static double? GetNativeOrientedCellMarkHeight(WordTableCell cell, IReadOnlyList<PdfCore.PdfTextRun> runs,
        NativeTableCellEmbeddedContent embedded, NativeDocumentDefaults defaults, NativeTableStyleDefaults tableStyle,
        NativeFontMap fontMap) {
        if (GetNativeCellTextRotation(cell.TextDirection) == 0 || cell.HideMark == true ||
            runs.Any(run => run.InlineElement != null) || embedded.Images.Count > 0 ||
            embedded.CheckBoxes.Count > 0 || embedded.FormFields.Count > 0) return null;
        WordParagraph? paragraph = EnumerateNativeTableCellElements(cell).OfType<WordParagraph>().FirstOrDefault();
        if (paragraph == null) return null;
        NativeParagraphStyleDefaults style = GetNativeParagraphStyleDefaults(paragraph, tableStyle.RunStyle);
        OfficeXmlNode mark = paragraph.Node().WChild("pPr").WChild("rPr");
        NativeCharacterStyleDefaults characterStyle = GetNativeCharacterStyleDefaults(paragraph._document, mark);
        string? authoredSize = mark.WChild("sz").WVal();
        double? sourceSize = OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(authoredSize, NumberStyles.Float, CultureInfo.InvariantCulture, out double halfPoints) && halfPoints > 0D
            ? halfPoints / 2D : characterStyle.FontSize ?? style.FontSize ?? tableStyle.RunStyle.FontSize;
        if (tableStyle.UseConfiguredTypography && !sourceSize.HasValue) return null;
        double size = sourceSize ?? defaults.FontSize;
        double natural = ResolveNativeWordSingleLineHeight(fontMap,
            EnumerateNativeRunFontFamilies(paragraph._document, mark.WChild("rFonts"))
                .Concat(EnumerateNativeStyleFontFamilies(characterStyle, style, tableStyle.RunStyle, defaults,
                    fontMap.UsePdfDefaultForDocumentDefaultFont != true)).ToArray());
        double multiplier = ResolveNativeParagraphLineSpacing(paragraph, style, defaults, tableStyle)
            .Resolve(size, natural) ?? natural;
        return size * multiplier;
    }
}
