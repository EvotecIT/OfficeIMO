using OfficeIMO.Pdf;
using OfficeIMO.Word;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// The fonts that bullets, symbols and characters missing from the text font are drawn with, and the text around them.
public sealed partial class WordPdfWordLayoutTests {
    private static string FontOf(PdfPigDocument pdf, string character) =>
        pdf.GetPage(1).Letters.First(letter => letter.Value == character).FontName!.Split('+').Last().Replace(" ", "");

    // The bullet keeps its own font, whose glyph is larger and stands lower than that of the text font.
    [Theory]
    [InlineData("Symbol", '\uF0B7', "\u2022")]
    [InlineData("Wingdings", '\uF0A7', "\u25AA")]
    public void SaveAsPdf_BulletIsDrawnWithItsSymbolFont(string font, char code, string shown) {
        if (!PdfEmbeddedFontFamily.TryFromSystem(font, out _)) return;
        using WordDocument document = WordDocument.Create();
        document.AddCustomBulletList(code, font, OfficeColor.Black).AddItem("ITEM");
        using PdfPigDocument pdf = Export(document);
        Assert.StartsWith(font, FontOf(pdf, shown), StringComparison.Ordinal);
    }
}
