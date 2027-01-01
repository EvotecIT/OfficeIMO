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

    // Arial has some of the shapes Calibri lacks, and Cambria others. Check marks come from the symbol font.
    [Theory]
    [InlineData("\u25A0", "Arial")]
    [InlineData("\u25FB", "Cambria")]
    [InlineData("\u25C6", "Cambria")]
    [InlineData("\u2713", "SegoeUISymbol")]
    public void SaveAsPdf_CharacterMissingFromTheTextFontComesFromTheFontWordUses(string character, string expected) {
        if (!new[] { "Arial", "Calibri", "Cambria", "Segoe UI Symbol" }.All(name => PdfEmbeddedFontFamily.TryFromSystem(name, out _))) return;
        using PdfPigDocument pdf = Render("<w:p><w:r><w:rPr><w:rFonts w:ascii=\"Calibri\" w:hAnsi=\"Calibri\"/></w:rPr><w:t>" + character + "</w:t></w:r></w:p>");
        Assert.StartsWith(expected, FontOf(pdf, character), StringComparison.Ordinal);
    }

    // A space with a character style is a text of that style, which the field shows as nothing.
    [Fact]
    public void SaveAsPdf_HeaderFieldShowsNothingForMarkedSpaces() {
        const string style = "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"Mark\"><w:name w:val=\"Mark\"/></w:style>";
        static string Marked(string text) => "<w:p><w:r><w:rPr><w:rStyle w:val=\"Mark\"/></w:rPr><w:t xml:space=\"preserve\">" + text + "</w:t></w:r></w:p>";
        using WordDocument document = Load(Marked(" ") + Line("<w:pageBreakBefore/>", "TEXT") + Line("<w:pageBreakBefore/>", "TEXT") + Marked("SHOWN"),
            "<w:p>" + FieldRuns("STYLEREF Mark", "STORED") + "<w:r><w:t>/</w:t></w:r></w:p>", styles: style);
        using PdfPigDocument pdf = Export(document);
        Assert.Equal(new[] { "/", "/", "SHOWN/" }, ReadHeaders(pdf));
    }

    // Columns end level before a section that goes on along the page, whatever margins it has.
    [Theory]
    [InlineData(720)]
    [InlineData(1440)]
    public void SaveAsPdf_ColumnsEndLevelBeforeASectionWithOtherMargins(int margin) {
        string body = ColumnSection(string.Concat(new[] { "ONE", "TWO", "THREE" }.Select(text => Exact(text, 20D))), "<w:cols w:num=\"2\" w:space=\"400\"/>");
        int last = body.LastIndexOf("w:left=\"720\"", StringComparison.Ordinal);
        using PdfPigDocument pdf = Render(body.Substring(0, last) + "w:left=\"" + margin + "\"" + body.Substring(last + 12));
        Assert.Equal(Baseline(pdf, "ONE"), Baseline(pdf, "THREE"), 0.1D);
        Assert.Equal(Baseline(pdf, "TWO"), Baseline(pdf, "LAST"), 0.1D);
        Assert.Equal(20D, Baseline(pdf, "LAST") - Baseline(pdf, "AFTER"), 0.1D);
    }
}
