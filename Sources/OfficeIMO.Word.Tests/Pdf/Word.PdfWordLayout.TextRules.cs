using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

// Fields, lists and lines whose content or place depends on where the text around them stands.
public sealed partial class WordPdfWordLayoutTests {
    // The compatibility option draws the rule under the spaces that end a paragraph or stand before a line break.
    [Theory]
    [InlineData("", true)]
    [InlineData("", false)]
    [InlineData("<w:br/>", true)]
    [InlineData("<w:br/>", false)]
    public void SaveAsPdf_UnderlineCoversEndingSpacesOnlyWithTheCompatibilityOption(string after, bool option) {
        using WordDocument document = Load("<w:p><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">TEXT          </w:t>" + after + "</w:r></w:p>");
        WordPartXml.EditSettings(document, settings => {
            W.Compatibility compatibility = settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility());
            if (option) compatibility.PrependChild(new W.UnderlineTrailingSpaces());
        });
        using PdfPigDocument pdf = Export(document);
        var page = pdf.GetPage(1);
        double end = Assert.Single(page.GetWords()).BoundingBox.Right;
        double rule = page.Paths.Select(path => path.GetBoundingRectangle()).Where(box => box != null).Max(box => box!.Value.Right);
        if (option) Assert.InRange(rule - end, 15D, 60D);
        else Assert.InRange(rule - end, -1D, 1D);
    }

    // A joiner makes one emoji of several characters. When editing split it into two runs, its font is that of the first one.
    [Fact]
    public void SaveAsPdf_EmojiSplitIntoRunsKeepsTheFontOfItsFirstCharacter() {
        static string Letter(string font, string text) => $"<w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\" w:eastAsia=\"{font}\" w:cs=\"{font}\"/><w:sz w:val=\"40\"/></w:rPr><w:t>{text}</w:t></w:r>";
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Emoji Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 1000, blankSpace: true, ' ', 0x1F9B8, 0x200D, 0x2642, 0xFE0F)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Text Face", ManagedTextShapingTestAssets.CreateFontWithUniformAdvance(1000, 500, blankSpace: true, ' ', 'A', 0x200D, 0x2642, 0xFE0F)));
        using WordDocument document = Load("<w:p>" + Letter("Emoji Face", "\U0001F9B8") + Letter("Text Face", "\u200D\u2642\uFE0FA") + "</w:p>");
        using PdfPigDocument pdf = Export(document, options);
        var letters = pdf.GetPage(1).Letters;
        Assert.Equal(20D, letters.First(letter => letter.Value.Contains('\u2642')).Width, 1);
        Assert.Equal(10D, letters.First(letter => letter.Value == "A").Width, 1);
    }
}
