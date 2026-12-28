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

    // At one and a half lines the default font asks for 21 points and so does the larger letter, whose face has a line box of 1 em.
    [Fact]
    public void SaveAsPdf_LargerLetterOfALowerFaceBringsItsOwnLineBox() {
        static byte[] Font(ushort ascent, ushort descent) => ManagedTextShapingTestAssets.CreateFontWithLayoutMetrics(1000, (short)ascent, (short)-descent, ascent, descent,
            new Dictionary<int, ushort> { ['A'] = 600, ['B'] = 600, ['C'] = 600 });
        static string Letter(string font, int size, string text) =>
            $"<w:r><w:rPr><w:rFonts w:ascii=\"{font}\" w:hAnsi=\"{font}\"/><w:sz w:val=\"{size}\"/></w:rPr><w:t>{text}</w:t></w:r>";
        static string Spaced(string runs) => "<w:p><w:pPr><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"360\" w:lineRule=\"auto\"/>" +
            "<w:rPr><w:rFonts w:ascii=\"Tall Face\" w:hAnsi=\"Tall Face\"/><w:sz w:val=\"20\"/></w:rPr></w:pPr>" + runs + "</w:p>";
        var options = new PdfCreateOptions { ResourcePolicy = PdfResourcePolicy.CreatePortableDeterministic() };
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Tall Face", Font(1000, 400)));
        options.RegisterNamedFontFamily(new PdfEmbeddedFontFamily("Low Face", Font(700, 200)));
        using WordDocument document = Load(Spaced(Letter("Tall Face", 20, "A")) + Spaced(Letter("Tall Face", 20, "B") + Letter("Low Face", 28, "B")) + Spaced(Letter("Tall Face", 20, "C")));
        using PdfPigDocument pdf = Export(document, options);
        Assert.Equal(42D, Baseline(pdf, "A") - Baseline(pdf, "C"), 0);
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
