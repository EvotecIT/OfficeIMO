using System.IO.Compression;
using System.Text.RegularExpressions;
using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // The expected colours are the ones Word stores for these shades and tints of its own theme colours.
    [Theory]
    [InlineData("4472C4", "themeShade", "BF", "2F5496")]
    [InlineData("4F81BD", "themeShade", "BF", "365F91")]
    [InlineData("156082", "themeTint", "33", "C1E4F5")]
    public void SaveAsPdf_ShadesAndTintsThemeColoursThroughTheirLuminance(string accent, string transform, string amount, string expected) {
        var (red, green, blue) = TextColour("<w:p><w:r><w:rPr><w:color w:val=\"000000\" w:themeColor=\"accent1\" w:" + transform + "=\"" + amount + "\"/></w:rPr><w:t>Accent</w:t></w:r></w:p>",
            "word/theme/theme1.xml", "<a:accent1>.*?</a:accent1>", "<a:accent1><a:srgbClr val=\"" + accent + "\"/></a:accent1>");

        OfficeColor word = OfficeColor.Parse(expected);
        Assert.InRange(red * 255D, word.R - 1.5D, word.R + 1.5D);
        Assert.InRange(green * 255D, word.G - 1.5D, word.G + 1.5D);
        Assert.InRange(blue * 255D, word.B - 1.5D, word.B + 1.5D);
    }

    [Fact]
    public void SaveAsPdf_ParagraphMarkColourStaysOffTextWithoutAColour() =>
        Assert.Equal((0D, 0D, 0D), TextColour("<w:p><w:pPr><w:rPr><w:color w:val=\"FF0000\"/></w:rPr></w:pPr><w:r><w:t>Text</w:t></w:r></w:p>",
            "word/styles.xml", "<w:color [^>]*/>", string.Empty));

    [Fact]
    public void SaveAsPdf_HighlightFillsTheHeightOfItsLine() {
        UglyToad.PdfPig.Core.PdfRectangle Highlight(string size, string beside) {
            using WordDocument document = LoadReviewMarkupDocument("<w:p><w:r><w:rPr><w:highlight w:val=\"yellow\"/><w:sz w:val=\"" + size + "\"/></w:rPr><w:t>Marked</w:t></w:r>" +
                "<w:r><w:rPr><w:sz w:val=\"" + beside + "\"/></w:rPr><w:t>beside</w:t></w:r></w:p>");
            using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
            return pdf.GetPage(1).Paths.Where(path => path.IsFilled).Select(path => path.GetBoundingRectangle()).First(box => box is { Height: > 5D })!.Value;
        }

        var small = Highlight("20", "60");
        var large = Highlight("60", "20");
        Assert.Equal(large.Height, small.Height, 0.01D);
        Assert.Equal(large.Top, small.Top, 0.01D);
        Assert.Equal(72D, small.Left, 0.01D);
    }

    private static (double Red, double Green, double Blue) TextColour(string body, string part, string pattern, string replacement) {
        using var package = new MemoryStream();
        using (WordDocument source = LoadReviewMarkupDocument(body)) source.Save(package);
        using (var archive = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
            ReplaceReviewMarkupEntry(archive, part, Regex.Replace(ReadReviewMarkupEntry(archive, part), pattern, replacement, RegexOptions.Singleline));
        package.Position = 0;
        using WordDocument document = WordDocument.Load(package);
        using PdfPigDocument pdf = OpenReviewMarkupPdf(document, WordPdfMarkupView.Inline);
        return pdf.GetPage(1).Letters[0].Color.ToRGBValues();
    }
}
