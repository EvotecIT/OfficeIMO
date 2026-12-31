using OfficeIMO.Word;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Lines made of inline pictures.
public sealed partial class WordPdfWordLayoutTests {
    private static double PictureLineAdvance(string runProperties, int line) {
        using PdfPigDocument pdf = Render(Paragraph("TOP", 240) + Paragraph(null, line, runProperties + InlinePicture(0D)) + Paragraph("END", 240));
        return Baseline(pdf, "TOP") - Baseline(pdf, "END");
    }

    // Multiple spacing adds the leading of the paragraph mark's font line, not a share of the picture's height.
    [Fact]
    public void SaveAsPdf_PictureLineKeepsTheParagraphMarksExtraLeading() {
        using PdfPigDocument text = Render(Paragraph("FIRST", 240) + Paragraph("SECOND", 240));
        double fontLine = Baseline(text, "FIRST") - Baseline(text, "SECOND");
        Assert.Equal(0.5D * fontLine, PictureLineAdvance("", 360) - PictureLineAdvance("", 240), 0.1D);
    }

    // Since Word 2013 the font of the picture's run gives a picture line its leading, before that the font of the paragraph
    // mark that ends the line. Spacing below single takes room away from the picture.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 360, 20, 0.5D)]
    [InlineData(WordCompatibilityMode.Word2010, 360, 60, 0.5D)]
    [InlineData(WordCompatibilityMode.Word2013, 192, 20, -0.2D)]
    [InlineData(WordCompatibilityMode.Word2010, 192, 60, -0.2D)]
    public void SaveAsPdf_PictureLineTakesItsLeadingFromOneFont(WordCompatibilityMode mode, int line, int size, double share) {
        double Advance(string between) {
            using PdfPigDocument pdf = RenderIn(mode, Paragraph("TOP", 240) + between + Paragraph("END", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "END");
        }
        string Picture(int spacing) => Paragraph(null, spacing, "<w:rPr><w:sz w:val=\"20\"/></w:rPr>" + InlinePicture(0D))
            .Replace("</w:pPr>", "<w:rPr><w:sz w:val=\"60\"/></w:rPr></w:pPr>");
        double fontLine = Advance(Paragraph(null, 240, $"<w:rPr><w:sz w:val=\"{size}\"/></w:rPr><w:t>FONT</w:t>")) - Advance(string.Empty);
        Assert.Equal(share * fontLine, Advance(Picture(line)) - Advance(Picture(240)), 0.1D);
    }

    // A picture lower than the font of its line leaves that line its full height. Tabs that find no room beside a picture take
    // the paragraph mark to a line of its own.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 20)]
    [InlineData(WordCompatibilityMode.Word2010, 60)]
    public void SaveAsPdf_PictureLineKeepsRoomForItsFontAndItsMark(WordCompatibilityMode mode, int size) {
        double Advance(string between) {
            using PdfPigDocument pdf = RenderIn(mode, Paragraph("TOP", 240) + between + Paragraph("END", 240));
            return Baseline(pdf, "TOP") - Baseline(pdf, "END");
        }
        string Picture(double width, double height, string tabs) => Paragraph(null, 240, "<w:rPr><w:sz w:val=\"20\"/></w:rPr>" +
                InlinePicture(0D).Replace($"cx=\"{Emus(100D)}\" cy=\"{Emus(BoxHeight)}\"", $"cx=\"{Emus(width)}\" cy=\"{Emus(height)}\"") + tabs)
            .Replace("</w:pPr>", "<w:rPr><w:sz w:val=\"60\"/></w:rPr></w:pPr>");
        double FontLine(int halfPoints) => Advance(Paragraph(null, 240, $"<w:rPr><w:sz w:val=\"{halfPoints}\"/></w:rPr><w:t>FONT</w:t>")) - Advance(string.Empty);
        Assert.Equal(FontLine(size), Advance(Picture(20D, 5D, string.Empty)) - Advance(string.Empty), 0.1D);
        Assert.Equal(FontLine(60), Advance(Picture(495D, 80D, "<w:tab/><w:tab/>")) - Advance(Picture(495D, 80D, string.Empty)), 0.1D);
    }

    // The paragraph mark sits on the last line, so a picture that fills an earlier line gets no leading.
    [Fact]
    public void SaveAsPdf_PictureLineBeforeWrappedTextGetsNoExtraLeading() {
        static double TextBaseline(int line) {
            string picture = InlinePicture(0D).Replace($"cx=\"{Emus(100D)}\"", $"cx=\"{Emus(520D)}\"");
            using PdfPigDocument pdf = Render(Paragraph("WRAPPED", line, picture));
            return Baseline(pdf, "WRAPPED");
        }
        Assert.Equal(TextBaseline(240), TextBaseline(360), 0.1D);
    }

    // An underline needs the font's descent below the picture; a strike crosses the picture and needs no room.
    [Fact]
    public void SaveAsPdf_OnlyAnUnderlinedPictureKeepsTheFontDescent() {
        double plain = PictureLineAdvance("", 240);
        Assert.InRange(PictureLineAdvance("<w:rPr><w:u w:val=\"single\"/></w:rPr>", 240) - plain, 1.5D, 4D);
        Assert.Equal(plain, PictureLineAdvance("<w:rPr><w:strike/></w:rPr>", 240), 0.1D);
    }
}
