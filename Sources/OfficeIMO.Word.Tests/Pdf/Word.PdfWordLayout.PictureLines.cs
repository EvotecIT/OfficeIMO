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
