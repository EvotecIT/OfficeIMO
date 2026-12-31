using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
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

    private static PdfPigDocument RenderInMode(WordCompatibilityMode mode, string body, WordPdfMarkupView view = WordPdfMarkupView.Final) {
        using WordDocument document = Load(body);
        document.CompatibilitySettings.CompatibilityMode = mode;
        return PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, Markup = view })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
    }

    private static string WidePicture(double width) => InlinePicture(0D).Replace($"cx=\"{Emus(100D)}\"", $"cx=\"{Emus(width)}\"");

    // The paragraph mark sits on the last line. Since Word 2013 a picture that fills an earlier line has the leading of its own run's font there.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, 0D)]
    [InlineData(WordCompatibilityMode.Word2013, 0.5D)]
    public void SaveAsPdf_PictureLineBeforeWrappedTextHasTheLeadingOfItsLayoutMode(WordCompatibilityMode mode, double share) {
        using PdfPigDocument text = RenderInMode(mode, Paragraph("FIRST", 240) + Paragraph("SECOND", 240));
        double TextBaseline(int line) {
            using PdfPigDocument pdf = RenderInMode(mode, Paragraph("WRAPPED", line, WidePicture(520D)));
            return Baseline(pdf, "WRAPPED");
        }
        Assert.Equal(share * (Baseline(text, "FIRST") - Baseline(text, "SECOND")), TextBaseline(240) - TextBaseline(360), 0.1D);
    }

    // Spaces after a picture that is wider than the text hang on its line since Word 2013. Older layouts start a line with them.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010, 1D)]
    [InlineData(WordCompatibilityMode.Word2013, 0D)]
    public void SaveAsPdf_SpacesAfterAnOverflowingPictureFollowTheLayoutMode(WordCompatibilityMode mode, double lines) {
        using PdfPigDocument text = RenderInMode(mode, Paragraph("FIRST", 240) + Paragraph("SECOND", 240));
        double Next(string spaces) {
            using PdfPigDocument pdf = RenderInMode(mode, Paragraph(null, 240, WidePicture(540D) + spaces) + Paragraph("END", 240));
            return Baseline(pdf, "END");
        }
        Assert.Equal(lines * (Baseline(text, "FIRST") - Baseline(text, "SECOND")), Next("") - Next("<w:t xml:space=\"preserve\">  </w:t>"), 0.1D);
    }

    // A picture lower than its line leaves the line as tall as its font. An underline raises the picture instead of adding to the line.
    [Fact]
    public void SaveAsPdf_UnderlinedThinPictureKeepsTheHeightOfItsLine() {
        (double Picture, double End) Lines(string runProperties) {
            using PdfPigDocument pdf = RenderInMode(WordCompatibilityMode.Word2013, Paragraph(null, 240, runProperties +
                InlinePicture(0D).Replace($"cy=\"{Emus(BoxHeight)}\"", $"cy=\"{Emus(1D)}\"")) + Paragraph("END", 240));
            return (PictureBox(pdf).Bottom, Baseline(pdf, "END"));
        }
        (double plain, double plainEnd) = Lines("");
        (double underlined, double underlinedEnd) = Lines("<w:rPr><w:u w:val=\"single\"/></w:rPr>");
        Assert.Equal(plainEnd, underlinedEnd, 0.1D);
        Assert.InRange(underlined - plain, 1.5D, 4D);
    }

    private static string InlineGroup(double width, string paragraph) {
        string size = $"cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"";
        return Inline(0D, "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\">" +
            "<wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x=\"0\" y=\"0\"/>" +
            $"<a:ext {size}/><a:chOff x=\"0\" y=\"0\"/><a:chExt {size}/></a:xfrm></wpg:grpSpPr><wps:wsp><wps:cNvPr id=\"5\" name=\"Box\"/><wps:cNvSpPr txBox=\"1\"/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext {size}/></a:xfrm>" +
            $"<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p>{paragraph}</w:p></w:txbxContent></wps:txbx><wps:bodyPr lIns=\"0\" tIns=\"0\" rIns=\"0\" bIns=\"0\"/></wps:wsp></wpg:wgp>" +
            "</a:graphicData></a:graphic>", width);
    }

    // Spaces that leave no room for a wide group keep a line of their own above it, as a word does.
    [Fact]
    public void SaveAsPdf_WideInlineGroupStandsBelowTheSpacesBeforeIt() {
        (double Box, double End) Lines(string before) {
            using PdfPigDocument pdf = RenderInMode(WordCompatibilityMode.Word2013, Paragraph(null, 240, $"<w:rPr><w:sz w:val=\"40\"/></w:rPr><w:t xml:space=\"preserve\">{before}</w:t>" +
                InlineGroup(540D, "<w:r><w:t>BOXED</w:t></w:r>")) + Paragraph("END", 240));
            return (Baseline(pdf, "BOXED"), Baseline(pdf, "END"));
        }
        (double box, double end) = Lines("     ");
        (double wordBox, double wordEnd) = Lines("word");
        Assert.Equal(wordBox, box, 0.1D);
        Assert.Equal(wordEnd, end, 0.1D);
    }

    [Fact]
    public void SaveAsPdf_InlineGroupsWithoutTextBetweenThemShareALine() {
        using PdfPigDocument pdf = Render(Paragraph(null, 240, InlineGroup(100D, "<w:r><w:t>LEFT</w:t></w:r>") + InlineGroup(120D, "<w:r><w:t>RIGHT</w:t></w:r>")));
        Assert.Equal(Baseline(pdf, "LEFT"), Baseline(pdf, "RIGHT"), 0.1D);
        double Start(string text) => pdf.GetPage(1).GetWords().Single(word => word.Text == text).BoundingBox.Left;
        Assert.Equal(100D, Start("RIGHT") - Start("LEFT"), 1.5D);
    }

    [Theory]
    [InlineData(WordPdfMarkupView.AllMarkup, true)]
    [InlineData(WordPdfMarkupView.Final, false)]
    public void SaveAsPdf_DeletedTextOfAnInlineGroupShowsInTheMarkupView(WordPdfMarkupView view, bool shown) {
        using PdfPigDocument pdf = RenderInMode(WordCompatibilityMode.Word2013, Paragraph("END", 240,
            InlineGroup(100D, "<w:del w:id=\"1\" w:author=\"A\"><w:r><w:delText>GONE</w:delText></w:r></w:del>")), view);
        Assert.Equal(shown, pdf.GetPage(1).GetWords().Any(word => word.Text == "GONE"));
    }

    // An underline needs the font's descent below the picture; a strike crosses the picture and needs no room.
    [Fact]
    public void SaveAsPdf_OnlyAnUnderlinedPictureKeepsTheFontDescent() {
        double plain = PictureLineAdvance("", 240);
        Assert.InRange(PictureLineAdvance("<w:rPr><w:u w:val=\"single\"/></w:rPr>", 240) - plain, 1.5D, 4D);
        Assert.Equal(plain, PictureLineAdvance("<w:rPr><w:strike/></w:rPr>", 240), 0.1D);
    }
}
