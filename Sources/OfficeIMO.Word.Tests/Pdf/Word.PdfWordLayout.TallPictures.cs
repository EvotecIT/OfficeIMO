using OfficeIMO.Word;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public sealed partial class WordPdfWordLayoutTests {
    // The paragraph starts at 636 points and the text area ends at 805.9. Since Word 2013 layout a wrapped picture that would run past
    // it is raised as far as the end of its line at 656 points. If that is not enough, the paragraph goes to the next page with it.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2013, 160D, 0D, 1, 636D, 1)]
    [InlineData(WordCompatibilityMode.Word2013, 140D, 60D, 1, 665.9D, 1)]
    [InlineData(WordCompatibilityMode.Word2013, 180D, 0D, 2, 36D, 2)]
    [InlineData(WordCompatibilityMode.Word2013, 160D, 60D, 2, 96D, 2)]
    // No page can hold this one. It has a page of its own with its line.
    [InlineData(WordCompatibilityMode.Word2013, 800D, 0D, 2, 36D, 3)]
    [InlineData(WordCompatibilityMode.Word2010, 180D, 0D, 1, 636D, 1)]
    public void SaveAsPdf_WrappedPictureWithoutRoomTakesItsParagraphToTheNextPage(WordCompatibilityMode mode, double height, double offset,
        int page, double top, int next) {
        string picture = $"<w:r>{AnchoredPicture(100D, height, 0D, offset, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)}</w:r>";
        using PdfPigDocument pdf = RenderIn(mode, Exact("TOP", 600D) + Exact("ANCHOR", 20D, content: picture) + Exact("NEXT", 20D));
        Assert.Equal((page, next), (PageOf(pdf, "ANCHOR"), PageOf(pdf, "NEXT")));
        var drawn = Assert.Single(pdf.GetPage(page).GetImages()).BoundingBox;
        Assert.Equal(top, PageHeight - drawn.Top, .2D);
        Assert.Equal(height, drawn.Height, .2D);
    }

    // The first line shares its page with the picture only. The rest of its paragraph and the next one go on together on the page after it.
    [Theory]
    [InlineData("")]
    [InlineData("<w:pStyle w:val=\"Heading1\"/>")]
    public void SaveAsPdf_LinesAfterAPictureWithAPageOfItsOwnGoOnTogether(string style) {
        string picture = $"<w:r>{AnchoredPicture(100D, 800D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)}</w:r>";
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Exact("TOP", 600D) + "<w:p><w:pPr>" + style +
            "<w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" + picture + "<w:r><w:t>ANCHOR</w:t><w:br/><w:t>SECOND</w:t></w:r></w:p>" + Exact("NEXT", 20D));
        Assert.Equal((2, 3, 3), (PageOf(pdf, "ANCHOR"), PageOf(pdf, "SECOND"), PageOf(pdf, "NEXT")));
    }

    // A footnote in that line does not make room for a second one.
    [Theory]
    [InlineData("")]
    [InlineData("<w:pStyle w:val=\"Heading1\"/><w:keepNext w:val=\"0\"/>")]
    public void SaveAsPdf_LineWithAFootnoteSharesThePageOfItsPictureWithNoOtherLine(string style) {
        string picture = $"<w:r>{AnchoredPicture(100D, 800D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)}</w:r>";
        using WordDocument document = Load("<w:p><w:pPr>" + style + "<w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" + picture + "<w:r><w:t>ANCHOR</w:t></w:r></w:p>");
        document.CompatibilitySettings.CompatibilityMode = WordCompatibilityMode.Word2013;
        document.Paragraphs[0].AddFootnote("NOTE");
        document.Paragraphs[document.Paragraphs.Count - 1].AddBreak();
        document.Paragraphs[document.Paragraphs.Count - 1].AddText("SECOND");
        using PdfPigDocument pdf = Export(document);
        Assert.Equal((1, 1, 2), (PageOf(pdf, "ANCHOR"), PageOf(pdf, "NOTE"), PageOf(pdf, "SECOND")));
    }
}
