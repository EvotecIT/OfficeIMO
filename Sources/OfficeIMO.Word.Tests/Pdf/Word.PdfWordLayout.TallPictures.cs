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
}
