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

    // The panel of a shaded or bordered paragraph opens on the page of the picture and closes below the line, 24 points down with a border.
    [Theory]
    [InlineData("", false, 760D)]
    [InlineData("", false, 800D)]
    [InlineData("", true, 760D)]
    [InlineData("", true, 800D)]
    [InlineData("<w:pStyle w:val=\"Heading1\"/>", false, 800D)]
    [InlineData("<w:pStyle w:val=\"Heading1\"/>", true, 800D)]
    [InlineData("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", false, 800D)]
    public void SaveAsPdf_PanelWithATallWrappedPictureClosesBelowItsLine(string style, bool border, double height) {
        string picture = $"<w:r>{AnchoredPicture(100D, height, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)}</w:r>";
        string borders = border ? "<w:pBdr>" + string.Concat(new[] { "top", "left", "bottom", "right" }.Select(side =>
            $"<w:{side} w:val=\"single\" w:sz=\"8\" w:space=\"1\" w:color=\"000000\"/>")) + "</w:pBdr>" : "";
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Exact("TOP", 600D) + "<w:p><w:pPr>" + style + borders +
            "<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/><w:spacing w:before=\"0\" w:after=\"0\" w:line=\"400\" w:lineRule=\"exact\"/></w:pPr>" +
            picture + "<w:r><w:t>ANCHOR</w:t></w:r></w:p>" + Exact("NEXT", 20D));
        Assert.Equal((2, height > 770D ? 3 : 2), (PageOf(pdf, "ANCHOR"), PageOf(pdf, "NEXT")));
        Assert.Empty(Painted(pdf, 1, 1D, 1D, 0D));
        Assert.Equal(border ? 24D : 20D, Painted(pdf, 2, 1D, 1D, 0D).Sum(area => area.Height), .5D);
    }

    // The picture counts for a paragraph of several lines too, so no strip of its panel is left on the page before.
    [Fact]
    public void SaveAsPdf_PanelOfSeveralLinesOpensOnThePageOfItsTallPicture() {
        string picture = $"<w:r>{AnchoredPicture(100D, 800D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)}</w:r>";
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Exact("TOP", 600D) +
            "<w:p><w:pPr><w:pBdr><w:top w:val=\"single\" w:sz=\"8\" w:space=\"4\" w:color=\"000000\"/></w:pBdr><w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/>" +
            "<w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" + picture + "<w:r><w:t>ANCHOR</w:t><w:br/><w:t>SECOND</w:t></w:r></w:p>");
        Assert.Equal((2, 3), (PageOf(pdf, "ANCHOR"), PageOf(pdf, "SECOND")));
        Assert.Empty(Painted(pdf, 1, 1D, 1D, 0D));
    }

    // A heading whose line holds a picture taller than the page has a page of its own, as another paragraph has.
    [Theory]
    [InlineData("")]
    [InlineData("<w:shd w:val=\"clear\" w:color=\"auto\" w:fill=\"FFFF00\"/>")]
    public void SaveAsPdf_HeadingWithAPictureTallerThanThePageHasItsOwnPage(string shade) {
        string picture = InlinePicture(0D).Replace($"cy=\"{Emus(BoxHeight)}\"", $"cy=\"{Emus(800D)}\"");
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2013, Exact("TOP", 600D) + "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/>" + shade +
            "<w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr><w:r>" + picture + "</w:r><w:r><w:t>ANCHOR</w:t></w:r></w:p>" + Exact("NEXT", 20D));
        Assert.Equal((2, 3), (PageOf(pdf, "ANCHOR"), PageOf(pdf, "NEXT")));
        Assert.Equal(36D, PageHeight - Assert.Single(pdf.GetPage(2).GetImages()).BoundingBox.Top, .2D);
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

    // In columns such a picture ends the page as well, with a line at the top of the column that holds its anchor.
    [Theory]
    [InlineData("", 0D)]
    [InlineData("", 600D)]
    [InlineData("<w:pStyle w:val=\"Heading1\"/>", 0D)]
    [InlineData("<w:pStyle w:val=\"Heading1\"/>", 600D)]
    [InlineData("<w:numPr><w:ilvl w:val=\"0\"/><w:numId w:val=\"1\"/></w:numPr>", 0D)]
    public void SaveAsPdf_PictureTallerThanItsColumnLeavesTheOtherColumnsEmpty(string style, double above) {
        string picture = $"<w:r>{AnchoredPicture(100D, 800D, 0D, 0D, "<wp:wrapSquare wrapText=\"bothSides\"/>", 0)}</w:r>";
        string Anchor(string text) => (above > 0D ? Exact("TOP", above) : null) + "<w:p><w:pPr>" + style + "<w:spacing w:before=\"0\" w:after=\"0\"/></w:pPr>" + picture +
            "<w:r><w:t>ANCHOR</w:t>" + text + "</w:r></w:p>" + Exact("NEXT", 20D) + "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/>" +
            "<w:pgMar w:top=\"720\" w:right=\"720\" w:bottom=\"720\" w:left=\"720\" w:header=\"400\" w:footer=\"400\" w:gutter=\"0\"/><w:cols w:num=\"2\" w:space=\"400\"/></w:sectPr></w:pPr></w:p>";
        int page = above > 0D ? 2 : 1;
        using PdfPigDocument one = RenderIn(WordCompatibilityMode.Word2013, Anchor(string.Empty)),
            two = RenderIn(WordCompatibilityMode.Word2013, Anchor("<w:br/><w:t>SECOND</w:t>"));
        Assert.Equal((page, page + 1), (PageOf(one, "ANCHOR"), PageOf(one, "NEXT")));
        Assert.Equal((page, page + 1, page + 1), (PageOf(two, "ANCHOR"), PageOf(two, "SECOND"), PageOf(two, "NEXT")));
    }
}
