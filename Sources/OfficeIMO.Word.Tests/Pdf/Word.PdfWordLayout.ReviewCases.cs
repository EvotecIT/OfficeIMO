using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Content that stands where two layout rules meet.
public sealed partial class WordPdfWordLayoutTests {
    // The section break starts the page the bookmark after the page break belongs to.
    [Fact]
    public void SaveAsPdf_BookmarkBehindTheLastPageBreakOfASectionPointsToTheNextSection() {
        byte[] bytes = RenderBytes(
            "<w:p><w:pPr><w:sectPr><w:pgSz w:w=\"12240\" w:h=\"15840\"/></w:sectPr></w:pPr><w:r><w:t>FIRST</w:t></w:r>" +
            "<w:r><w:br w:type=\"page\"/></w:r><w:bookmarkStart w:id=\"1\" w:name=\"Target\"/><w:bookmarkEnd w:id=\"1\"/></w:p>" +
            Paragraph("NEXT", 240) + "<w:p><w:hyperlink w:anchor=\"Target\"><w:r><w:t>LINK</w:t></w:r></w:hyperlink></w:p>");
        using PdfPigDocument pdf = PdfPigDocument.Open(bytes);
        Assert.Equal(2, pdf.NumberOfPages);
        Assert.Equal(2, Assert.Single(PdfDocument.Load(bytes).Inspect().NamedDestinations, target => target.Name == "Target").PageNumber);
    }

    // Word for Windows hangs the balloon from the end of the comment's text only.
    [Fact]
    public void SaveAsPdf_BalloonOfACommentOverTwoPagesIsDrawnOnce() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph(string.Join(" ", Enumerable.Repeat("reviewed", 900))).AddComment("Check", "Anna Smith", "AS");
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { WordEdition = WordPdfWordEdition.WordForWindows })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.True(pdf.NumberOfPages > 1);
        int[] pages = pdf.GetPages().Where(page => page.GetWords().Any(word => word.Text == "[AS1]:")).Select(page => page.Number).ToArray();
        Assert.Equal(new[] { pdf.NumberOfPages }, pages);
    }

    [Fact]
    public void SaveAsPdf_FloatingTextBoxAloneInACellIsDrawnOnce() {
        const string cell = "<w:tc><w:tcPr><w:tcW w:w=\"8000\" w:type=\"dxa\"/></w:tcPr><w:p><w:r>";
        using PdfPigDocument pdf = Render("<w:tbl><w:tblPr><w:tblW w:w=\"8000\" w:type=\"dxa\"/></w:tblPr><w:tblGrid><w:gridCol w:w=\"8000\"/></w:tblGrid><w:tr>" +
            cell + AnchoredShape(5, 0, 40D, "FFFF00", Paragraph("BOXED", 240), "t") + "</w:r></w:p></w:tc></w:tr></w:tbl>" + Paragraph("AFTER", 240));
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "BOXED");
    }

    // A group wider than the text is not squeezed into the line.
    [Theory]
    [InlineData(100D)]
    [InlineData(560D)]
    public void SaveAsPdf_InlineTextStaysBesideAGroup(double width) {
        string shape = $"<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm>" +
            "<a:prstGeom prst=\"rect\"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val=\"00FF00\"/></a:solidFill></wps:spPr><wps:bodyPr/></wps:wsp>";
        string group = Inline(0D, "<a:graphic><a:graphicData uri=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:wgp xmlns:wpg=\"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup\"><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm>" +
            $"<a:off x=\"0\" y=\"0\"/><a:ext cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"/><a:chOff x=\"0\" y=\"0\"/><a:chExt cx=\"{Emus(width)}\" cy=\"{Emus(BoxHeight)}\"/></a:xfrm></wpg:grpSpPr>" +
            shape + "</wpg:wgp></a:graphicData></a:graphic>", width);
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t>TEXT</w:t></w:r><w:r>" + group + "</w:r></w:p>");
        var painted = pdf.GetPage(1).Paths.Select(path => path.GetBoundingRectangle()).Where(box => box.HasValue).Max(box => box!.Value.Width);
        Assert.Equal(width, painted, 0);
        Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == "TEXT");
    }
}
