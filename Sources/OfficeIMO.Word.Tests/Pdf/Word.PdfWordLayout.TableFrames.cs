using OfficeIMO.Word;
using UglyToad.PdfPig.Content;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Frames and the rows they take out of a table, and what tables keep over a page end. The text area is 523.3 points wide
// and runs from 36 to 805.9 points below the page's top.
public sealed partial class WordPdfWordLayoutTests {
    private static string PageFrame(double top, double width = 0D, string wrap = "around") =>
        $"<w:framePr {(width > 0D ? $"w:w=\"{Twips(width)}\" " : null)}w:hSpace=\"180\" w:wrap=\"{wrap}\" w:vAnchor=\"page\" w:hAnchor=\"margin\" w:y=\"{Twips(top)}\"/>";

    private static string Framed(string name, int count, string frame) =>
        string.Concat(Enumerable.Range(1, count).Select(line => FramedParagraph(name + line, frame)));

    private static string FramedRows(string name, int count, double width, string frame) =>
        string.Concat(Enumerable.Range(1, count).Select(row => Row(Cell(width, FramedParagraph(name + row, frame)))));

    private static double Left(Page page, string text) =>
        Assert.Single(page.GetWords(), word => word.Text == text).Letters[0].StartBaseLine.X;

    // Word keeps a frame on one page, from its top when it is taller. What does not fit there is not continued on the next one.
    [Fact]
    public void SaveAsPdf_FrameTallerThanThePageDoesNotContinueOnTheNextOne() {
        using PdfPigDocument pdf = Render(Framed("F", 200, PageFrame(36D, 200D)) + Exact("END", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.InRange(Below(page, "F1"), 0D, 15D);
        Assert.Contains(page.GetWords(), word => word.Text == "END");
    }

    // The lines before a frame stand above and below it.
    [Theory]
    [InlineData(WordCompatibilityMode.Word2010)]
    [InlineData(WordCompatibilityMode.Word2013)]
    public void SaveAsPdf_EarlierLinesKeepClearOfAFrame(WordCompatibilityMode mode) {
        string framed = Framed("F", 5, PageFrame(140D, 523D));
        using PdfPigDocument pdf = RenderIn(mode, Lines("T", 12) + framed + Exact("END", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.True(Below(page, "T5") < 140D);
        Assert.InRange(Below(page, "F1"), 140D, 160D);
        Assert.InRange(Below(page, "T6"), 200D, 222D);
        Assert.Equal(140D, Below(page, "END") - Below(page, "T6"), 0.2D);
    }

    // Without a width of its own, a frame around one paragraph is as wide as its text and one around more as the text area.
    [Theory]
    [InlineData(1, true)]
    [InlineData(2, false)]
    public void SaveAsPdf_FrameAroundSeveralParagraphsTakesTheWholeWidth(int count, bool beside) {
        using PdfPigDocument pdf = Render(Framed("F", count, PageFrame(36D)) + Exact("END", 12D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.Equal(beside, Left(page, "END") > Left(page, "F1") + 10D);
        Assert.Equal(!beside, Below(page, "END") > Below(page, "F" + count) + 5D);
    }

    // A heading keeps its frame, so the text runs beside it and the heading stands at the frame's place.
    [Fact]
    public void SaveAsPdf_FramedHeadingStandsAtItsPlaceOnThePage() {
        string heading = FramedParagraph("HEADING", "<w:keepNext/><w:keepLines/>" + PageFrame(300D, 200D)).Replace("</w:pPr>", "<w:outlineLvl w:val=\"0\"/></w:pPr>");
        using PdfPigDocument pdf = Render(Exact("TOP", 20D) + heading + Exact("END", 20D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.InRange(Below(page, "HEADING"), 300D, 315D);
        Assert.Equal(20D, Below(page, "END") - Below(page, "TOP"), 0.2D);
    }

    // Before Word 2013 layout, text goes beside a frame only where an inch is free. A floating table has no such limit.
    [Theory]
    [InlineData(60D, true, WordCompatibilityMode.Word2010, true)]
    [InlineData(75D, true, WordCompatibilityMode.Word2010, false)]
    [InlineData(60D, true, WordCompatibilityMode.Word2013, false)]
    [InlineData(60D, false, WordCompatibilityMode.Word2010, false)]
    public void SaveAsPdf_OlderLayoutLeavesTheNarrowRoomBesideAFrameEmpty(double free, bool frame, WordCompatibilityMode mode, bool below) {
        double width = 523.3D - 9D - free;
        string floating = frame ? FramedParagraph("FLOAT", PageFrame(36D, width))
            : Table(width, Row(Cell(width, Exact("FLOAT", 12D))), "<w:tblpPr w:leftFromText=\"180\" w:rightFromText=\"180\" w:vertAnchor=\"page\" w:horzAnchor=\"margin\" w:tblpY=\"720\"/>");
        using PdfPigDocument pdf = RenderIn(mode, floating + Exact("END", 12D));
        Page page = Assert.Single(pdf.GetPages());
        Assert.Equal(below, Below(page, "END") > Below(page, "FLOAT") + 5D);
        Assert.Equal(!below, Left(page, "END") > 300D);
    }

    // The rows that a frame takes out of a table stay together at their place on the page. They have less room below their
    // place in the text than they need, but the text moves below them.
    [Fact]
    public void SaveAsPdf_OlderLayoutKeepsFramedRowsTogetherOnTheirPage() {
        using PdfPigDocument pdf = RenderIn(WordCompatibilityMode.Word2010, Lines("T", 20) +
            Table(523D, FramedRows("F", 30, 523D, PageFrame(36D, 523D))) + Exact("END", 12D));
        Assert.Equal((1, 1, 1), (PageOf(pdf, "F1"), PageOf(pdf, "F30"), PageOf(pdf, "T1")));
        Assert.True(Below(pdf.GetPage(1), "T1") > Below(pdf.GetPage(1), "F30"));
    }
}
