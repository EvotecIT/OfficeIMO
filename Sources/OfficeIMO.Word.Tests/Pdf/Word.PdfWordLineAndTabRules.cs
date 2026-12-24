using System.Globalization;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Expected positions follow Microsoft Word 16 PDF exports of documents with the same markup.
public partial class Word {
    [Theory]
    // Default stops stand half an inch apart from the margin, not from the paragraph's own indent.
    [InlineData("<w:ind w:left=\"360\"/>", 36D)]
    [InlineData("<w:ind w:left=\"1000\" w:firstLine=\"100\"/>", 72D)]
    // Text left of the margin reaches the margin first, unless it is there already.
    [InlineData("<w:ind w:left=\"-400\"/>", 0D)]
    [InlineData("<w:ind w:left=\"-3\"/>", 36D)]
    public void SaveAsPdf_DefaultTabStopsCountFromTheMargin(string indent, double expected) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:pPr>{indent}</w:pPr><w:r><w:tab/><w:t>Stop</w:t></w:r></w:p>", string.Format(TextFlowDefaults, string.Empty));
        Assert.Equal(72D + expected, TextFlowWord(pdf, "Stop").X, 1);
    }

    // The spaces take up the rest of the line, so both tabs stand on the next one.
    [Theory]
    [InlineData("")]
    [InlineData("<w:tab/>")]
    public void SaveAsPdf_TabAfterSpacesPastTheLineEndStartsTheNextLine(string beforeSpaces) {
        using PdfPigDocument pdf = RenderTextFlow(
            $"<w:p><w:r><w:t>Start</w:t>{beforeSpaces}<w:t xml:space=\"preserve\">{new string(' ', 170)}</w:t><w:tab/><w:tab/><w:t>Next</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty));
        Assert.True(TextFlowWord(pdf, "Start").Y > TextFlowWord(pdf, "Next").Y + 5D);
        Assert.Equal(72D + 72D, TextFlowWord(pdf, "Next").X, 1);
    }

    [Fact]
    public void SaveAsPdf_HeadingWithNegativeIndentsReachesIntoTheMargins() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:left=\"-400\"/></w:pPr><w:r><w:t>Opening</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:right=\"-600\"/><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>");
        Assert.Equal(72D - 20D, TextFlowWord(pdf, "Opening").X, 1);
        Assert.Equal(595.3D - 72D + 30D, pdf.GetPage(1).Letters.Last(letter => letter.Value == "g").EndBaseLine.X, 0);
    }

    [Fact]
    public void SaveAsPdf_TabLeadersAlignFromLineToLine() {
        string Entry(string text) => $"<w:p><w:pPr><w:tabs><w:tab w:val=\"right\" w:leader=\"dot\" w:pos=\"9000\"/></w:tabs></w:pPr><w:r><w:t>{text}</w:t><w:tab/><w:t>1</w:t></w:r></w:p>";
        using PdfPigDocument pdf = RenderTextFlow(Entry("Mill") + Entry("Remarks"), string.Format(TextFlowDefaults, string.Empty));
        var dots = pdf.GetPage(1).Letters.Where(letter => letter.Value == ".").ToList();
        double advance = dots[1].StartBaseLine.X - dots[0].StartBaseLine.X;
        // Every dot stands a whole number of dots from the left edge of the page.
        Assert.All(dots, dot => Assert.Equal(0D, Math.IEEERemainder(dot.StartBaseLine.X, advance), 1));
        double lastEnd = dots.Max(dot => dot.EndBaseLine.X);
        Assert.InRange(pdf.GetPage(1).Letters.First(letter => letter.Value == "1").StartBaseLine.X - lastEnd, 0D, advance);
    }
}
