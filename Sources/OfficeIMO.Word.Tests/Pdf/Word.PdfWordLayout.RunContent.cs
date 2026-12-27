using OfficeIMO.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Content and formatting of single runs.
public sealed partial class WordPdfWordLayoutTests {
    private const string PlainArial = "<w:rFonts w:ascii=\"Arial\" w:hAnsi=\"Arial\" w:cs=\"Arial\"/>";

    // A header with a page number is written in one piece, which used to leave these characters out.
    [Fact]
    public void SaveAsPdf_HeaderWithAPageNumberKeepsSymbolsHyphensAndLineEnds() {
        string Run(string content) => $"<w:r><w:rPr>{PlainArial}<w:sz w:val=\"24\"/></w:rPr>{content}</w:r>";
        using PdfPigDocument pdf = Render("<w:p><w:r><w:t>BODY</w:t></w:r></w:p>", header: "<w:p>" + Run("<w:t>A</w:t><w:noBreakHyphen/><w:t>B</w:t>") +
            Run("<w:sym w:font=\"Arial\" w:char=\"00A9\"/>") + Run("<w:t>C</w:t><w:cr/><w:t>D</w:t>") + Run("<w:fldChar w:fldCharType=\"begin\"/>") +
            Run("<w:instrText> PAGE </w:instrText>") + Run("<w:fldChar w:fldCharType=\"separate\"/>") + Run("<w:t>7</w:t>") + Run("<w:fldChar w:fldCharType=\"end\"/>") + "</w:p>");
        var header = pdf.GetPage(1).Letters.Take(7).ToArray();
        Assert.Equal("AB\u00A9CD1", string.Concat(header.Select(letter => letter.Value)).Replace("\u2011", "").Replace("-", ""));
        Assert.All(header.Take(5), letter => Assert.Equal(header[0].StartBaseLine.Y, letter.StartBaseLine.Y, 2));
        Assert.Equal(header[0].StartBaseLine.X, header[5].StartBaseLine.X, 1);
        Assert.True(header[5].StartBaseLine.Y < header[0].StartBaseLine.Y - 10D);
    }

    // A quotation mark typed in a right-to-left run takes the complex-script font, which its style can set.
    [Fact]
    public void SaveAsPdf_RightToLeftRunTakesTheComplexScriptFontOfItsStyle() {
        using PdfPigDocument pdf = Render("<w:p><w:pPr><w:pStyle w:val=\"Quoted\"/></w:pPr><w:r><w:rPr><w:rtl/></w:rPr><w:t>\u201C</w:t></w:r></w:p>",
            styles: "<w:style w:type=\"paragraph\" w:styleId=\"Quoted\"><w:name w:val=\"Quoted\"/><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:cs=\"Arial\"/></w:rPr></w:style>");
        Assert.Contains("Arial", Assert.Single(pdf.GetPage(1).Letters).FontName, StringComparison.Ordinal);
    }
}
