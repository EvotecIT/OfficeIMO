using System.Globalization;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using Xunit;

namespace OfficeIMO.Tests;

// Expected positions follow Microsoft Word 16 PDF exports of documents with the same markup.
public partial class Word {
    [Fact]
    public void SaveAsPdf_HeadingWithNegativeIndentsReachesIntoTheMargins() {
        using PdfPigDocument pdf = RenderTextFlow(
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:left=\"-400\"/></w:pPr><w:r><w:t>Opening</w:t></w:r></w:p>" +
            "<w:p><w:pPr><w:pStyle w:val=\"Heading1\"/><w:ind w:right=\"-600\"/><w:jc w:val=\"right\"/></w:pPr><w:r><w:t>Closing</w:t></w:r></w:p>",
            string.Format(TextFlowDefaults, string.Empty) + "<w:style w:type=\"paragraph\" w:styleId=\"Heading1\"><w:name w:val=\"heading 1\"/><w:pPr><w:outlineLvl w:val=\"0\"/></w:pPr></w:style>");
        Assert.Equal(72D - 20D, TextFlowWord(pdf, "Opening").X, 1);
        Assert.Equal(595.3D - 72D + 30D, pdf.GetPage(1).Letters.Last(letter => letter.Value == "g").EndBaseLine.X, 0);
    }
}
