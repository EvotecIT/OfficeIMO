using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// Styles that paragraphs name.
public sealed partial class WordPdfWordLayoutTests {
    // A paragraph that names a style which is not a paragraph style takes the default paragraph style.
    [Fact]
    public void SaveAsPdf_ParagraphNamingACharacterStyleTakesTheDefaultParagraphStyle() {
        const string styles = "<w:style w:type=\"paragraph\" w:default=\"1\" w:styleId=\"Base\"><w:name w:val=\"Base\"/><w:rPr><w:sz w:val=\"40\"/></w:rPr></w:style>" +
            "<w:style w:type=\"character\" w:customStyle=\"1\" w:styleId=\"OnlyCharacters\"><w:name w:val=\"Only Characters\"/></w:style>";
        using PdfPigDocument pdf = Render(Paragraph("NAMED", 240).Replace("<w:pPr>", "<w:pPr><w:pStyle w:val=\"OnlyCharacters\"/>") +
            Paragraph("PLAIN", 240), styles: styles);
        double Size(string text) => Assert.Single(pdf.GetPage(1).GetWords(), word => word.Text == text).Letters[0].PointSize;
        Assert.Equal(20D, Size("PLAIN"), 0.1D);
        Assert.Equal(20D, Size("NAMED"), 0.1D);
    }
}
