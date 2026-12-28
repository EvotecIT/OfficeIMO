using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.OpenXml;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace OfficeIMO.Tests;

// Fields, lists and lines whose content or place depends on where the text around them stands.
public sealed partial class WordPdfWordLayoutTests {
    // The compatibility option draws the rule under the spaces that end a paragraph or stand before a line break.
    [Theory]
    [InlineData("", true)]
    [InlineData("", false)]
    [InlineData("<w:br/>", true)]
    [InlineData("<w:br/>", false)]
    public void SaveAsPdf_UnderlineCoversEndingSpacesOnlyWithTheCompatibilityOption(string after, bool option) {
        using WordDocument document = Load("<w:p><w:r><w:rPr><w:u w:val=\"single\"/></w:rPr><w:t xml:space=\"preserve\">TEXT          </w:t>" + after + "</w:r></w:p>");
        WordPartXml.EditSettings(document, settings => {
            W.Compatibility compatibility = settings.GetFirstChild<W.Compatibility>() ?? settings.AppendChild(new W.Compatibility());
            if (option) compatibility.PrependChild(new W.UnderlineTrailingSpaces());
        });
        using PdfPigDocument pdf = Export(document);
        var page = pdf.GetPage(1);
        double end = Assert.Single(page.GetWords()).BoundingBox.Right;
        double rule = page.Paths.Select(path => path.GetBoundingRectangle()).Where(box => box != null).Max(box => box!.Value.Right);
        if (option) Assert.InRange(rule - end, 15D, 60D);
        else Assert.InRange(rule - end, -1D, 1D);
    }
}
