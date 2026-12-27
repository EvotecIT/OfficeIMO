using OfficeIMO.Pdf;
using OfficeIMO.TestAssets;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// What the objects, marks and moved text of a line do to its height, and paragraphs placed in frames.
public sealed partial class WordPdfWordLayoutTests {
    // A content control bound to a property shows its tracked text as typed, not the value of the property.
    [Theory]
    [InlineData("ins", "t")]
    [InlineData("del", "delText")]
    public void SaveAsPdf_TrackedTextInABoundControlIsShown(string change, string text) {
        using WordDocument document = Load("<w:p><w:sdt><w:sdtPr><w:alias w:val=\"Title\"/><w:dataBinding w:xpath=\"/ns1:coreProperties[1]/ns0:title[1]\" w:storeItemID=\"{6C3C8BC8-F283-45AE-878A-BAB7291924A1}\"/></w:sdtPr><w:sdtContent>" +
            $"<w:{change} w:id=\"9\" w:author=\"A\" w:date=\"2026-01-01T00:00:00Z\"><w:r><w:{text}>Typed</w:{text}></w:r></w:{change}></w:sdtContent></w:sdt></w:p>");
        document.Properties.Title = "Property";
        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf(new WordPdfExportOptions { IncludePageNumbers = false, Markup = WordPdfMarkupView.Inline })
            .ToBytes(new PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));
        Assert.Equal(new[] { "Typed" }, pdf.GetPage(1).GetWords().Select(word => word.Text));
    }
}
