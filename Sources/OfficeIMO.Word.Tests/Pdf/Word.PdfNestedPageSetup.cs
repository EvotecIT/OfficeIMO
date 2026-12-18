using OfficeIMO.Pdf;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public partial class Word {
    [Fact]
    public void SaveAsPdf_UsesNestedPdfPageSetupWhenWordPageSetupIsUnset() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("Nested page setup");
        var pdfOptions = new PdfCreateOptions();
        pdfOptions.PageSetup.Size = OfficePageSizes.A5;

        PdfReadDocument pdf = PdfReadDocument.Open(document.ToPdf(new WordPdfExportOptions { PdfOptions = pdfOptions }).ToBytes());

        (double width, double height) = pdf.Pages[0].GetPageSizeInPoints();
        Assert.Equal(OfficePageSizes.A5.Width.ToPoints(), width, 1);
        Assert.Equal(OfficePageSizes.A5.Height.ToPoints(), height, 1);
    }
}
