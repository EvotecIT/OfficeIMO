using OfficeIMO.Pdf;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class PowerPointPdfNestedPageSetupTests {
    [Fact]
    public void ToPdf_NotesPagesUseNestedPdfPageSize() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTitle("A4 notes");
        var pdfOptions = new PdfCreateOptions();
        pdfOptions.PageSetup.Size = OfficePageSizes.A4;

        byte[] bytes = presentation.ToPdf(new PowerPointPdfExportOptions {
            PageLayout = PowerPointPdfPageLayout.NotesPages, PdfOptions = pdfOptions
        }).ToBytes(new PdfSaveOptions { LossPolicy = OfficeIMO.OfficeLossPolicy.Report });

        (double width, double height) = PdfReadDocument.Open(bytes).Pages[0].GetPageSizeInPoints();
        Assert.Equal(OfficePageSizes.A4.Width.ToPoints(), width, 1);
        Assert.Equal(OfficePageSizes.A4.Height.ToPoints(), height, 1);
    }

    [Fact]
    public void ToPdf_RejectsNestedPageSetupThatSlidePagesCannotUse() {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide();
        var sized = new PdfCreateOptions();
        sized.PageSetup.Size = OfficePageSizes.A4;
        var margined = new PdfCreateOptions();
        margined.PageSetup.Margins.Left = OfficeLength.Points(36);

        Assert.Throws<ArgumentException>(() => presentation.ToPdf(new PowerPointPdfExportOptions { PdfOptions = sized }));
        Assert.Throws<ArgumentException>(() => presentation.ToPdf(new PowerPointPdfExportOptions {
            PageLayout = PowerPointPdfPageLayout.Handouts, PdfOptions = margined
        }));
    }

    [Theory]
    [InlineData(PowerPointPdfPageLayout.NotesPages)]
    [InlineData(PowerPointPdfPageLayout.Handouts)]
    public void ToPdf_RejectsANestedPageSizeTooSmallForTheLayout(PowerPointPdfPageLayout layout) {
        using PowerPointDocument presentation = PowerPointDocument.Create();
        presentation.AddSlide().AddTitle("Small");
        var pdfOptions = new PdfCreateOptions();
        pdfOptions.PageSetup.Size = new OfficePageSize(OfficeLength.Points(288), OfficeLength.Points(144));

        Assert.Throws<ArgumentException>(() => presentation.ToPdf(new PowerPointPdfExportOptions {
            PageLayout = layout, PdfOptions = pdfOptions
        }));
    }
}
