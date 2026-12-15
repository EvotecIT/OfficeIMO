using OfficeIMO.Html;
using OfficeIMO.Html.Pdf;
using PdfCore = OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests;

public sealed class HtmlPdfNestedPageSetupTests {
    [Fact]
    public void ToPdf_RejectsNestedPdfPageSetupInsteadOfIgnoringIt() {
        HtmlConversionDocument document = HtmlConversionDocument.Parse("<p>Page setup</p>");
        var sized = new HtmlPdfExportOptions();
        sized.PdfOptions.PageSetup.Size = global::OfficeIMO.OfficePageSizes.A5;
        var margined = new HtmlPdfExportOptions();
        margined.PdfOptions.PageSetup.Margins.Top = OfficeLength.Points(10);

        Assert.Throws<ArgumentException>(() => document.ToPdf(sized));
        Assert.Throws<ArgumentException>(() => document.ToPdf(margined));
    }
}
