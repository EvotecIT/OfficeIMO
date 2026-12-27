using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // A wrapped picture as large as the page leaves its own paragraph no line, so Word starts the next page with the
    // paragraph and its picture. Since Word 2013 the picture then starts at the top margin, even where its end leaves the page. It never
    // passes the sides of the page, and the text after it goes on a further page.
    [Fact]
    public void SaveAsPdf_PageSizedWrappedPictureTakesItsParagraphToTheNextPage() {
        using WordDocument document = WordDocument.Create();
        document.AddParagraph("BEFORE");
        double pageWidth = document.Sections[0].PageSetup.Size.Width!.Value.ToPoints();
        double pageHeight = document.Sections[0].PageSetup.Size.Height!.Value.ToPoints();
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
        WordImage image = document.AddParagraph().AddImage(source, OfficeLength.Points(pageWidth), OfficeLength.Points(pageHeight - 40D),
            new WordImageOptions { FileName = "page.png", Wrapping = WordTextWrapping.Square });
        image.HorizontalPositionRelativeFrom = WordHorizontalRelativePosition.Page;
        image.HorizontalPositionOffset = OfficeLength.Points(13D);
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
        image.VerticalPositionOffset = OfficeLength.Points(-90D);
        document.AddParagraph("AFTER");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.Equal(3, pdf.NumberOfPages);
        Assert.Empty(pdf.GetPage(1).GetImages());
        var bounds = Assert.Single(pdf.GetPage(2).GetImages()).BoundingBox;
        Assert.Equal(pageHeight - 72D, bounds.Top, 1);
        Assert.Equal(0D, bounds.Left, 1);
        Assert.Contains(pdf.GetPage(3).GetWords(), word => word.Text == "AFTER");
    }

    // A header picture keeps its distance from its paragraph even where that takes it above the page.
    [Fact]
    public void SaveAsPdf_WrappedHeaderPictureCanRiseAboveThePage() {
        using WordDocument document = WordDocument.Create();
        var page = document.Sections[0].PageSetup;
        page.Margins.HeaderDistance = OfficeLength.Points(10D);
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
        WordImage image = page.Header.AddParagraph().AddImage(source, OfficeLength.Points(80D), OfficeLength.Points(60D),
            new WordImageOptions { FileName = "header.png", Wrapping = WordTextWrapping.Square });
        image.VerticalPositionRelativeFrom = WordVerticalRelativePosition.Paragraph;
        image.VerticalPositionOffset = OfficeLength.Points(-30D);
        document.AddParagraph("BODY");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes(new OfficeIMO.Pdf.PdfSaveOptions { LossPolicy = OfficeLossPolicy.Report }));

        Assert.True(Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox.Top > page.Size.Height!.Value.ToPoints() + 5D);
    }
}
