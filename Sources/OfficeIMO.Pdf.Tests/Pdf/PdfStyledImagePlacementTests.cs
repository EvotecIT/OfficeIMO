using OfficeIMO.Drawing;
using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfStyledImagePlacementTests {
    [Theory]
    [InlineData("inline")]
    [InlineData("flow")]
    [InlineData("header")]
    [InlineData("footer")]
    [InlineData("canvas")]
    public void ImageStyleSnapshotRetainsCropRotationAndMirrorsAcrossPlacementOwners(string path) {
        byte[] source = PdfPngTestImages.CreateRgbPng(4, 2);
        var style = new PdfImageStyle { Fit = OfficeImageFit.Stretch,
            Crop = new OfficeImageSourceCrop(.25D, .125D, .125D, .25D),
            Rotation = -90D, HorizontalFlip = true, AltText = "Mirrored crop" };
        PdfDocument document = PdfDocument.Create(new PdfCreateOptions { PageSetup = {
            Size = new OfficePageSize(global::OfficeIMO.OfficeLength.Points(300), global::OfficeIMO.OfficeLength.Points(300)),
            Margins = { Left = global::OfficeIMO.OfficeLength.Points(40), Right = global::OfficeIMO.OfficeLength.Points(40), Top = global::OfficeIMO.OfficeLength.Points(90), Bottom = global::OfficeIMO.OfficeLength.Points(90) }
        } });
        if (path == "inline") document.Paragraph(paragraph => paragraph.AddInline(new PdfInlineImage(source, global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), style, global::OfficeIMO.OfficeLength.Points(0))));
        else if (path == "flow") document.Image(source, 60, 30, style: style);
        else if (path == "canvas") document.Canvas(canvas => canvas.Image(source, global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(100), global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), style));
        else {
            var image = new PdfHeaderFooterImage(source, global::OfficeIMO.OfficeLength.Points(60), global::OfficeIMO.OfficeLength.Points(30), style);
            document.Compose(compose => compose.Page(page => {
                if (path == "header") page.Header(header => header.Image(image));
                else page.Footer(footer => footer.Image(image));
                page.Content(content => content.Paragraph(paragraph => paragraph.AddText("Body")));
            }));
        }
        style.Crop = OfficeImageSourceCrop.None;
        style.Rotation = 0;
        style.HorizontalFlip = false;
        PdfImagePlacement placement = Assert.Single(PdfImageExtractor.ExtractImagePlacements(document.ToBytes()));
        Assert.Equal(0, placement.A, 3);
        Assert.Equal(96, placement.B, 3);
        Assert.Equal(48, placement.C, 3);
        Assert.Equal(0, placement.D, 3);
        Assert.NotNull(placement.Clip);
    }

    [Theory]
    [InlineData(2D)]
    [InlineData(40D)]
    public void HeaderTextFollowsALeadingPictureWithoutAGap(double width) {
        var (picture, text) = RenderLeadingPicture(width, "Daily");
        Assert.InRange(text!.Value - picture.Right, -0.5D, 1.5D);
        Assert.InRange(picture.Width, width - 0.01D, width + 0.01D);
    }

    [Fact]
    public void LeadingPictureWithoutTextIsCentredByItsOwnWidth() {
        var (picture, _) = RenderLeadingPicture(40D, null);
        Assert.InRange((picture.Left + picture.Right) / 2D, 199.99D, 200.01D);
    }

    private static (UglyToad.PdfPig.Core.PdfRectangle Picture, double? Text) RenderLeadingPicture(double width, string? text) {
        var options = new PdfCreateOptions { PageSetup = { Size = new OfficePageSize(OfficeLength.Points(400), OfficeLength.Points(300)) } };
        byte[] png = OfficePngWriter.Encode(new OfficeRasterImage(2, 2, OfficeColor.FromRgb(20, 60, 200)));
        byte[] bytes = PdfDocument.Create(options).Header(header => {
            if (text != null) header.Zones(null, text, null);
            header.Image(new PdfHeaderFooterImage(png, OfficeLength.Points(width), OfficeLength.Points(20), new PdfImageStyle { Alignment = OfficeAlignment.Center }) { PrecedesText = true });
        }).Paragraph(paragraph => paragraph.AddText("Body")).ToBytes();
        using var pdf = UglyToad.PdfPig.PdfDocument.Open(bytes);
        var page = pdf.GetPage(1);
        double? left = text == null ? null : page.GetWords().Single(word => word.Text == text).Letters[0].StartBaseLine.X;
        return (Assert.Single(page.GetImages()).BoundingBox, left);
    }
}
