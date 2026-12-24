using OfficeIMO.Drawing;
using OfficeIMO.Word;
using OfficeIMO.Word.Pdf;
using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

public partial class Word {
    // Word sets a picture turned on its side into its line at the width and height the turned picture has.
    [Theory]
    [InlineData(120D, 40D)]
    [InlineData(40D, 120D)]
    public void SaveAsPdf_InlinePictureTurnedOnItsSideTakesItsTurnedFrame(double width, double height) {
        using WordDocument document = WordDocument.Create();
        WordParagraph paragraph = document.AddParagraph();
        using var source = new MemoryStream(OfficeRasterImageEncoder.Encode(new OfficeRasterImage(4, 4, OfficeColor.Red), OfficeImageExportFormat.Png));
        paragraph.AddImage(source, OfficeLength.Points(width), OfficeLength.Points(height), new WordImageOptions { FileName = "turned.png" }).Rotation = 90;
        paragraph.AddText("BESIDE");

        using PdfPigDocument pdf = PdfPigDocument.Open(document.ToPdf().ToBytes());
        var page = pdf.GetPage(1);
        var corners = Assert.Single(page.GetImages()).BoundingBox;
        double[] xs = { corners.TopLeft.X, corners.TopRight.X, corners.BottomLeft.X, corners.BottomRight.X };
        double[] ys = { corners.TopLeft.Y, corners.TopRight.Y, corners.BottomLeft.Y, corners.BottomRight.Y };
        var beside = Assert.Single(page.GetWords(), word => word.Text == "BESIDE");
        double left = document.Sections[0].PageSetup.Margins.Left!.Value.ToPoints(), top = document.Sections[0].PageSetup.Margins.Top!.Value.ToPoints();

        Assert.Equal(left, xs.Min(), 1);
        Assert.Equal(left + height, xs.Max(), 1);
        Assert.InRange(beside.BoundingBox.Left, xs.Max(), xs.Max() + 3D);
        Assert.Equal(page.Height - top, ys.Max(), 1);
        Assert.Equal(beside.Letters[0].StartBaseLine.Y, ys.Min(), 1);
    }
}
