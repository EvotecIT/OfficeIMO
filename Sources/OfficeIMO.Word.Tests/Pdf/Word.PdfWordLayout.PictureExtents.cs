using Xunit;
using PdfPigDocument = UglyToad.PdfPig.PdfDocument;

namespace OfficeIMO.Tests;

// The effect extents of inline pictures.
public sealed partial class WordPdfWordLayoutTests {
    // The effect extent belongs to the picture's place on the line: it moves the picture right and down and widens it.
    [Fact]
    public void SaveAsPdf_InlinePictureKeepsItsEffectExtent() {
        const double extent = 6D;
        static (double Left, double Top, double Text) Measure(double extent) {
            using PdfPigDocument pdf = Render(Paragraph("AFTER", 240, InlinePicture(extent)));
            var picture = Assert.Single(pdf.GetPage(1).GetImages()).BoundingBox;
            return (picture.Left, picture.Top, Assert.Single(pdf.GetPage(1).GetWords()).BoundingBox.Left);
        }
        var plain = Measure(0D);
        var extended = Measure(extent);
        Assert.Equal(extent, extended.Left - plain.Left, 0.1D);
        Assert.Equal(extent, plain.Top - extended.Top, 0.1D);
        Assert.Equal(2D * extent, extended.Text - plain.Text, 0.1D);
    }
}
