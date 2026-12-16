using OfficeIMO.Pdf;
using Xunit;

namespace OfficeIMO.Tests.Pdf;

public sealed class PdfLogicalPageCoordinateTests {
    [Fact]
    public void MapVisualRectangleToUserSpace_MapsTopLeftCoordinatesOnUnrotatedPage() {
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D)))).ToBytes();
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(source).Read().Pages);

        PdfPageRectangle rectangle = page.MapVisualRectangleToUserSpace(40D, 50D, 180D, 100D);

        Assert.Equal(40D, rectangle.Left);
        Assert.Equal(700D, rectangle.Bottom);
        Assert.Equal(180D, rectangle.Right);
        Assert.Equal(750D, rectangle.Top);
    }

    [Fact]
    public void MapVisualRectangleToUserSpace_AccountsForCropBoxOrigin() {
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D)))).ToBytes();
        byte[] cropped = PdfDocument.Load(source).Edited(copy => copy.Pages.SetCropBox(100D, 100D, 500D, 700D, OfficePageSelector.From(1))).ToBytes();
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(cropped).Read().Pages);

        PdfPageRectangle rectangle = page.MapVisualRectangleToUserSpace(40D, 50D, 180D, 100D);

        Assert.Equal(140D, rectangle.Left);
        Assert.Equal(600D, rectangle.Bottom);
        Assert.Equal(280D, rectangle.Right);
        Assert.Equal(650D, rectangle.Top);
    }

    [Fact]
    public void MapVisualRectangleToUserSpace_AccountsForInheritedPageRotation() {
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D)))).ToBytes();
        byte[] rotated = PdfDocument.Load(source).Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.From(1))).ToBytes();
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(rotated).Read().Pages);

        PdfPageRectangle rectangle = page.MapVisualRectangleToUserSpace(40D, 50D, 180D, 100D);

        Assert.Equal(50D, rectangle.Left);
        Assert.Equal(40D, rectangle.Bottom);
        Assert.Equal(100D, rectangle.Right);
        Assert.Equal(180D, rectangle.Top);
    }

    [Fact]
    public void MapVisualPointToUserSpace_UsesTheSameRotatedCoordinateContract() {
        byte[] source = PdfDocument.Create(compose => compose.Page(page => page.Size(global::OfficeIMO.OfficeLength.Points(600D), global::OfficeIMO.OfficeLength.Points(800D)))).ToBytes();
        byte[] rotated = PdfDocument.Load(source).Edited(copy => copy.Pages.Rotate(90, OfficePageSelector.From(1))).ToBytes();
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(rotated).Read().Pages);

        PdfPagePoint point = page.MapVisualPointToUserSpace(40D, 50D);

        Assert.Equal(50D, point.X);
        Assert.Equal(40D, point.Y);
    }

    [Fact]
    public void VisualCoordinateMappingAccountsForPageUserUnitScale() {
        PdfLogicalPage page = Assert.Single(PdfDocument.Load(PdfPageGeometrySupport.BuildPageGeometryPdf()).Read().Pages);

        PdfPagePoint point = page.MapVisualPointToUserSpace(200D, 100D);
        PdfPageRectangle rectangle = page.MapVisualRectangleToUserSpace(200D, 100D, 400D, 200D);

        Assert.Equal(110D, point.X);
        Assert.Equal(230D, point.Y);
        Assert.Equal(110D, rectangle.Left);
        Assert.Equal(180D, rectangle.Bottom);
        Assert.Equal(210D, rectangle.Right);
        Assert.Equal(230D, rectangle.Top);
    }
}
