using OfficeIMO.Drawing;
using OfficeIMO.OpenDocument;
using OfficeIMO.PowerPoint;
using OfficeIMO.PowerPoint.OpenDocument;
using Xunit;

namespace OfficeIMO.OpenDocument.Converters.Tests;

public sealed class PowerPointOdpShapeLookTests {
    [Fact]
    public void ShapesKeepTheirOutlineOpacityAndAngle() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide();
        PowerPointAutoShape freeform = slide.AddCustomGeometry(OfficeShape.Path(100D, 100D, new[] {
            OfficePathCommand.MoveTo(50D, 0D), OfficePathCommand.LineTo(100D, 100D), OfficePathCommand.LineTo(0D, 100D), OfficePathCommand.Close()
        }), OfficeLength.Points(10D), OfficeLength.Points(20D), OfficeLength.Points(80D), OfficeLength.Points(40D));
        freeform.FillColor = OfficeColor.FromRgb(200, 0, 0);
        freeform.FillOpacity = 0.4D;
        freeform.Rotation = 30D;
        PowerPointTextBox clear = slide.AddTextBox("On a picture", new OfficeRect(OfficeLength.Points(10D), OfficeLength.Points(90D), OfficeLength.Points(80D), OfficeLength.Points(20D)));
        clear.FillColor = OfficeColor.White;
        clear.FillOpacity = 0D;
        clear.StrokeColor = OfficeColor.White;
        clear.StrokeOpacity = 0D;

        OdpDocument odp = OdpDocument.Load(new MemoryStream(source.ConvertToOdpWithEvidence().Value.ToBytes()));

        Assert.Single(odp.Slides[0].Shapes, static shape => shape.Element.Name == OdfNamespaces.Draw + "path");
        OdpTextBox box = Assert.Single(odp.Slides[0].Shapes.OfType<OdpTextBox>());
        Assert.Null(box.FillColor);
        Assert.Null(box.StrokeColor);

        // Read back, the triangle is a triangle again and as clear as before.
        using PowerPointDocument again = odp.ConvertToPowerPointWithEvidence().Value;
        PowerPointShape triangle = Assert.Single(again.Slides[0].Shapes, static shape => shape is not PowerPointTextBox);
        Assert.True(triangle.ContainsCustomGeometry);
        Assert.Equal(30D, triangle.Rotation!.Value, 2);
        Assert.Equal(10D, triangle.Left.ToPoints(), 1);
        Assert.Equal(20D, triangle.Top.ToPoints(), 1);
        Assert.Equal(0.4D, triangle.FillOpacity!.Value, 2);
    }
}
