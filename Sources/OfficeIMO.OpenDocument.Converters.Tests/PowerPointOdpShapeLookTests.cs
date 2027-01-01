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

    [Theory]
    [InlineData(OfficeGradientPathShape.Circle)]
    [InlineData(OfficeGradientPathShape.Rectangle)]
    public void GradientsAroundAMiddleKeepTheirShapeAndColors(OfficeGradientPathShape path) {
        using PowerPointDocument source = PowerPointDocument.Create();
        source.AddSlide(PowerPointSlideLayoutType.Blank).AddRectangle(OfficeLength.Points(10D), OfficeLength.Points(20D), OfficeLength.Points(80D), OfficeLength.Points(40D))
            .Fill = OfficeShapeFill.PathGradient(path, new[] { new OfficeGradientStop(0D, OfficeColor.White), new OfficeGradientStop(1D, OfficeColor.Blue) });
        using PowerPointDocument again = OdpDocument.Load(new MemoryStream(source.ConvertToOdpWithEvidence().Value.ToBytes())).ConvertToPowerPointWithEvidence().Value;
        OfficeShapeFill fill = Assert.Single(again.Slides[0].Shapes).Fill!;
        Assert.Equal(path, fill.GradientPath);
        Assert.Equal(new[] { (0D, OfficeColor.White), (1D, OfficeColor.Blue) }, fill.GradientStops.Select(static stop => (stop.Offset, stop.Color)));
    }

    [Fact]
    public void AGradientKeepsItsMiddleColorAndAPictureItsDashes() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        slide.AddRectangle(OfficeLength.Points(10D), OfficeLength.Points(20D), OfficeLength.Points(80D), OfficeLength.Points(40D)).Fill = OfficeShapeFill.LinearGradient(0D,
            new[] { new OfficeGradientStop(0D, OfficeColor.White), new OfficeGradientStop(0.5D, OfficeColor.Blue), new OfficeGradientStop(1D, OfficeColor.White) });
        byte[] png = Convert.FromBase64String("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==");
        PowerPointImage image = slide.AddImage(png, OfficeLength.Points(10D), OfficeLength.Points(90D), OfficeLength.Points(80D), OfficeLength.Points(40D));
        image.StrokeColor = OfficeColor.Blue;
        image.StrokeWidth = OfficeLength.Points(2D);
        image.StrokeDashStyle = OfficeStrokeDashStyle.Dash;

        OdpDocument odp = OdpDocument.Load(new MemoryStream(source.ConvertToOdpWithEvidence().Value.ToBytes()));
        Assert.Equal(OfficeStrokeDashStyle.Dash, Assert.Single(odp.Slides[0].Shapes.OfType<OdpImage>()).StrokeDashStyle);
        using PowerPointDocument again = odp.ConvertToPowerPointWithEvidence().Value;
        Assert.Equal(new[] { OfficeColor.White, OfficeColor.Blue, OfficeColor.White }, again.Slides[0].Shapes[0].Fill!.GradientStops.Select(static stop => stop.Color));
    }

    [Fact]
    public void TextKeepsTheShapeAroundItAndLinesTheirArrowheads() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        slide.AddTextShape(OfficePresetShapeType.Star5, "Star", OfficeLength.Points(20D), OfficeLength.Points(20D), OfficeLength.Points(90D), OfficeLength.Points(90D));
        slide.AddTextShape(OfficePresetShapeType.Line, "On a line", OfficeLength.Points(20D), OfficeLength.Points(130D), OfficeLength.Points(90D), OfficeLength.Points(30D));
        PowerPointAutoShape line = slide.AddLine(OfficeLength.Points(20D), OfficeLength.Points(200D), OfficeLength.Points(120D), OfficeLength.Points(200D));
        line.StrokeColor = OfficeColor.FromRgb(0, 90, 158);
        line.StrokeWidth = OfficeLength.Points(3D);
        line.StrokeDashStyle = OfficeStrokeDashStyle.Dash;
        line.EndArrow = OfficeLineMarkerKind.Triangle;

        OdfConversionResult<OdpDocument> conversion = source.ConvertToOdpWithEvidence();
        Assert.DoesNotContain(conversion.Report.Mappings, static mapping => mapping.Feature is "shape-geometry" or "shape-appearance");
        using PowerPointDocument again = OdpDocument.Load(new MemoryStream(conversion.Value.ToBytes())).ConvertToPowerPointWithEvidence().Value;
        PowerPointTextBox[] words = again.Slides[0].Shapes.OfType<PowerPointTextBox>().ToArray();
        Assert.Equal(new[] { "Star", "On a line" }, words.Select(static box => box.Text));
        Assert.All(words, static box => Assert.True(box.ContainsCustomGeometry));
        PowerPointShape arrow = Assert.Single(again.Slides[0].Shapes, static shape => shape is not PowerPointTextBox);
        Assert.NotNull(arrow.EndArrow);
        // ODP measures dashes, so the line comes back with a pattern of its own.
        using var package = new System.IO.Compression.ZipArchive(new MemoryStream(again.ToBytes()));
        using var part = new StreamReader(package.GetEntry("ppt/slides/slide1.xml")!.Open());
        string slideXml = part.ReadToEnd();
        Assert.Contains("custDash", slideXml);
        // The margins of the text count from the text area, so PowerPoint moves the words out of the star without one.
        System.Xml.Linq.XNamespace a = "http://schemas.openxmlformats.org/drawingml/2006/main";
        Assert.All(System.Xml.Linq.XDocument.Parse(slideXml).Descendants(a + "custGeom"), geometry =>
            Assert.Equal(new[] { "0", "0", "r", "b" }, geometry.Element(a + "rect")!.Attributes().Select(static side => side.Value)));
        Assert.Empty(again.ValidateDocument());
    }

    [Fact]
    public void ArcsKeepTheirArrowheadsAndStretchedGroupsTheirCorners() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointAutoShape arc = slide.AddShape(OfficePresetShapeType.Arc, OfficeLength.Points(20D), OfficeLength.Points(20D), OfficeLength.Points(90D), OfficeLength.Points(90D));
        arc.StrokeColor = OfficeColor.Blue;
        arc.EndArrow = OfficeLineMarkerKind.Triangle;
        PowerPointGroupShape group = slide.GroupShapes(new PowerPointShape[] {
            slide.AddShape(OfficePresetShapeType.RoundRectangle, OfficeLength.Points(200D), OfficeLength.Points(20D), OfficeLength.Points(100D), OfficeLength.Points(100D)),
            slide.AddRectangle(OfficeLength.Points(200D), OfficeLength.Points(20D), OfficeLength.Points(50D), OfficeLength.Points(50D))
        });
        group.Width = OfficeLength.Points(200D);

        OdpShape[] shapes = source.ConvertToOdpWithEvidence().Value.Slides[0].Shapes.SelectMany(static shape => shape is OdpGroup inner ? inner.Shapes : new[] { shape }).ToArray();
        Assert.Contains(shapes, static shape => shape.StrokeEndMarker != null);
        // The corner is twice as wide as high: a sixth of 100 points, stretched sideways.
        string path = (string)Assert.Single(shapes, static shape => shape.Element.Name == OdfNamespaces.Draw + "path").Element.Attribute(OdfNamespaces.Svg + "d")!;
        double[] places = path.Split(new[] { ' ', ',', 'M', 'L', 'C', 'Z' }, StringSplitOptions.RemoveEmptyEntries).Select(static number => double.Parse(number, System.Globalization.CultureInfo.InvariantCulture)).ToArray();
        Assert.Contains(places, static place => Math.Abs(place - 3333.4D) < 2D);
        Assert.Contains(places, static place => Math.Abs(place - 1666.7D) < 2D);
    }

    [Fact]
    public void GradientsThatStayUprightAndThinArrowsLookTheSame() {
        using PowerPointDocument source = PowerPointDocument.Create();
        PowerPointSlide slide = source.AddSlide(PowerPointSlideLayoutType.Blank);
        PowerPointAutoShape turned = slide.AddRectangle(OfficeLength.Points(10D), OfficeLength.Points(20D), OfficeLength.Points(80D), OfficeLength.Points(40D));
        turned.Fill = OfficeShapeFill.LinearGradient(0D, new[] { new OfficeGradientStop(0D, OfficeColor.White), new OfficeGradientStop(1D, OfficeColor.Blue) }, rotateWithShape: false);
        turned.Rotation = 90D;
        PowerPointAutoShape line = slide.AddLine(OfficeLength.Points(20D), OfficeLength.Points(200D), OfficeLength.Points(120D), OfficeLength.Points(200D));
        line.StrokeColor = OfficeColor.Blue;
        line.StrokeWidth = OfficeLength.Points(0.75D);
        line.EndArrow = OfficeLineMarkerKind.Triangle;

        OdpDocument odp = source.ConvertToOdpWithEvidence().Value;
        // PowerPoint draws arrowheads as if a line were at least two points wide.
        Assert.Equal(6D, Assert.Single(odp.Slides[0].Shapes.OfType<OdpLine>()).StrokeEndMarkerWidth!.Value.ToPoints(), 2);
        using PowerPointDocument again = odp.ConvertToPowerPointWithEvidence().Value;
        // The gradient turns with the shape in ODP, so it starts a quarter turn back.
        Assert.Equal(270D, again.Slides[0].Shapes[0].Fill!.GradientAngleDegrees, 2);
        Assert.Equal(OfficeLineMarkerSize.Medium, again.Slides[0].Shapes[1].EndArrowWidth);
    }
}
