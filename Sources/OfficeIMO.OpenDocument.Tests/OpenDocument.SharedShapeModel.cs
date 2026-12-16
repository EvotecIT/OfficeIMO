using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public class OpenDocumentSharedShapeModelTests {
    [Fact]
    public void SharedTransformStrokeMarkerAndFillValuesSurviveSaving() {
        OdgDocument document = OdgDocument.Create();
        OdgPage page = document.AddPage();
        OdgShape box = page.Shapes.AddRectangle(new OfficeRect(OfficeLength.Points(20), OfficeLength.Points(20), OfficeLength.Points(80), OfficeLength.Points(40)));
        OdgShape line = page.Shapes.AddLine(OfficeLength.Points(10), OfficeLength.Points(100), OfficeLength.Points(200), OfficeLength.Points(100));
        OfficeTransform transform = OfficeTransform.RotateDegrees(30).Then(OfficeTransform.Translate(10, 20));
        line.Transform = transform;
        box.StrokeDashStyle = OfficeStrokeDashStyle.DashDot;
        box.Fill = OfficeShapeFill.LinearGradient(45, OfficeColor.Parse("#FF0000"), OfficeColor.Parse("#0000FF"));
        line.StrokeEndMarker = new OfficeLineMarker(OfficeLineMarkerKind.Triangle, 8, 12);

        OdgDocument reopened = OdgDocument.Load(new MemoryStream(document.ToBytes()));
        OdgShape savedBox = reopened.Pages[0].Shapes[0], savedLine = reopened.Pages[0].Shapes[1];
        OfficeTransform actual = Assert.NotNull(savedLine.Transform);
        Assert.Equal(transform.M11, actual.M11, 9); Assert.Equal(transform.M12, actual.M12, 9);
        Assert.Equal(transform.OffsetX, actual.OffsetX, 9); Assert.Equal(transform.OffsetY, actual.OffsetY, 9);
        Assert.Equal(OfficeStrokeDashStyle.DashDot, savedBox.StrokeDashStyle);
        OfficeShapeFill fill = Assert.IsType<OfficeShapeFill>(savedBox.Fill);
        Assert.Equal(OfficeShapeFillKind.LinearGradient, fill.Kind);
        Assert.Equal(45, fill.GradientAngleDegrees, 9);
        Assert.Equal(new[] { OfficeColor.Parse("#FF0000"), OfficeColor.Parse("#0000FF") }, fill.GradientStops.Select(stop => stop.Color));
        OfficeLineMarker marker = Assert.IsType<OfficeLineMarker>(savedLine.StrokeEndMarker);
        Assert.Equal((OfficeLineMarkerKind.Triangle, 8D, 12D), (marker.Kind, marker.Width, marker.Length));
        Assert.Null(savedLine.StrokeStartMarker);
        Assert.False(reopened.Pages[0].ProjectDrawing().Report.HasSkippedOrUnsupported);
    }

    [Fact]
    public void NativeTransformExpressionsReadAsTheSharedTransform() {
        OdgShape box = OdgDocument.Create().AddPage().Shapes.AddRectangle(OdfTestGeometry.Cm(1, 1, 2, 2));
        box.NativeTransform = "rotate(1.5707963267948966) translate(40pt 280pt)";

        OfficeTransform actual = Assert.NotNull(box.Transform);

        Assert.Equal(0, actual.M11, 9); Assert.Equal(-1, actual.M12, 9);
        Assert.Equal(40, actual.OffsetX, 9); Assert.Equal(280, actual.OffsetY, 9);
    }

    [Fact]
    public void RemovingADrawShapeFreesAttachedConnectors() {
        OdgPage page = OdgDocument.Create().AddPage();
        OdgShape start = page.Shapes.AddRectangle(OdfTestGeometry.Cm(1, 1, 2, 2));
        OdgShape end = page.Shapes.AddRectangle(OdfTestGeometry.Cm(6, 1, 2, 2));
        OdgShape connector = page.Shapes.AddConnector(start.AddGluePoint(), end.AddGluePoint());

        start.Remove();

        Assert.Equal(2, page.Shapes.Count);
        Assert.Null(connector.StartShapeId);
        Assert.NotNull(connector.EndShapeId);
        Assert.Throws<InvalidOperationException>(() => start.Remove());
    }

    [Fact]
    public void RemovingAnImpressShapeRequiresReleasingItsConnectors() {
        OdpSlide slide = OdpDocument.Create().AddSlide("Shapes");
        OdpShape target = slide.AddRectangle(OdfTestGeometry.Cm(1, 1, 2, 2));
        OdpShape plain = slide.AddRectangle(OdfTestGeometry.Cm(5, 1, 2, 2));
        string id = target.XmlId = "target";
        var connector = new System.Xml.Linq.XElement(OdfNamespaces.Draw + "connector", new System.Xml.Linq.XAttribute(OdfNamespaces.Draw + "start-shape", id));
        target.Element.Parent!.Add(connector);

        Assert.Throws<InvalidOperationException>(() => target.Remove());
        connector.Remove();
        target.Remove();
        plain.Remove();

        Assert.DoesNotContain(slide.Shapes, shape => shape is OdpRectangle);
    }
}
