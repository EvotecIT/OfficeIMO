using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.OpenDocument.Tests;

public sealed class OpenDocumentOdgGroupAttachmentTests {
    [Fact]
    public void AutomaticAttachmentFollowsNestedChildrenAcrossEditingAndRouting() {
        var document = OdgDocument.Create();
        var page = document.AddPage();
        var group = page.Shapes.AddGroup();
        group.Children.AddRectangle(Rect(20, 15, 20, 20));
        var nested = group.Children.AddGroup();
        var child = nested.Children.AddEllipse(Rect(20, 30, 20, 20));
        child.Transform = "scale(2 1) translate(10pt 5pt)";
        var connector = page.Shapes.AddConnector(new OfficePoint(0, 0), new OfficePoint(250, 35));
        connector.AttachStartToShape(group);
        Assert.Equal(90, connector.X1.ToPoints(), 5);
        Assert.Equal(35, connector.Y1.ToPoints(), 5);
        child.Bounds = Rect(20, 30, 30, 20);
        var obstacle = page.Shapes.AddGroup();
        obstacle.Children.AddRectangle(Rect(150, 15, 30, 40));
        connector.RouteOrthogonalAroundShapes(page.Shapes, respectEscapeDirections: true);
        using var flat = new MemoryStream();
        document.SaveFlatXml(flat);
        flat.Position = 0;
        foreach (var read in new[] { OdgDocument.Load(new MemoryStream(document.ToBytes())), OdgDocument.LoadFlatXml(flat) }) {
            var shapes = read.Pages[0].Shapes;
            var route = shapes.Single(shape => shape.IsConnector);
            Assert.Equal(shapes[0].XmlId, route.StartShapeId);
            Assert.Equal(110, route.X1.ToPoints(), 5);
            Assert.Contains(route.ConnectorRouteCommands, command => command.Point.Y < 15 || command.Point.Y > 55);
            read.Pages[0].ToDrawing(OdfConversionLossPolicy.ThrowOnSkippedOrUnsupported);
        }
    }

    [Fact]
    public void GroupContainingConnectorCannotBecomeItsOwnAttachment() {
        var group = OdgDocument.Create().AddPage().Shapes.AddGroup();
        group.Children.AddRectangle(Rect(10, 20, 30, 40));
        var connector = group.Children.AddConnector(new OfficePoint(10, 20), new OfficePoint(80, 90));
        var before = group.ToXml().ToString();
        Assert.Throws<NotSupportedException>(() => connector.AttachEndToShape(group));
        Assert.Equal(before, group.ToXml().ToString());
    }

    private static OdfRect Rect(double x, double y, double width, double height) =>
        new OdfRect(OdfLength.Points(x), OdfLength.Points(y), OdfLength.Points(width), OdfLength.Points(height));
}
