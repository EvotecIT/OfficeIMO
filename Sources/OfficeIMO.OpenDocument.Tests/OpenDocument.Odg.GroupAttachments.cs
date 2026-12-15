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
        child.NativeTransform = "scale(2 1) translate(10pt 5pt)";
        var connector = page.Shapes.AddConnector(new OfficePoint(0, 0), new OfficePoint(250, 35));
        connector.AttachStartToShape(group);
        Assert.Equal(90, connector.X1.ToPoints(), 5);
        Assert.Equal(35, connector.Y1.ToPoints(), 5);
        child.Bounds = Rect(20, 30, 30, 20);
        var obstacle = page.Shapes.AddGroup();
        obstacle.Children.AddRectangle(Rect(150, 15, 30, 40));
        connector.RouteOrthogonalAroundShapes(page.Shapes, respectEscapeDirections: true);
        using var flat = new MemoryStream();
        document.Save(flat, new OdfSaveOptions { Format = OdfFileFormat.FlatXml, LossPolicy = OfficeLossPolicy.Report });
        flat.Position = 0;
        foreach (var read in new[] { OdgDocument.Load(new MemoryStream(document.ToBytes())), OdgDocument.Load(flat) }) {
            var shapes = read.Pages[0].Shapes;
            var route = shapes.Single(shape => shape.IsConnector);
            Assert.Equal(shapes[0].XmlId, route.StartShapeId);
            Assert.Equal(110, route.X1.ToPoints(), 5);
            Assert.Contains(route.ConnectorRouteCommands, command => command.Point.Y < 15 || command.Point.Y > 55);
            read.Pages[0].ProjectDrawing().RequireSupported();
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

    [Fact]
    public void EmptyingNestedGroupDetachesAncestorAtLastPosition() {
        var page = OdgDocument.Create().AddPage();
        var group = page.Shapes.AddGroup();
        var nested = group.Children.AddGroup();
        nested.Children.AddRectangle(Rect(20, 20, 20, 20));
        var connector = page.Shapes.AddConnector(new OfficePoint(0, 0), new OfficePoint(100, 30));
        connector.AttachStartToShape(group);
        nested.Children.RemoveAt(0);
        Assert.Null(connector.StartShapeId);
        Assert.Equal(40, connector.X1.ToPoints(), 5);
        Assert.Equal(30, connector.Y1.ToPoints(), 5);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void RoutesFromGroupChildAroundItsSibling(bool constrained) {
        var page = OdgDocument.Create().AddPage();
        var group = page.Shapes.AddGroup();
        var target = group.Children.AddRectangle(Rect(20, 20, 20, 20));
        group.Children.AddRectangle(Rect(65, 20, 10, 20));
        var connector = page.Shapes.AddConnector(new OfficePoint(0, 0), new OfficePoint(100, 30));
        connector.AttachStartToShape(target);
        connector.RouteOrthogonalAroundShapes(page.Shapes, constrained);
        Assert.Contains(connector.ConnectorRouteCommands, command => command.Point.Y < 14 || command.Point.Y > 46);
    }

    [Fact]
    public void UnencodableUpperLaneDoesNotHideLowerLane() {
        var page = OdgDocument.Create().AddPage();
        page.Shapes.AddRectangle(Rect(40, -80000000, 20, 80000020));
        var connector = page.Shapes.AddConnector(new OfficePoint(0, 0), new OfficePoint(100, 0));
        connector.RouteOrthogonalAroundShapes(page.Shapes, padding: 0, maxLanes: 1);
        Assert.Contains(connector.ConnectorRouteCommands, command => command.Point.Y > 20);
    }

    private static OfficeRect Rect(double x, double y, double width, double height) =>
        new OfficeRect(OfficeLength.Points(x), OfficeLength.Points(y), OfficeLength.Points(width), OfficeLength.Points(height));
}
