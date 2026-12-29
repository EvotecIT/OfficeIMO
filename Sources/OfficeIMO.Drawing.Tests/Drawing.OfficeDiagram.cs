using OfficeIMO.Drawing;
using Xunit;

namespace OfficeIMO.Tests;

public partial class DrawingTests {
    // Boxes that PowerPoint gives the first and the last item of the same diagrams, in points.
    [Theory]
    [InlineData(OfficeDiagramKind.Process, 3, 480D, 180D, 0D, 51.1D, 129.7D, 77.8D, 350.3D, 51.1D)]
    [InlineData(OfficeDiagramKind.Process, 1, 300D, 200D, 0D, 10D, 300D, 180D, 0D, 10D)]
    [InlineData(OfficeDiagramKind.Hierarchy, 3, 480D, 180D, 168D, 0D, 144D, 72D, 250.8D, 108D)]
    [InlineData(OfficeDiagramKind.Hierarchy, 5, 480D, 180D, 186.1D, 22.6D, 107.8D, 53.9D, 372.1D, 103.5D)]
    [InlineData(OfficeDiagramKind.Cycle, 4, 600D, 320D, 246.4D, 0D, 107.2D, 107.2D, 140.1D, 106.4D)]
    [InlineData(OfficeDiagramKind.Cycle, 3, 480D, 180D, 199.3D, 0D, 81.3D, 81.3D, 142.4D, 98.6D)]
    public void OfficeDiagramDrawingRenderer_PlacesItemsWherePowerPointDoes(OfficeDiagramKind kind, int count,
        double width, double height, double firstX, double firstY, double itemWidth, double itemHeight, double lastX, double lastY) {
        OfficeDrawingShape[] items = RenderDiagram(kind, count, width, height).Shapes
            .Where(shape => shape.Shape.Kind is OfficeShapeKind.RoundedRectangle or OfficeShapeKind.Ellipse).ToArray();

        Assert.Equal(count, items.Length);
        Assert.All(items, item => {
            Assert.InRange(item.Shape.Width, itemWidth - 0.5D, itemWidth + 0.5D);
            Assert.InRange(item.Shape.Height, itemHeight - 0.5D, itemHeight + 0.5D);
        });
        Assert.InRange(items[0].X, firstX - 0.5D, firstX + 0.5D);
        Assert.InRange(items[0].Y, firstY - 0.5D, firstY + 0.5D);
        Assert.InRange(items[count - 1].X, lastX - 0.5D, lastX + 0.5D);
        Assert.InRange(items[count - 1].Y, lastY - 0.5D, lastY + 0.5D);
    }

    [Theory]
    [InlineData(OfficeDiagramKind.Process, 1, 0)]
    [InlineData(OfficeDiagramKind.Process, 4, 3)]
    [InlineData(OfficeDiagramKind.Cycle, 1, 0)]
    [InlineData(OfficeDiagramKind.Cycle, 4, 4)]
    public void OfficeDiagramDrawingRenderer_DrawsArrowsBetweenItems(OfficeDiagramKind kind, int count, int arrows) =>
        Assert.Equal(arrows, RenderDiagram(kind, count, 320D, 180D).Shapes.Count(shape => shape.Shape.Kind == OfficeShapeKind.Polygon));

    [Theory]
    [InlineData(OfficeDiagramKind.Process)]
    [InlineData(OfficeDiagramKind.Hierarchy)]
    [InlineData(OfficeDiagramKind.Cycle)]
    public void OfficeDiagramDrawingRenderer_FitsEveryFrame(OfficeDiagramKind kind) {
        // A drawing refuses a shape that leaves its frame.
        for (int count = 1; count <= 9; count++) {
            for (double width = 7.3D; width < 900D; width *= 1.37D) {
                for (double height = 5.9D; height < 700D; height *= 1.41D) RenderDiagram(kind, count, width, height);
            }
        }
    }

    [Fact]
    public void OfficeDiagramDrawingRenderer_UsesOneFontSizeForAllItems() {
        OfficeDrawing drawing = OfficeDiagramDrawingRenderer.Render(new OfficeDiagramSnapshot("Release", OfficeDiagramKind.Process,
            new[] { "Review", "Build and test the new release candidate" }, OfficeLength.Points(400D), OfficeLength.Points(200D)), includeBackground: false);

        Assert.Single(drawing.Elements.OfType<OfficeDrawingText>().Select(text => text.Font.Size).Distinct());
    }

    private static OfficeDrawing RenderDiagram(OfficeDiagramKind kind, int count, double width, double height) =>
        OfficeDiagramDrawingRenderer.Render(new OfficeDiagramSnapshot("Diagram", kind,
            Enumerable.Range(1, count).Select(index => "Item " + index), OfficeLength.Points(width), OfficeLength.Points(height)), includeBackground: false);

    [Theory]
    [InlineData(OfficeDiagramKind.Process)]
    [InlineData(OfficeDiagramKind.Hierarchy)]
    [InlineData(OfficeDiagramKind.Cycle)]
    [InlineData(OfficeDiagramKind.List)]
    [InlineData(OfficeDiagramKind.Matrix)]
    [InlineData(OfficeDiagramKind.Pyramid)]
    [InlineData(OfficeDiagramKind.Relationship)]
    public void OfficeDiagramDrawingRenderer_RendersBoundedSemanticNodes(
        OfficeDiagramKind kind) {
        var snapshot = new OfficeDiagramSnapshot("Delivery", kind,
            new[] { "Discover", "Build", "Validate", "Ship" },
            global::OfficeIMO.OfficeLength.Pixels(1280D / 3D), global::OfficeIMO.OfficeLength.Inches(2.5D));

        OfficeDrawing drawing = OfficeDiagramDrawingRenderer.Render(snapshot);
        byte[] png = OfficeDrawingRasterRenderer.ToPng(drawing,
            background: OfficeColor.White);

        Assert.Equal(4064000L, snapshot.Width.ToEmus());
        Assert.Equal(2286000L, snapshot.Height.ToEmus());
        Assert.Equal(320D, drawing.Width);
        Assert.Equal(180D, drawing.Height);
        Assert.True(drawing.Shapes.Count >= snapshot.Nodes.Count + 1);
        Assert.True(OfficePngReader.TryDecode(png,
            out OfficeRasterImage? raster));
        Assert.NotNull(raster);
        Assert.Equal(320, raster!.Width);
        Assert.Equal(180, raster.Height);
        Assert.Contains(raster.GetPixels(), channel => channel != 255);
    }

    [Fact]
    public void OfficeDiagramDrawingRenderer_CanOmitStandaloneCanvasBackground() {
        var snapshot = new OfficeDiagramSnapshot("Embedded process",
            OfficeDiagramKind.Process, new[] { "Start", "Finish" }, global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(180D));

        OfficeDrawing drawing = OfficeDiagramDrawingRenderer.Render(snapshot,
            includeBackground: false);

        Assert.DoesNotContain(drawing.Shapes, shape =>
            shape.X == 0D && shape.Y == 0D
            && shape.Shape.Width == snapshot.Width.ToPoints()
            && shape.Shape.Height == snapshot.Height.ToPoints()
            && shape.Shape.FillColor == OfficeColor.White);
    }

    [Fact]
    public void OfficeDiagramDrawingRenderer_HierarchyConnectsRootToEveryChild() {
        var snapshot = new OfficeDiagramSnapshot("Organization",
            OfficeDiagramKind.Hierarchy,
            new[] { "Executive", "A", "B", "C", "D", "E", "F" },
            global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(180D));

        OfficeDrawing drawing = OfficeDiagramDrawingRenderer.Render(snapshot,
            includeBackground: false);
        OfficeDrawingShape[] lines = drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.Line).ToArray();
        OfficeDrawingShape[] items = drawing.Shapes.Where(shape => shape.Shape.Kind == OfficeShapeKind.RoundedRectangle).ToArray();

        // One line along the root and one down to each child.
        Assert.Equal(snapshot.Nodes.Count, lines.Length);
        Assert.All(items.Skip(1), item => Assert.Contains(lines.Skip(1), line =>
            Math.Abs(line.X - item.X - item.Shape.Width / 2D) < 0.01D && Math.Abs(line.Y + line.Shape.Height - item.Y) < 0.01D));
    }

    [Fact]
    public void OfficeDiagramDrawingRenderer_RelationshipDoesNotInventEdges() {
        var snapshot = new OfficeDiagramSnapshot("Relationships",
            OfficeDiagramKind.Relationship,
            new[] { "Center", "A", "B", "C" }, global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(180D));

        OfficeDrawing drawing = OfficeDiagramDrawingRenderer.Render(snapshot,
            includeBackground: false);
        OfficeDrawingShape[] connectors = drawing.Shapes
            .Where(shape => shape.Shape.Kind == OfficeShapeKind.Line)
            .ToArray();

        Assert.Empty(connectors);
    }

    [Fact]
    public void OfficeDiagramDrawingRenderer_PyramidUsesAuthoredNormalizedGeometry() {
        var snapshot = new OfficeDiagramSnapshot("Priorities",
            OfficeDiagramKind.Pyramid,
            new[] { "A", "B", "C", "D" }, global::OfficeIMO.OfficeLength.Points(320D), global::OfficeIMO.OfficeLength.Points(180D));

        OfficeDrawing drawing = OfficeDiagramDrawingRenderer.Render(snapshot,
            includeBackground: false);
        OfficeDrawingShape[] nodes = drawing.Shapes
            .Where(shape => shape.Shape.Kind != OfficeShapeKind.Line)
            .ToArray();

        Assert.Equal(4, nodes.Length);
        for (int index = 0; index < nodes.Length; index++) {
            double progress = index / 3D;
            double expectedWidth = 320D * (0.28D + 0.5D * progress);
            double cellHeight = 180D * 0.82D / 4D;
            double expectedHeight = Math.Min(180D * 0.19D,
                cellHeight * 0.86D);
            double expectedCenterY = 180D * 0.09D
                + (index + 0.5D) * cellHeight;
            Assert.Equal(expectedWidth, nodes[index].Shape.Width, 6);
            Assert.Equal(expectedHeight, nodes[index].Shape.Height, 6);
            Assert.Equal((320D - expectedWidth) / 2D,
                nodes[index].X, 6);
            Assert.Equal(expectedCenterY - expectedHeight / 2D,
                nodes[index].Y, 6);
        }
    }
}
