namespace OfficeIMO.Drawing;

/// <summary>Renders semantic diagram snapshots as reusable drawing primitives.</summary>
internal static partial class OfficeDiagramDrawingRenderer {
    private static readonly OfficeColor[] NodeColors = {
        OfficeColor.FromRgb(37, 99, 235),
        OfficeColor.FromRgb(14, 116, 144),
        OfficeColor.FromRgb(79, 70, 229),
        OfficeColor.FromRgb(2, 132, 199)
    };

    /// <summary>Renders a semantic diagram into a fixed-size vector drawing.</summary>
    public static OfficeDrawing Render(OfficeDiagramSnapshot snapshot) =>
        Render(snapshot, includeBackground: true);

    /// <summary>Renders a semantic diagram into a fixed-size vector drawing.</summary>
    /// <param name="snapshot">Diagram content and layout kind.</param>
    /// <param name="includeBackground">Whether to add the standalone white canvas background.</param>
    public static OfficeDrawing Render(OfficeDiagramSnapshot snapshot,
        bool includeBackground) {
        ArgumentNullException.ThrowIfNull(snapshot);
        return RenderScene(new DiagramScene(snapshot), includeBackground);
    }

    private static OfficeDrawing RenderScene(DiagramScene snapshot, bool includeBackground) {
        var drawing = new OfficeDrawing(snapshot.WidthPoints,
            snapshot.HeightPoints);
        if (includeBackground) {
            drawing.AddShape(new OfficeShape {
                Kind = OfficeShapeKind.Rectangle,
                Width = snapshot.WidthPoints,
                Height = snapshot.HeightPoints,
                FillColor = OfficeColor.White
            }, 0D, 0D);
        }

        List<NodeBox> nodes = snapshot.Kind switch {
            OfficeDiagramKind.Hierarchy or OfficeDiagramKind.PictureOrgChart => LayoutHierarchy(snapshot),
            OfficeDiagramKind.Cycle => LayoutCycle(snapshot),
            OfficeDiagramKind.ChevronProcess or OfficeDiagramKind.VerticalProcess or
                OfficeDiagramKind.HorizontalList => LayoutPositioned(snapshot),
            OfficeDiagramKind.List => LayoutList(snapshot),
            OfficeDiagramKind.Matrix => LayoutMatrix(snapshot),
            OfficeDiagramKind.Pyramid => LayoutPyramid(snapshot),
            OfficeDiagramKind.Relationship => LayoutRelationship(snapshot),
            _ => LayoutProcess(snapshot)
        };
        if (snapshot.Kind == OfficeDiagramKind.Process) AddProcessArrows(drawing, snapshot, nodes);
        else if (snapshot.Kind is OfficeDiagramKind.Hierarchy or OfficeDiagramKind.PictureOrgChart) AddHierarchyLines(drawing, snapshot, nodes);
        else if (snapshot.Kind == OfficeDiagramKind.Cycle) AddCycleArrows(drawing, snapshot, nodes);
        if (FollowsLayoutDefinition(snapshot.Kind)) AddLayoutNodes(drawing, snapshot, nodes);
        else AddNodes(drawing, snapshot, nodes);
        return drawing;
    }

    /// <summary>
    /// How far a chevron's tip reaches, as a fraction of its shorter side. The preset's own half leaves almost no room
    /// for text once a process has five or more steps.
    /// </summary>
    internal const double ChevronTip = 0.25D;

    /// <summary>
    /// The shaft of a vertical process arrow, as a fraction of its width. The preset's half makes the wide, short
    /// arrows of a multi-step process look squat and leaves little room for text.
    /// </summary>
    internal const double VerticalArrowShaft = 0.7D;

    // Fractions of the diagram frame drive both the native constraints and the persisted drawing.
    internal static (string Shape, double X, double Y, double Width, double Height) NodeFrame(
        OfficeDiagramKind type, int index, int count) {
        double center = (index + 0.5D) / count;
        return type switch {
            OfficeDiagramKind.VerticalProcess => ("downArrow", 0.5D, center, 0.44D, 0.94D / count),
            OfficeDiagramKind.ChevronProcess => ("chevron", center, 0.5D, 0.98D / count, 0.42D),
            _ => ("roundRect", center, 0.5D, 0.9D / count, 0.58D)
        };
    }

    private static List<NodeBox> LayoutPositioned(DiagramScene snapshot) {
        var nodes = new List<NodeBox>(snapshot.Nodes.Count);
        for (int i = 0; i < snapshot.Nodes.Count; i++) {
            var frame = NodeFrame(snapshot.Kind, i, snapshot.Nodes.Count);
            nodes.Add(new NodeBox((frame.X - frame.Width / 2) * snapshot.WidthPoints,
                (frame.Y - frame.Height / 2) * snapshot.HeightPoints,
                frame.Width * snapshot.WidthPoints, frame.Height * snapshot.HeightPoints));
        }
        return nodes;
    }

    private static List<NodeBox> LayoutList(
        DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        double cellHeight = snapshot.HeightPoints / count;
        double nodeWidth = Math.Max(1D, snapshot.WidthPoints - 20D);
        double nodeHeight = Math.Min(Math.Max(10D, cellHeight * 0.68D),
            Math.Max(1D, cellHeight - 6D));
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            result.Add(new NodeBox(
                (snapshot.WidthPoints - nodeWidth) / 2D,
                index * cellHeight + (cellHeight - nodeHeight) / 2D,
                nodeWidth, nodeHeight));
        }
        return result;
    }

    private static List<NodeBox> LayoutMatrix(
        DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        int columns = Math.Max(1, checked((int)Math.Ceiling(Math.Sqrt(count))));
        int rows = checked((count + columns - 1) / columns);
        double cellWidth = snapshot.WidthPoints / columns;
        double cellHeight = snapshot.HeightPoints / rows;
        double nodeWidth = Math.Min(Math.Max(12D, cellWidth * 0.78D),
            Math.Max(1D, cellWidth - 8D));
        double nodeHeight = Math.Min(Math.Max(10D, cellHeight * 0.7D),
            Math.Max(1D, cellHeight - 8D));
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            int row = index / columns;
            int column = index % columns;
            result.Add(new NodeBox(
                column * cellWidth + (cellWidth - nodeWidth) / 2D,
                row * cellHeight + (cellHeight - nodeHeight) / 2D,
                nodeWidth, nodeHeight));
        }
        return result;
    }

    private static List<NodeBox> LayoutPyramid(
        DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            OfficeDiagramNodeBounds bounds =
                OfficeDiagramLayoutGeometry.GetPyramidNodeBounds(
                    count, index, snapshot.WidthPoints,
                    snapshot.HeightPoints);
            result.Add(new NodeBox(bounds.X, bounds.Y,
                bounds.Width, bounds.Height));
        }
        return result;
    }

    private static List<NodeBox> LayoutRelationship(
        DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        double nodeWidth = Math.Min(snapshot.WidthPoints * 0.27D,
            Math.Max(16D, snapshot.WidthPoints / Math.Max(2.8D, count)));
        double nodeHeight = Math.Min(snapshot.HeightPoints * 0.25D,
            Math.Max(12D, snapshot.HeightPoints / Math.Max(3D, count)));
        nodeWidth = Math.Min(nodeWidth, snapshot.WidthPoints);
        nodeHeight = Math.Min(nodeHeight, snapshot.HeightPoints);
        double centerX = snapshot.WidthPoints / 2D;
        double centerY = snapshot.HeightPoints / 2D;
        var result = new List<NodeBox>(count) {
            new NodeBox(centerX - nodeWidth / 2D, centerY - nodeHeight / 2D,
                nodeWidth, nodeHeight)
        };
        if (count == 1) return result;
        double radiusX = Math.Max(0D, (snapshot.WidthPoints - nodeWidth) * 0.43D);
        double radiusY = Math.Max(0D, (snapshot.HeightPoints - nodeHeight) * 0.4D);
        for (int index = 1; index < count; index++) {
            double angle = -Math.PI / 2D + 2D * Math.PI * (index - 1) / (count - 1);
            result.Add(new NodeBox(
                centerX + radiusX * Math.Cos(angle) - nodeWidth / 2D,
                centerY + radiusY * Math.Sin(angle) - nodeHeight / 2D,
                nodeWidth, nodeHeight));
        }
        return result;
    }

    private static void AddNodes(OfficeDrawing drawing,
        DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        for (int index = 0; index < nodes.Count; index++) {
            NodeBox node = nodes[index];
            OfficeShape shape;
            if (snapshot.Kind == OfficeDiagramKind.Relationship) {
                shape = OfficeShape.Ellipse(node.Width, node.Height);
            } else if (snapshot.Kind == OfficeDiagramKind.ChevronProcess) {
                double tip = Math.Min(node.Width, node.Height) * ChevronTip;
                shape = OfficeShape.Polygon(new OfficePoint(0, 0), new OfficePoint(node.Width - tip, 0),
                    new OfficePoint(node.Width, node.Height / 2), new OfficePoint(node.Width - tip, node.Height),
                    new OfficePoint(0, node.Height), new OfficePoint(tip, node.Height / 2));
            } else if (snapshot.Kind == OfficeDiagramKind.VerticalProcess) {
                double shoulder = node.Height - Math.Min(node.Height, node.Width) * 0.5D;
                double inset = node.Width * (1D - VerticalArrowShaft) / 2D;
                shape = OfficeShape.Polygon(new OfficePoint(inset, 0), new OfficePoint(node.Width - inset, 0),
                    new OfficePoint(node.Width - inset, shoulder), new OfficePoint(node.Width, shoulder),
                    new OfficePoint(node.Width / 2, node.Height), new OfficePoint(0, shoulder), new OfficePoint(inset, shoulder));
            } else if (snapshot.Kind == OfficeDiagramKind.Pyramid) {
                double inset = Math.Min(node.Width * 0.13D, node.Height * 0.4D);
                shape = OfficeShape.Polygon(
                    new OfficePoint(inset, 0D),
                    new OfficePoint(node.Width - inset, 0D),
                    new OfficePoint(node.Width, node.Height),
                    new OfficePoint(0D, node.Height));
            } else {
                shape = OfficeShape.RoundedRectangle(node.Width, node.Height,
                    Math.Min(8D, Math.Min(node.Width, node.Height) * 0.18D));
            }
            IReadOnlyList<OfficeColor> nodeColors = snapshot.Style?.NodeColors
                ?? NodeColors;
            shape.FillColor = nodeColors[index % nodeColors.Count];
            shape.StrokeColor = snapshot.Style?.NodeOutlineColor
                ?? OfficeColor.White;
            shape.StrokeWidth = 1.25D;
            drawing.AddShape(shape, node.X, node.Y);
            double fontSize = Math.Max(6D, Math.Min(12D,
                Math.Min(node.Height * 0.28D, node.Width * 0.09D)));
            drawing.AddText(snapshot.Nodes[index], node.X + 3D,
                node.Y + 2D, Math.Max(1D, node.Width - 6D),
                Math.Max(1D, node.Height - 4D),
                new OfficeFontInfo(snapshot.Style?.FontFamily ?? "Calibri",
                    fontSize, OfficeFontStyle.Bold),
                snapshot.Style?.NodeTextColor ?? OfficeColor.White,
                OfficeAlignment.Center, verticalAlignment:
                OfficeTextVerticalAlignment.Center, wrapText: true,
                shrinkToFit: true);
        }
    }

    private sealed class DiagramScene {
        internal DiagramScene(OfficeDiagramSnapshot snapshot) {
            WidthPoints = snapshot.Width.ToPoints();
            HeightPoints = snapshot.Height.ToPoints();
            Kind = snapshot.Kind;
            Nodes = snapshot.Nodes;
            Style = snapshot.Style;
        }

        internal double WidthPoints { get; }
        internal double HeightPoints { get; }
        internal OfficeDiagramKind Kind { get; }
        internal IReadOnlyList<string> Nodes { get; }
        internal OfficeDiagramStyle? Style { get; }
    }

    private readonly struct NodeBox {
        internal NodeBox(double x, double y, double width, double height) {
            X = x;
            Y = y;
            Width = width;
            Height = height;
        }

        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal double CenterX => X + Width / 2D;
        internal double CenterY => Y + Height / 2D;
    }
}
