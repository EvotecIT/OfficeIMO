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
        else if (snapshot.Kind == OfficeDiagramKind.Relationship) AddRelationshipLines(drawing, snapshot, nodes);
        AddNodes(drawing, snapshot, nodes);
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
