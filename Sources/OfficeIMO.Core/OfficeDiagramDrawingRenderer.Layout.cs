namespace OfficeIMO.Drawing;

// The diagrams as PowerPoint lays them out from the layout definitions OfficeIMO writes.
internal static partial class OfficeDiagramDrawingRenderer {
    // Fractions of the width of an item, shared with the layout definitions.
    internal const double ProcessGap = 0.35D;
    internal const double ProcessNodeHeight = 0.6D;
    internal const double CycleGap = 0.4D;
    internal const double HierarchyGap = 0.15D;
    internal const double HierarchyLevelGap = 0.25D;
    internal const double HierarchyNodeHeight = 0.5D;
    internal const double MatrixGap = 0.1D;
    internal const double MatrixNodeHeight = 0.6D;
    internal const double RelationshipGap = 0.12D;
    // A fraction of the height of an item.
    internal const double ListGap = 0.18D;

    // An arrow's thickness is a fraction of the gap, its padding a fraction of the distance it spans.
    internal const double ProcessArrowThickness = 1.2D;
    internal const double ProcessArrowPadding = 0.15D;
    internal const double CycleArrowThickness = 0.7D;
    internal const double CycleArrowPadding = 0.25D;

    // Largest font sizes in points, and the text margin for each point of the font size.
    internal const double ProcessFontSize = 50D;
    internal const double HierarchyFontSize = 30D;
    internal const double CycleFontSize = 42D;
    internal const double ListFontSize = 42D;
    internal const double MatrixFontSize = 65D;
    internal const double PyramidFontSize = 34D;
    internal const double RelationshipFontSize = 38D;
    internal const double PositionedFontSize = 40D;
    internal const double TextMargin = 0.1D;

    // Leaves room for rounding, because a drawing rejects a shape that is larger than its frame.
    private const double Fill = 1D - 1E-9D;
    private const double MinimumFontSize = 5D;
    private const double OutlineWidth = 1.5D;
    // Text stays inside the corners of a rounded rectangle and inside an ellipse.
    private const double RoundedCorner = 0.16667D;
    private const double EllipseInset = 0.14645D;

    private static List<NodeBox> LayoutProcess(DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        double width = Math.Min(snapshot.WidthPoints / (count + ProcessGap * (count - 1)),
            snapshot.HeightPoints / ProcessNodeHeight) * Fill;
        double height = width * ProcessNodeHeight;
        double step = width * (1D + ProcessGap);
        double left = (snapshot.WidthPoints - width - step * (count - 1)) / 2D;
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            result.Add(new NodeBox(left + index * step, (snapshot.HeightPoints - height) / 2D, width, height));
        }
        return result;
    }

    private static List<NodeBox> LayoutHierarchy(DiagramScene snapshot) {
        int children = snapshot.Nodes.Count - 1;
        double rowWidth = children > 1 ? children + HierarchyGap * (children - 1) : 1D;
        double totalHeight = children > 0 ? 2D * HierarchyNodeHeight + HierarchyLevelGap : HierarchyNodeHeight;
        double width = Math.Min(snapshot.WidthPoints / rowWidth, snapshot.HeightPoints / totalHeight) * Fill;
        double height = width * HierarchyNodeHeight;
        double top = (snapshot.HeightPoints - width * totalHeight) / 2D;
        var result = new List<NodeBox>(snapshot.Nodes.Count) {
            new NodeBox((snapshot.WidthPoints - width) / 2D, top, width, height)
        };
        double left = (snapshot.WidthPoints - width * rowWidth) / 2D;
        for (int index = 0; index < children; index++) {
            result.Add(new NodeBox(left + index * width * (1D + HierarchyGap),
                top + height + width * HierarchyLevelGap, width, height));
        }
        return result;
    }

    private static List<NodeBox> LayoutCycle(DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        double radius = CycleRadius(count);
        return FitCircles(snapshot, Enumerable.Range(0, count).Select(index => {
            double angle = 2D * Math.PI * index / count;
            return new OfficePoint(radius * Math.Sin(angle), -radius * Math.Cos(angle));
        }).ToArray());
    }

    /// <summary>Fits circles of the size one into the frame; arrows between them don't count.</summary>
    private static List<NodeBox> FitCircles(DiagramScene snapshot, IReadOnlyCollection<OfficePoint> centers) {
        double left = centers.Min(center => center.X), right = centers.Max(center => center.X);
        double top = centers.Min(center => center.Y), bottom = centers.Max(center => center.Y);
        double size = Math.Min(snapshot.WidthPoints / (right - left + 1D), snapshot.HeightPoints / (bottom - top + 1D)) * Fill;
        return centers.Select(center => new NodeBox(snapshot.WidthPoints / 2D + (center.X - (left + right) / 2D - 0.5D) * size,
            snapshot.HeightPoints / 2D + (center.Y - (top + bottom) / 2D - 0.5D) * size, size, size)).ToList();
    }

    /// <summary>The radius of the ring through the centers of the circles, as a fraction of their size.</summary>
    private static double CycleRadius(int count) =>
        count < 2 ? 0D : (1D + CycleGap) / 2D / Math.Sin(Math.PI / count);

    private static List<NodeBox> LayoutList(DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        double height = snapshot.HeightPoints / (count + ListGap * (count - 1)) * Fill;
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            result.Add(new NodeBox(0D, index * height * (1D + ListGap), snapshot.WidthPoints * Fill, height));
        }
        return result;
    }

    internal static int MatrixColumns(int count) => (int)Math.Ceiling(Math.Sqrt(Math.Max(1, count)));

    private static List<NodeBox> LayoutMatrix(DiagramScene snapshot) {
        int count = snapshot.Nodes.Count, columns = MatrixColumns(count), rows = (count + columns - 1) / columns;
        double totalWidth = columns + MatrixGap * (columns - 1), totalHeight = rows * MatrixNodeHeight + MatrixGap * (rows - 1);
        double width = Math.Min(snapshot.WidthPoints / totalWidth, snapshot.HeightPoints / totalHeight) * Fill;
        double left = (snapshot.WidthPoints - width * totalWidth) / 2D, top = (snapshot.HeightPoints - width * totalHeight) / 2D;
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            result.Add(new NodeBox(left + index % columns * width * (1D + MatrixGap),
                top + index / columns * width * (MatrixNodeHeight + MatrixGap), width, width * MatrixNodeHeight));
        }
        return result;
    }

    private static List<NodeBox> LayoutPyramid(DiagramScene snapshot) {
        int count = snapshot.Nodes.Count;
        double height = snapshot.HeightPoints / count * Fill;
        var result = new List<NodeBox>(count);
        for (int index = 0; index < count; index++) {
            double width = snapshot.WidthPoints * (index + 1) / count * Fill;
            result.Add(new NodeBox((snapshot.WidthPoints - width) / 2D, index * height, width, height));
        }
        return result;
    }

    private static List<NodeBox> LayoutRelationship(DiagramScene snapshot) {
        int count = snapshot.Nodes.Count, outer = count - 1;
        // The ring keeps its distance from the center, and its circles keep the same distance from each other.
        double radius = 1D + RelationshipGap;
        if (outer > 1) radius = Math.Max(radius, radius / 2D / Math.Sin(Math.PI / outer));
        var centers = new List<OfficePoint>(count) { new OfficePoint(0D, 0D) };
        for (int index = 0; index < outer; index++) {
            double angle = 2D * Math.PI * index / outer;
            centers.Add(new OfficePoint(radius * Math.Sin(angle), -radius * Math.Cos(angle)));
        }
        return FitCircles(snapshot, centers);
    }

    private static void AddProcessArrows(OfficeDrawing drawing, DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        for (int index = 1; index < nodes.Count; index++) {
            double gap = nodes[index].X - nodes[index - 1].X - nodes[index - 1].Width;
            AddBlockArrow(drawing, snapshot, nodes[index].X - gap / 2D, nodes[index].CenterY,
                gap * (1D - 2D * ProcessArrowPadding), gap * ProcessArrowThickness, 0D);
        }
    }

    private static void AddCycleArrows(OfficeDrawing drawing, DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        if (nodes.Count < 2) return;
        double size = nodes[0].Width;
        double radius = CycleRadius(nodes.Count) * size;
        // An arrow spans the part of the ring between two circles.
        double half = Math.PI / nodes.Count - 2D * Math.Asin(size / 4D / radius);
        double distance = 2D * radius * Math.Sin(half);
        for (int index = 0; index < nodes.Count; index++) {
            double angle = 2D * Math.PI * (index + 0.5D) / nodes.Count;
            double reach = radius * Math.Cos(half);
            AddBlockArrow(drawing, snapshot, nodes[0].CenterX + reach * Math.Sin(angle),
                nodes[0].CenterY + radius - reach * Math.Cos(angle), distance * (1D - 2D * CycleArrowPadding),
                size * CycleGap * CycleArrowThickness, angle);
        }
    }

    /// <summary>Adds a filled arrow; an angle of zero points to the right.</summary>
    private static void AddBlockArrow(OfficeDrawing drawing, DiagramScene snapshot, double centerX, double centerY,
        double length, double thickness, double angle) {
        double neck = length / 2D - Math.Min(length, thickness) * 0.5D;
        double shaft = thickness * 0.3D;
        double cos = Math.Cos(angle), sin = Math.Sin(angle);
        OfficePoint[] points = new[] {
            (X: -length / 2D, Y: -shaft), (X: neck, Y: -shaft), (X: neck, Y: -thickness / 2D), (X: length / 2D, Y: 0D),
            (X: neck, Y: thickness / 2D), (X: neck, Y: shaft), (X: -length / 2D, Y: shaft)
        }.Select(point => new OfficePoint(centerX + point.X * cos - point.Y * sin, centerY + point.X * sin + point.Y * cos)).ToArray();
        double left = points.Min(point => point.X), top = points.Min(point => point.Y);
        OfficeShape arrow = OfficeShape.Polygon(points.Select(point => new OfficePoint(point.X - left, point.Y - top)));
        arrow.FillColor = arrow.StrokeColor = ConnectorColor(snapshot);
        arrow.StrokeWidth = OutlineWidth;
        AddInside(drawing, arrow, left, top);
    }

    private static void AddHierarchyLines(OfficeDrawing drawing, DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        if (nodes.Count < 2) return;
        NodeBox root = nodes[0];
        double bottom = root.Y + root.Height;
        // The line along the parent is drawn once instead of once for each item.
        double left = Math.Min(root.CenterX, nodes[1].CenterX), right = Math.Max(root.CenterX, nodes[nodes.Count - 1].CenterX);
        if (right - left > 0.001D) AddLine(drawing, snapshot, left, bottom, right, bottom);
        for (int index = 1; index < nodes.Count; index++) {
            AddLine(drawing, snapshot, nodes[index].CenterX, bottom, nodes[index].CenterX, nodes[index].Y);
        }
    }

    private static void AddRelationshipLines(OfficeDrawing drawing, DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        NodeBox center = nodes[0];
        foreach (NodeBox node in nodes.Skip(1)) {
            double x = node.CenterX - center.CenterX, y = node.CenterY - center.CenterY;
            double reach = center.Width / 2D / Math.Sqrt(x * x + y * y);
            AddLine(drawing, snapshot, center.CenterX + x * reach, center.CenterY + y * reach, node.CenterX - x * reach, node.CenterY - y * reach);
        }
    }

    private static void AddLine(OfficeDrawing drawing, DiagramScene snapshot, double x1, double y1, double x2, double y2) {
        OfficeShape line = OfficeShape.Line(x1, y1, x2, y2);
        line.StrokeColor = ConnectorColor(snapshot);
        line.StrokeWidth = OutlineWidth;
        AddInside(drawing, line, Math.Min(x1, x2), Math.Min(y1, y2));
    }

    /// <summary>Keeps a shape in the frame, which the arrows of two items in a narrow frame would leave.</summary>
    private static void AddInside(OfficeDrawing drawing, OfficeShape shape, double x, double y) =>
        drawing.AddShape(shape, Math.Max(0D, Math.Min(x, (drawing.Width - shape.Width) * Fill)),
            Math.Max(0D, Math.Min(y, (drawing.Height - shape.Height) * Fill)));

    private static OfficeColor ConnectorColor(DiagramScene snapshot) =>
        snapshot.Style?.ConnectorColor ?? OfficeColor.FromRgb(100, 116, 139);

    private static void AddNodes(OfficeDrawing drawing, DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        OfficeDiagramKind kind = snapshot.Kind;
        string fontFamily = snapshot.Style?.FontFamily ?? "Calibri";
        IReadOnlyList<OfficeColor> colors = snapshot.Style?.NodeColors ?? NodeColors;
        double fontSize = 0D;
        for (int index = 0; index < nodes.Count; index++) {
            NodeBox node = nodes[index];
            OfficeShape shape = CreateNodeShape(kind, node, index);
            shape.FillColor = colors[index % colors.Count];
            // The outline has the color of the fill, except between the levels of a pyramid.
            shape.StrokeColor = kind == OfficeDiagramKind.Pyramid ? snapshot.Style?.NodeOutlineColor ?? OfficeColor.White : shape.FillColor;
            shape.StrokeWidth = OutlineWidth;
            AddInside(drawing, shape, node.X, node.Y);

            NodeBox text = TextArea(kind, node.Width, node.Height, index);
            double margin = kind == OfficeDiagramKind.Pyramid && index == 0 ? 0D : TextMargin;
            // The levels of a pyramid, and the center of a relationship, have a font size of their own.
            if (kind == OfficeDiagramKind.Pyramid || kind == OfficeDiagramKind.Relationship && index == 0) {
                fontSize = CommonFontSize(new[] { snapshot.Nodes[index] }, fontFamily, text.Width, text.Height, MaximumFontSize(kind), margin);
            } else if (index == 0 || kind == OfficeDiagramKind.Relationship && index == 1) {
                fontSize = CommonFontSize(snapshot.Nodes.Skip(index).ToArray(), fontFamily, text.Width, text.Height, MaximumFontSize(kind), margin);
            }
            // A margin never takes more than half of a very small item.
            margin = Math.Min(margin * fontSize, Math.Min(text.Width, text.Height) / 4D);
            drawing.AddText(snapshot.Nodes[index], node.X + text.X + margin, node.Y + text.Y + margin,
                text.Width - 2D * margin, text.Height - 2D * margin,
                new OfficeFontInfo(fontFamily, fontSize), snapshot.Style?.NodeTextColor ?? OfficeColor.White,
                OfficeAlignment.Center, lineHeight: LineHeight(fontSize),
                verticalAlignment: OfficeTextVerticalAlignment.Center, wrapText: true, shrinkToFit: true);
        }
    }

    private static OfficeShape CreateNodeShape(OfficeDiagramKind kind, NodeBox node, int index) {
        double width = node.Width, height = node.Height, smaller = Math.Min(width, height);
        switch (kind) {
            case OfficeDiagramKind.Cycle:
            case OfficeDiagramKind.Relationship:
                return OfficeShape.Ellipse(width, height);
            case OfficeDiagramKind.List:
                return OfficeShape.Rectangle(width, height);
            case OfficeDiagramKind.ChevronProcess:
                double tip = smaller * ChevronTip;
                return OfficeShape.Polygon(new OfficePoint(0, 0), new OfficePoint(width - tip, 0),
                    new OfficePoint(width, height / 2), new OfficePoint(width - tip, height),
                    new OfficePoint(0, height), new OfficePoint(tip, height / 2));
            case OfficeDiagramKind.VerticalProcess:
                double shoulder = height - smaller * 0.5D;
                double side = width * (1D - VerticalArrowShaft) / 2D;
                return OfficeShape.Polygon(new OfficePoint(side, 0), new OfficePoint(width - side, 0),
                    new OfficePoint(width - side, shoulder), new OfficePoint(width, shoulder),
                    new OfficePoint(width / 2, height), new OfficePoint(0, shoulder), new OfficePoint(side, shoulder));
            case OfficeDiagramKind.Pyramid:
                double slope = width / 2D / (index + 1);
                return index == 0
                    ? OfficeShape.Polygon(new OfficePoint(width / 2D, 0D), new OfficePoint(width, height), new OfficePoint(0D, height))
                    : OfficeShape.Polygon(new OfficePoint(slope, 0D), new OfficePoint(width - slope, 0D),
                        new OfficePoint(width, height), new OfficePoint(0D, height));
            default:
                return OfficeShape.RoundedRectangle(width, height, smaller * RoundedCorner);
        }
    }

    /// <summary>The text rectangle of the item's shape, before the text margins.</summary>
    private static NodeBox TextArea(OfficeDiagramKind kind, double width, double height, int index) {
        double smaller = Math.Min(width, height);
        switch (kind) {
            case OfficeDiagramKind.Cycle:
            case OfficeDiagramKind.Relationship:
                return new NodeBox(width * EllipseInset, height * EllipseInset, width * (1D - 2D * EllipseInset), height * (1D - 2D * EllipseInset));
            case OfficeDiagramKind.List:
                return new NodeBox(0D, 0D, width, height);
            case OfficeDiagramKind.ChevronProcess:
                double tip = smaller * ChevronTip;
                return new NodeBox(tip, 0D, width - 2D * tip, height);
            case OfficeDiagramKind.VerticalProcess:
                // The text reaches into the head as far as the head is as wide as the shaft.
                return new NodeBox(width * (1D - VerticalArrowShaft) / 2D, 0D, width * VerticalArrowShaft,
                    height - smaller * 0.5D * VerticalArrowShaft);
            case OfficeDiagramKind.Pyramid:
                double inset = 1D / 3D / (index + 1);
                return new NodeBox(width * inset, height * inset, width * (1D - 2D * inset), height * (1D - inset));
            default:
                double corner = smaller * RoundedCorner * 0.29289D;
                return new NodeBox(corner, corner, width - 2D * corner, height - 2D * corner);
        }
    }

    private static double MaximumFontSize(OfficeDiagramKind kind) => kind switch {
        OfficeDiagramKind.Hierarchy or OfficeDiagramKind.PictureOrgChart => HierarchyFontSize,
        OfficeDiagramKind.Cycle => CycleFontSize,
        OfficeDiagramKind.List => ListFontSize,
        OfficeDiagramKind.Matrix => MatrixFontSize,
        OfficeDiagramKind.Pyramid => PyramidFontSize,
        OfficeDiagramKind.Relationship => RelationshipFontSize,
        OfficeDiagramKind.ChevronProcess or OfficeDiagramKind.VerticalProcess or OfficeDiagramKind.HorizontalList => PositionedFontSize,
        _ => ProcessFontSize
    };

    /// <summary>The font size of a layout with fixed places, for its stored drawing.</summary>
    internal static double PositionedTextSize(OfficeDiagramKind kind, IReadOnlyList<string> labels, string fontFamily, double width, double height) {
        var frame = NodeFrame(kind, 0, labels.Count);
        NodeBox text = TextArea(kind, frame.Width * width, frame.Height * height, 0);
        return CommonFontSize(labels, fontFamily, text.Width, text.Height, PositionedFontSize, TextMargin);
    }

    // Lines are set at nine tenths of the usual distance.
    private static double LineHeight(double fontSize) => fontSize * 1.2D * 0.9D;

    /// <summary>The largest whole font size at which every label fits its item without breaking a word.</summary>
    private static double CommonFontSize(IReadOnlyList<string> labels, string fontFamily, double width, double height,
        double maximum, double margin) {
        var measurer = OfficeTextMeasurer.Create(new OfficeFontInfo(fontFamily, maximum));
        // Widths grow in proportion to the font size, so one style is enough.
        double Measure(string? text, double size) => measurer.MeasureWidth(text, measurer.DefaultStyle)
            * OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi * size / maximum;
        string[][] words = labels.Select(label => label.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).ToArray();
        bool Fits(double size) {
            double availableWidth = width - 2D * size * margin, availableHeight = height - 2D * size * margin;
            if (availableWidth <= 0D || LineHeight(size) > availableHeight) return false;
            for (int index = 0; index < labels.Count; index++) {
                if (words[index].Any(word => Measure(word, size) > availableWidth)) return false;
                try {
                    if (OfficeTextLayoutEngine.WrapLines(labels[index], size, availableWidth, Measure).Count * LineHeight(size) > availableHeight) return false;
                } catch (InvalidDataException) {
                    // The label is too long to be wrapped, so it gets the smallest size.
                    return false;
                }
            }
            return true;
        }
        double low = MinimumFontSize, high = maximum;
        while (low < high) {
            double middle = Math.Ceiling((low + high) / 2D);
            if (Fits(middle)) low = middle;
            else high = middle - 1D;
        }
        return low;
    }
}
