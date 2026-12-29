namespace OfficeIMO.Drawing;

// The process, hierarchy and cycle as PowerPoint lays them out from the layout definitions OfficeIMO writes.
internal static partial class OfficeDiagramDrawingRenderer {
    // Fractions of the width of an item, shared with the layout definitions.
    internal const double ProcessGap = 0.35D;
    internal const double ProcessNodeHeight = 0.6D;
    internal const double CycleGap = 0.4D;
    internal const double HierarchyGap = 0.15D;
    internal const double HierarchyLevelGap = 0.25D;
    internal const double HierarchyNodeHeight = 0.5D;

    // An arrow's thickness is a fraction of the gap, its padding a fraction of the distance it spans.
    internal const double ProcessArrowThickness = 1.2D;
    internal const double ProcessArrowPadding = 0.15D;
    internal const double CycleArrowThickness = 0.7D;
    internal const double CycleArrowPadding = 0.25D;

    // Largest font sizes in points, and the text margin for each point of the font size.
    internal const double ProcessFontSize = 50D;
    internal const double HierarchyFontSize = 30D;
    internal const double CycleFontSize = 42D;
    internal const double TextMargin = 0.1D;

    // Leaves room for rounding, because a drawing rejects a shape that is larger than its frame.
    private const double Fill = 1D - 1E-9D;
    private const double MinimumFontSize = 5D;
    private const double OutlineWidth = 1.5D;
    // Text stays inside the corners of a rounded rectangle and inside an ellipse.
    private const double RoundedCornerInset = 0.16667D * 0.29289D;
    private const double EllipseInset = 0.14645D;

    private static bool FollowsLayoutDefinition(OfficeDiagramKind kind) =>
        kind is OfficeDiagramKind.Process or OfficeDiagramKind.Hierarchy or OfficeDiagramKind.PictureOrgChart or OfficeDiagramKind.Cycle;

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
        double left = 0D, right = 0D, top = 0D, bottom = 0D;
        var centers = new OfficePoint[count];
        for (int index = 0; index < count; index++) {
            double angle = 2D * Math.PI * index / count;
            centers[index] = new OfficePoint(radius * Math.Sin(angle), -radius * Math.Cos(angle));
            left = index == 0 ? centers[index].X : Math.Min(left, centers[index].X);
            right = index == 0 ? centers[index].X : Math.Max(right, centers[index].X);
            top = index == 0 ? centers[index].Y : Math.Min(top, centers[index].Y);
            bottom = index == 0 ? centers[index].Y : Math.Max(bottom, centers[index].Y);
        }
        // The circles, not the arrows between them, fill the frame.
        double size = Math.Min(snapshot.WidthPoints / (right - left + 1D), snapshot.HeightPoints / (bottom - top + 1D)) * Fill;
        var result = new List<NodeBox>(count);
        foreach (OfficePoint center in centers) {
            result.Add(new NodeBox(snapshot.WidthPoints / 2D + (center.X - (left + right) / 2D - 0.5D) * size,
                snapshot.HeightPoints / 2D + (center.Y - (top + bottom) / 2D - 0.5D) * size, size, size));
        }
        return result;
    }

    /// <summary>The radius of the ring through the centers of the circles, as a fraction of their size.</summary>
    private static double CycleRadius(int count) =>
        count < 2 ? 0D : (1D + CycleGap) / 2D / Math.Sin(Math.PI / count);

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

    private static void AddLayoutNodes(OfficeDrawing drawing, DiagramScene snapshot, IReadOnlyList<NodeBox> nodes) {
        bool ellipse = snapshot.Kind == OfficeDiagramKind.Cycle;
        double width = nodes[0].Width, height = nodes[0].Height, smaller = Math.Min(width, height);
        double insetX = ellipse ? width * EllipseInset : smaller * RoundedCornerInset;
        double insetY = ellipse ? height * EllipseInset : insetX;
        string fontFamily = snapshot.Style?.FontFamily ?? "Calibri";
        double fontSize = CommonFontSize(snapshot.Nodes, fontFamily, width - 2D * insetX, height - 2D * insetY,
            snapshot.Kind switch {
                OfficeDiagramKind.Hierarchy => HierarchyFontSize,
                OfficeDiagramKind.Cycle => CycleFontSize,
                _ => ProcessFontSize
            });
        double textX = insetX + fontSize * TextMargin, textY = insetY + fontSize * TextMargin;
        IReadOnlyList<OfficeColor> colors = snapshot.Style?.NodeColors ?? NodeColors;
        for (int index = 0; index < nodes.Count; index++) {
            OfficeShape shape = ellipse ? OfficeShape.Ellipse(width, height)
                : OfficeShape.RoundedRectangle(width, height, smaller * 0.16667D);
            // The outline has the color of the fill, as in the style the diagram is written with.
            shape.FillColor = shape.StrokeColor = colors[index % colors.Count];
            shape.StrokeWidth = OutlineWidth;
            AddInside(drawing, shape, nodes[index].X, nodes[index].Y);
            drawing.AddText(snapshot.Nodes[index], nodes[index].X + textX, nodes[index].Y + textY,
                Math.Max(0.1D, width - 2D * textX), Math.Max(0.1D, height - 2D * textY),
                new OfficeFontInfo(fontFamily, fontSize), snapshot.Style?.NodeTextColor ?? OfficeColor.White,
                OfficeAlignment.Center, lineHeight: LineHeight(fontSize),
                verticalAlignment: OfficeTextVerticalAlignment.Center, wrapText: true, shrinkToFit: true);
        }
    }

    // Lines are set at nine tenths of the usual distance.
    private static double LineHeight(double fontSize) => fontSize * 1.2D * 0.9D;

    /// <summary>The largest whole font size at which every label fits its item without breaking a word.</summary>
    private static double CommonFontSize(IReadOnlyList<string> labels, string fontFamily, double width, double height, double maximum) {
        var measurer = OfficeTextMeasurer.Create(new OfficeFontInfo(fontFamily, maximum));
        // Widths grow in proportion to the font size, so one style is enough.
        double Measure(string? text, double size) => measurer.MeasureWidth(text, measurer.DefaultStyle)
            * OfficeTextMeasurer.PointsPerInch / OfficeTextMeasurer.DefaultDpi * size / maximum;
        string[][] words = labels.Select(label => label.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries)).ToArray();
        bool Fits(double size) {
            double availableWidth = width - 2D * size * TextMargin, availableHeight = height - 2D * size * TextMargin;
            if (availableWidth <= 0D || LineHeight(size) > availableHeight) return false;
            for (int index = 0; index < labels.Count; index++) {
                if (words[index].Any(word => Measure(word, size) > availableWidth)
                    || OfficeTextLayoutEngine.WrapLines(labels[index], size, availableWidth, Measure).Count * LineHeight(size) > availableHeight) return false;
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
