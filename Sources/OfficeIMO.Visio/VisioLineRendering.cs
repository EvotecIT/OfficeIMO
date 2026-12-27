using OfficeIMO.Drawing;

namespace OfficeIMO.Visio;

/// <summary>An arrowhead in the coordinates of the line that carries it, filled or stroked with the line color.</summary>
internal readonly struct VisioArrowOutline {
    internal VisioArrowOutline(VisioShapeGeometryPath path, int kind, bool filled, bool atStart, double strokeWidth) {
        Path = path; Kind = kind; Filled = filled; AtStart = atStart; StrokeWidth = strokeWidth;
    }

    internal VisioShapeGeometryPath Path { get; }
    /// <summary>Visio's number of the arrowhead.</summary>
    internal int Kind { get; }
    /// <summary>Whether it has the shape Visio gives it; the others are drawn as a filled triangle.</summary>
    internal bool IsNative => VisioLineRendering.HasNativeOutline(Kind);
    internal bool Filled { get; }
    internal bool AtStart { get; }
    /// <summary>Width of an outlined arrowhead's stroke, in the same coordinates as the path.</summary>
    internal double StrokeWidth { get; }
}

/// <summary>Dashes, rounded corners and arrowheads as Visio draws them, shared by every renderer.</summary>
internal static class VisioLineRendering {
    // Lengths in line weights. Patterns 9-15 halve the dashes and gaps of 2-8, and 16-22 double them; a dot stays a dot.
    private static readonly double[][] DashPatterns = {
        new[] { 8D, 4D }, new[] { 1D, 4D }, new[] { 8D, 4D, 1D, 4D }, new[] { 8D, 4D, 1D, 4D, 1D, 4D },
        new[] { 8D, 4D, 8D, 4D, 1D, 4D }, new[] { 20D, 4D, 8D, 4D }, new[] { 20D, 4D, 8D, 4D, 8D, 4D }
    };

    /// <summary>Alternating dash and gap lengths for a stroke of the given width, or null for a solid line.</summary>
    internal static double[]? GetDashes(int linePattern, double strokeWidth, bool roundCaps) {
        double[]? pattern = GetDashes(linePattern);
        if (pattern == null) return null;
        // Round caps reach half a width past both ends of a dash.
        for (int i = 0; i < pattern.Length; i++) pattern[i] = (pattern[i] + (!roundCaps ? 0D : i % 2 == 0 ? -1D : 1D)) * strokeWidth;
        return pattern;
    }

    /// <summary>The least stroke width in SVG pixels. Raster output draws at least one sample.</summary>
    internal const double HairlineWidth = 0.25D;

    /// <summary>Whether a group draws its own outline and text at all, and whether it does so over its members, as is Visio's default.</summary>
    internal static (bool Visible, bool OverMembers) GetGroupDisplay(VisioShape shape) => !IsGroup(shape) ? (true, false)
        : VisioFillGradient.Cell(shape, "DisplayMode") switch { "0" => (false, false), "1" => (true, false), _ => (true, true) };

    // A group whose members are all gone is still a group.
    private static bool IsGroup(VisioShape shape) => shape.Children.Count > 0 || shape.DeletedChildElements.Count > 0 ||
        string.Equals(shape.Type ?? shape.MasterShape?.Type, "Group", StringComparison.OrdinalIgnoreCase);

    /// <summary>Outlines of a shape as Visio draws them, with rounded corners and arrowheads; false when it has no native outline.</summary>
    internal static bool TryGetOutlines(VisioShape shape, double drawingToPhysical, VisioInheritedGeometryBudget budget, out List<VisioShapeGeometryPath> paths, out List<VisioArrowOutline> arrows,
        bool transparentLine = false) {
        arrows = new List<VisioArrowOutline>();
        if (!VisioShapeGeometry.TryGetRenderClosedPaths(shape, budget, out paths)) return false;
        Round(paths, shape.ThemeCells, budget);
        if (shape.LinePattern != 0 && shape.HasLineWeight && (transparentLine || shape.LineColor.A > 0))
            arrows = AddArrows(paths, Value("BeginArrow", shape.ThemeLook?.BeginArrow, 0), Value("EndArrow", shape.ThemeLook?.EndArrow, 0),
                Value("BeginArrowSize", shape.ThemeLook?.BeginArrowSize, 2), Value("EndArrowSize", shape.ThemeLook?.EndArrowSize, 2),
                shape.LineWeight, drawingToPhysical);
        return true;

        int Value(string name, int? themed, int fallback) => shape.ThemeCells == null || !shape.ThemeCells.TryGetValue(name, out string? raw) ? fallback
            : raw == VisioThemeResolver.Themed ? themed ?? fallback
            : int.TryParse(raw, System.Globalization.NumberStyles.None, System.Globalization.CultureInfo.InvariantCulture, out int value) ? value : fallback;
    }

    /// <summary>Outlines of a connector on the page. Without native outlines of its own it follows its route.</summary>
    internal static List<VisioShapeGeometryPath> GetOutlines(VisioConnector connector, double drawingToPhysical, VisioInheritedGeometryBudget budget, out List<VisioArrowOutline> arrows, out bool native) {
        native = false;
        List<VisioShapeGeometryPath>? paths = null;
        if (connector.NativeGeometry is { } geometry && geometry.AppliesTo(connector)) {
            VisioShape shape = geometry.CreateShape(connector, withInherited: true);
            if (VisioShapeGeometry.TryGetPreservedClosedPaths(shape, out paths)) {
                native = true;
                (double X, double Y) Map((double X, double Y) point) => geometry.ToPage(shape, point.X, point.Y);
                paths = paths.Select(path => new VisioShapeGeometryPath(path.Points.Select(Map).ToList(), path.NoFill, path.NoLine, path.IsClosed,
                    path.Segments?.Select(segment => segment.Map(Map)).ToList(), path.HasFlattenedCurves)).ToList();
            }
        }
        if (!native) paths = new List<VisioShapeGeometryPath> { new(VisioConnectorGeometry.GetPoints(connector), true, false, false) };
        Round(paths!, connector.ThemeCells, budget);
        arrows = AddArrows(paths!, connector.BeginArrowCode ?? connector.InheritedBeginArrowCode ?? 0, connector.EndArrowCode ?? connector.InheritedEndArrowCode ?? 0,
            Size("BeginArrowSize", connector.InheritedBeginArrowSize), Size("EndArrowSize", connector.InheritedEndArrowSize), connector.LineWeight, drawingToPhysical);
        return paths!;

        int Size(string name, int? inherited) => VisioShapeGeometry.TryParseLiteralWithoutShape(
            connector.PreservedCellElements.FirstOrDefault(cell => (string?)cell.Attribute("N") == name)?.Attribute("V")?.Value, out double own)
            && own >= 0D && own <= 6D ? (int)own : inherited ?? 2;
    }

    /// <summary>The middle of the outlines, which a connector scales its shadow around.</summary>
    internal static (double X, double Y)? Center(List<VisioShapeGeometryPath> paths) {
        var points = paths.SelectMany(path => path.Points).ToList();
        return points.Count == 0 ? null : ((points.Min(point => point.X) + points.Max(point => point.X)) / 2D, (points.Min(point => point.Y) + points.Max(point => point.Y)) / 2D);
    }

    private static void Round(List<VisioShapeGeometryPath> paths, IReadOnlyDictionary<string, string>? cells, VisioInheritedGeometryBudget budget) {
        if (cells == null || !cells.TryGetValue("Rounding", out string? raw) ||
            !VisioShapeGeometry.TryParseLiteralWithoutShape(raw, out double radius) || !(radius > 0D)) return;
        for (int i = 0; i < paths.Count; i++) paths[i] = RoundCorners(paths[i], radius, budget);
    }

    private static double[]? GetDashes(int linePattern) {
        if (linePattern < 2) return null;
        if (linePattern == 23) return new[] { 2D, 1D };
        if (linePattern > 23) return DashPatterns[0].ToArray();
        double factor = linePattern < 9 ? 1D : linePattern < 16 ? 0.5D : 2D;
        return DashPatterns[(linePattern - 2) % 7].Select(length => length == 1D ? 1D : length * factor).ToArray();
    }

    /// <summary>Rounds the corners between the straight lines of a path. Curved paths keep their outline.</summary>
    private static VisioShapeGeometryPath RoundCorners(VisioShapeGeometryPath path, double radius, VisioInheritedGeometryBudget budget) {
        int count = path.Points.Count;
        // A closed outline may repeat its first point at the end.
        while (path.IsClosed && count > 1 && Length(path.Points[0], path.Points[count - 1]) < 1e-9) count--;
        if (!(radius > 0D) || double.IsInfinity(radius) || path.Segments != null || count < 3) return path;
        budget.ChargeRounding(path.IsClosed ? count : count - 2);
        var points = new List<(double X, double Y)>();
        var segments = new List<VisioGeometrySegment>();
        for (int i = 0; i < count; i++) {
            (double X, double Y) corner = path.Points[i];
            if (!path.IsClosed && (i == 0 || i == count - 1)) {
                Line(corner);
                continue;
            }
            (double X, double Y) before = path.Points[(i + count - 1) % count], after = path.Points[(i + 1) % count];
            double lengthIn = Length(before, corner), lengthOut = Length(corner, after);
            if (lengthIn < 1e-9 || lengthOut < 1e-9) { Line(corner); continue; }
            (double X, double Y) inward = ((before.X - corner.X) / lengthIn, (before.Y - corner.Y) / lengthIn);
            (double X, double Y) outward = ((after.X - corner.X) / lengthOut, (after.Y - corner.Y) / lengthOut);
            double angle = Math.Acos(Math.Max(-1D, Math.Min(1D, inward.X * outward.X + inward.Y * outward.Y)));
            // A straight or reversing line has no corner to round.
            if (angle < 1e-3 || Math.PI - angle < 1e-3) { Line(corner); continue; }
            double cut = Math.Min(radius / Math.Tan(angle / 2D), Math.Min(lengthIn, lengthOut) / 2D);
            double handle = 4D / 3D * Math.Tan((Math.PI - angle) / 4D) * cut * Math.Tan(angle / 2D);
            (double X, double Y) start = Along(corner, inward, cut), end = Along(corner, outward, cut);
            (double X, double Y) control1 = Along(start, inward, -handle), control2 = Along(end, outward, -handle);
            Line(start);
            segments.Add(VisioGeometrySegment.Cubic(control1, control2, end));
            for (int step = 1; step <= 8; step++) points.Add(Bezier(start, control1, control2, end, step / 8D));
        }
        return new VisioShapeGeometryPath(points, path.NoFill, path.NoLine, path.IsClosed, segments, path.HasFlattenedCurves);

        void Line((double X, double Y) point) { points.Add(point); segments.Add(VisioGeometrySegment.Line(point)); }
    }

    /// <summary>
    /// Adds arrowheads to the open, visible outlines and ends their lines behind the arrowheads.
    /// </summary>
    /// <param name="paths">Outlines, replaced where an arrowhead shortens the line.</param>
    /// <param name="beginArrow">Visio's number of the arrowhead at the start; 0 for none.</param>
    /// <param name="endArrow">Visio's number of the arrowhead at the end; 0 for none.</param>
    /// <param name="beginSize">Visio's size of the first arrowhead, 0 to 6.</param>
    /// <param name="endSize">Visio's size of the last arrowhead, 0 to 6.</param>
    /// <param name="weightInches">The line weight on paper.</param>
    /// <param name="drawingToPhysical">Paper inches per drawing unit.</param>
    private static List<VisioArrowOutline> AddArrows(List<VisioShapeGeometryPath> paths, int beginArrow, int endArrow,
        int beginSize, int endSize, double weightInches, double drawingToPhysical) {
        var arrows = new List<VisioArrowOutline>();
        if (beginArrow <= 0 && endArrow <= 0 || !(drawingToPhysical > 0D)) return arrows;
        for (int i = 0; i < paths.Count; i++) {
            VisioShapeGeometryPath path = paths[i];
            if (path.IsClosed || path.NoLine || path.Points.Count < 2) continue;
            if (beginArrow > 0) path = AddArrow(path, beginArrow, beginSize, true);
            if (endArrow > 0) path = AddArrow(path, endArrow, endSize, false);
            if (ReferenceEquals(path, paths[i])) continue;
            if (paths[i].CanFill) {
                // The line ends behind the arrowhead, but the fill keeps the whole outline.
                VisioShapeGeometryPath outline = paths[i];
                paths[i++] = new VisioShapeGeometryPath(outline.Points, false, true, outline.IsClosed, outline.Segments, outline.HasFlattenedCurves);
                paths.Insert(i, new VisioShapeGeometryPath(path.Points, true, path.NoLine, path.IsClosed, path.Segments, path.HasFlattenedCurves));
            } else paths[i] = path;
        }
        return arrows;

        VisioShapeGeometryPath AddArrow(VisioShapeGeometryPath path, int kind, int size, bool atStart) {
            if (!OfficeGeometry.TryGetArrowheadSegment(path.Points, atStart, out var tip, out var from)) return path;
            double length = Length(tip, from), scale = UnitInches(size, weightInches) / drawingToPhysical;
            (double X, double Y) back = ((from.X - tip.X) / length, (from.Y - tip.Y) / length);
            (double X, double Y) At((double X, double Y) unit) =>
                (tip.X + (unit.X * back.X - unit.Y * back.Y) * scale, tip.Y + (unit.X * back.Y + unit.Y * back.X) * scale);
            (IReadOnlyList<VisioShapeGeometryPath> outlines, bool filled, double setback) = Outline(kind);
            foreach (VisioShapeGeometryPath outline in outlines)
                arrows.Add(new VisioArrowOutline(new VisioShapeGeometryPath(outline.Points.Select(At).ToList(), !filled, filled, outline.IsClosed,
                    outline.Segments?.Select(segment => segment.Map(At)).ToList()), kind, filled, atStart, weightInches / drawingToPhysical));
            return setback > 0D ? Shorten(path, atStart, tip, back, setback * scale, length, filled) : path;
        }
    }

    /// <summary>Half the width of an arrowhead: the line weight plus a fixed length for the size.</summary>
    private static double UnitInches(int size, double weightInches) => weightInches + size switch {
        // Size 6 continues the series; the others are measured from Visio's own output.
        0 => 0.02D, 1 => 0.025D, 2 => 0.035D, 3 => 0.045D, 4 => 0.055D, 5 => 0.125D, 6 => 0.25D, _ => 0.035D
    };

    /// <summary>Whether <see cref="Outline"/> has the shape Visio gives this arrowhead.</summary>
    internal static bool HasNativeOutline(int kind) => kind is >= 1 and <= 7 or >= 9 and <= 18 or >= 20 and <= 33 or 39 or >= 41 and <= 43;

    /// <summary>Arrowheads with the tip at the origin, pointing left, in units of half their width.</summary>
    private static (IReadOnlyList<VisioShapeGeometryPath> Outlines, bool Filled, double Setback) Outline(int kind) => kind switch {
        1 => (new[] { Polygon(false, (1D, -1D), (0D, 0D), (1D, 1D)) }, false, 0D),
        2 => (new[] { Polygon(true, (0D, 0D), (1D, -1D), (1D, 1D)) }, true, 1D),
        3 => (new[] { Polygon(false, (2D, -1D), (0D, 0D), (2D, 1D)) }, false, 0D),
        5 => (new[] { CurvedBack(2D, 1D, 1.67D, 0.37D) }, true, 1.75D),
        6 => (new[] { CurvedBack(2.01D, 1.006D, 2.33D, 0.373D) }, true, 2.25D),
        7 => (new[] { CurvedSides() }, false, 0D),
        9 => (new[] { Polygon(false, (1D, 1D), (-1D, -1D)) }, false, 0D),
        10 or 42 => (new[] { Circle(0D) }, true, 0D),
        11 => (new[] { Square() }, true, 0D),
        12 => (new[] { Polygon(false, (3D, -1D), (0D, 0D), (3D, 1D)) }, false, 0D),
        13 => (new[] { Polygon(true, (0D, 0D), (3D, -1D), (3D, 1D)) }, true, 3D),
        14 => (new[] { Polygon(true, (0D, 0D), (3D, -1D), (3D, 1D)) }, false, 3D),
        15 => (new[] { Polygon(true, (0D, 0D), (1D, -1D), (1D, 1D)) }, false, 1D),
        16 => (new[] { Polygon(true, (0D, 0D), (2D, -1D), (2D, 1D)) }, false, 2D),
        17 => (new[] { CurvedBack(2D, 1D, 1.67D, 0.37D) }, false, 1.75D),
        18 => (new[] { CurvedBack(2.01D, 1.006D, 2.33D, 0.373D) }, false, 2.25D),
        20 => (new[] { Circle(0D) }, false, 0.75D),
        21 => (new[] { Square() }, false, 0.75D),
        22 => (new[] { Polygon(true, (0D, 0D), (2.25D, -1.125D), (4.5D, 0D), (2.25D, 1.125D)) }, false, 4.37D),
        23 => (new[] { Polygon(false, (2.5D, -1D), (1.5D, 1D)) }, false, 0D),
        // Bars across the line, and the fork and circle of entity relationships.
        24 => (new[] { Bar(1.5D) }, false, 0D),
        25 => (new[] { Bar(1.5D), Bar(2.25D) }, false, 0D),
        26 => (new[] { Bar(1.5D), Bar(2.25D), Bar(3D) }, false, 0D),
        27 => (new[] { Fork() }, false, 0D),
        28 => (new[] { Fork(), Bar(2D) }, false, 0D),
        29 => (new[] { Circle(2.25D), Fork(), Polygon(false, (1.5D, 0D), (0D, 0D)) }, false, 3D),
        30 => (new[] { Circle(2.25D), Bar(0.75D), Polygon(false, (1.5D, 0D), (0D, 0D)) }, false, 3D),
        31 => (new[] { Circle(0.75D), Bar(2.25D) }, false, 1.5D),
        32 => (new[] { Circle(0.75D), Bar(2.25D), Bar(3D) }, false, 1.5D),
        33 => (new[] { Circle(0.75D), Bar(2.25D), Bar(3D), Bar(3.75D) }, false, 1.5D),
        39 => (new[] { Polygon(true, (0D, 0D), (2D, -1D), (2D, 1D)), Polygon(true, (2D, 0D), (4D, -1D), (4D, 1D)) }, true, 4D),
        41 => (new[] { Circle(0.75D) }, false, 1.5D),
        43 => (new[] { Polygon(false, (2D, -1D), (0D, 0D), (2D, 1D)), Polygon(false, (4D, -1D), (2D, 0D), (4D, 1D)) }, false, 0D),
        _ => (new[] { Polygon(true, (0D, 0D), (2D, -1D), (2D, 1D)) }, true, 2D)
    };

    private static VisioShapeGeometryPath Bar(double x) => Polygon(false, (x, -0.75D), (x, 0.75D));

    private static VisioShapeGeometryPath Fork() => Polygon(false, (0D, -0.75D), (1.5D, 0D), (0D, 0.75D));

    private static VisioShapeGeometryPath Square() => Polygon(true, (0.75D, -0.75D), (0.75D, 0.75D), (-0.75D, 0.75D), (-0.75D, -0.75D));

    /// <summary>A triangle whose back is a curve between its corners.</summary>
    private static VisioShapeGeometryPath CurvedBack(double x, double y, double controlX, double controlY) => Curve(true,
        VisioGeometrySegment.Line((x, y)), VisioGeometrySegment.Line((0D, 0D)), VisioGeometrySegment.Line((x, -y)),
        VisioGeometrySegment.Cubic((controlX, -controlY), (controlX, controlY), (x, y)));

    /// <summary>Two curves that meet at the tip.</summary>
    private static VisioShapeGeometryPath CurvedSides() => Curve(false, VisioGeometrySegment.Line((1.843D, -0.959D)),
        VisioGeometrySegment.Cubic((1.438D, -0.381D), (0.784D, -0.026D), (0.079D, 0D)),
        VisioGeometrySegment.Cubic((0.784D, 0.026D), (1.438D, 0.381D), (1.843D, 0.959D)));

    private static VisioShapeGeometryPath Curve(bool closed, params VisioGeometrySegment[] segments) {
        var points = new List<(double X, double Y)> { segments[0].End };
        for (int i = 1; i < segments.Length; i++) {
            VisioGeometrySegment segment = segments[i];
            (double X, double Y) start = segments[i - 1].End;
            if (!segment.IsCubic) points.Add(segment.End);
            else for (int step = 1; step <= 8; step++) points.Add(Bezier(start, segment.Control1, segment.Control2, segment.End, step / 8D));
        }
        return new VisioShapeGeometryPath(points, !closed, closed, closed, segments.ToList());
    }

    private static VisioShapeGeometryPath Polygon(bool closed, params (double X, double Y)[] points) =>
        new(points.ToList(), !closed, closed, closed);

    private static VisioShapeGeometryPath Circle(double center) {
        const double radius = 0.75D, handle = 0.414214D;
        var segments = new List<VisioGeometrySegment> {
            VisioGeometrySegment.Line((center + radius, 0D)),
            VisioGeometrySegment.Cubic((center + radius, handle), (center + handle, radius), (center, radius)),
            VisioGeometrySegment.Cubic((center - handle, radius), (center - radius, handle), (center - radius, 0D)),
            VisioGeometrySegment.Cubic((center - radius, -handle), (center - handle, -radius), (center, -radius)),
            VisioGeometrySegment.Cubic((center + handle, -radius), (center + radius, -handle), (center + radius, 0D))
        };
        var points = Enumerable.Range(0, 24).Select(i => (center + radius * Math.Cos(i * Math.PI / 12D), radius * Math.Sin(i * Math.PI / 12D))).ToList();
        return new VisioShapeGeometryPath(points, false, false, true, segments);
    }

    // A filled arrowhead covers the end of a curve, and a line shorter than its arrowhead stays as it is.
    private static VisioShapeGeometryPath Shorten(VisioShapeGeometryPath path, bool atStart, (double X, double Y) tip,
        (double X, double Y) back, double distance, double length, bool covered) {
        var points = path.Points.ToList();
        List<VisioGeometrySegment>? segments = path.Segments?.ToList();
        int end = atStart ? 0 : points.Count - 1;
        if (segments != null && segments.Count < 2) return path;
        if (!covered && distance >= length) return ShortenPastSegments(path, points, segments, atStart, tip, distance);
        if (segments != null && (atStart ? segments[1] : segments[segments.Count - 1]).IsCubic)
            return covered ? path : ShortenCurve(path, points, segments, atStart, tip, distance);
        if (distance >= length) return path;
        (double X, double Y) moved = Along(tip, back, distance);
        points[end] = moved;
        if (segments != null) segments[atStart ? 0 : segments.Count - 1] = VisioGeometrySegment.Line(moved);
        return new VisioShapeGeometryPath(points, path.NoFill, path.NoLine, path.IsClosed, segments, path.HasFlattenedCurves);
    }

    /// <summary>Leaves out the segments that lie inside a hollow arrowhead and cuts the one that enters it.</summary>
    private static VisioShapeGeometryPath ShortenPastSegments(VisioShapeGeometryPath path, List<(double X, double Y)> points,
        List<VisioGeometrySegment>? segments, bool atStart, (double X, double Y) tip, double distance) {
        segments ??= points.ConvertAll(VisioGeometrySegment.Line);
        // The last inner end from the tip, whichever end it is at.
        int near = atStart ? 0 : segments.Count - 1, step = atStart ? 1 : -1, far = atStart ? segments.Count - 1 : 0;
        while (near != far && Length(segments[near + step].End, tip) <= distance && !Leaves(near)) near += step;
        // Nothing of the line is outside, and the hollow arrowhead would show it.
        if (near == far) return new VisioShapeGeometryPath(path.Points, path.NoFill, true, path.IsClosed, path.Segments, path.HasFlattenedCurves);
        if (atStart) {
            segments.RemoveRange(0, near);
            segments[0] = VisioGeometrySegment.Line(segments[0].End);
        } else segments.RemoveRange(near + 1, segments.Count - near - 1);
        int index = atStart ? 1 : segments.Count - 1;
        if (segments[index].IsCubic) return ShortenCurve(path, points, segments, atStart, tip, distance);
        (double X, double Y) inner = segments[atStart ? 0 : index].End, outer = segments[atStart ? 1 : index - 1].End;
        double inside = 0D, outside = 1D;
        for (int i = 0; i < 40; i++) {
            double middle = (inside + outside) / 2D;
            if (Length(Between(middle), tip) < distance) inside = middle; else outside = middle;
        }
        (double X, double Y) cut = Between(outside);
        segments[atStart ? 0 : index] = VisioGeometrySegment.Line(cut);
        ReplaceHiddenPoints(points, atStart, tip, distance, cut);
        return new VisioShapeGeometryPath(points, path.NoFill, path.NoLine, path.IsClosed, segments, path.HasFlattenedCurves);

        (double X, double Y) Between(double t) => (inner.X + (outer.X - inner.X) * t, inner.Y + (outer.Y - inner.Y) * t);
        // A curve can leave the arrowhead and come back into it.
        bool Leaves(int from) {
            VisioGeometrySegment next = segments![atStart ? from + 1 : from];
            (double X, double Y) a = segments[from].End, d = segments[from + step].End;
            return next.IsCubic && FirstOutside(a, atStart ? next.Control1 : next.Control2, atStart ? next.Control2 : next.Control1, d, tip, distance) != null;
        }
    }

    private static void ReplaceHiddenPoints(List<(double X, double Y)> points, bool atStart, (double X, double Y) tip, double distance, (double X, double Y) cut) {
        if (!atStart) points.Reverse();
        int hidden = 0;
        while (hidden < points.Count - 1 && Length(points[hidden], tip) < distance) hidden++;
        points.RemoveRange(0, hidden);
        points.Insert(0, cut);
        if (!atStart) points.Reverse();
    }

    /// <summary>Cuts a curve where it enters a hollow arrowhead.</summary>
    private static VisioShapeGeometryPath ShortenCurve(VisioShapeGeometryPath path, List<(double X, double Y)> points, List<VisioGeometrySegment> segments,
        bool atStart, (double X, double Y) tip, double distance) {
        int index = atStart ? 1 : segments.Count - 1;
        (double X, double Y) from = segments[index - 1].End, control1 = segments[index].Control1, control2 = segments[index].Control2, to = segments[index].End;
        // Work from the tip, whichever end it is at.
        if (!atStart) (from, control1, control2, to) = (to, control2, control1, from);
        if (FirstOutside(from, control1, control2, to, tip, distance) is not double outside) return path;
        double inside = Math.Max(0D, outside - CurveStep);
        for (int step = 0; step < 40; step++) {
            double middle = (inside + outside) / 2D;
            if (Length(Bezier(from, control1, control2, to, middle), tip) < distance) inside = middle; else outside = middle;
        }
        (double X, double Y) Between((double X, double Y) a, (double X, double Y) b) => (a.X + (b.X - a.X) * outside, a.Y + (b.Y - a.Y) * outside);
        (double X, double Y) first = Between(control1, control2), end2 = Between(control2, to);
        (double X, double Y) end1 = Between(first, end2), cut = Bezier(from, control1, control2, to, outside);
        if (atStart) {
            segments[0] = VisioGeometrySegment.Line(cut);
            segments[1] = VisioGeometrySegment.Cubic(end1, end2, to);
        } else segments[index] = VisioGeometrySegment.Cubic(end2, end1, cut);
        ReplaceHiddenPoints(points, atStart, tip, distance, cut);
        return new VisioShapeGeometryPath(points, path.NoFill, path.NoLine, path.IsClosed, segments, path.HasFlattenedCurves);
    }

    private const double CurveStep = 1D / 32D;

    /// <summary>The first sampled place along a curve that is farther from the tip than the arrowhead reaches.</summary>
    private static double? FirstOutside((double X, double Y) from, (double X, double Y) control1, (double X, double Y) control2, (double X, double Y) to,
        (double X, double Y) tip, double distance) {
        for (double t = CurveStep; t <= 1D; t += CurveStep)
            if (Length(Bezier(from, control1, control2, to, t), tip) > distance) return t;
        return null;
    }

    private static (double X, double Y) Along((double X, double Y) point, (double X, double Y) direction, double distance) =>
        (point.X + direction.X * distance, point.Y + direction.Y * distance);

    private static double Length((double X, double Y) a, (double X, double Y) b) => OfficeGeometry.Distance(a, b);

    private static (double X, double Y) Bezier((double X, double Y) a, (double X, double Y) b, (double X, double Y) c, (double X, double Y) d, double t) {
        double u = 1D - t;
        return (u * u * u * a.X + 3D * u * u * t * b.X + 3D * u * t * t * c.X + t * t * t * d.X,
            u * u * u * a.Y + 3D * u * u * t * b.Y + 3D * u * t * t * c.Y + t * t * t * d.Y);
    }
}
