namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    private const int RoundSolidSides = 36;

    /// <summary>Draws one bar as a box, cylinder, cone or pyramid around the middle of its category and its row.</summary>
    /// <param name="space">The space of the chart.</param>
    /// <param name="solid">The solid to draw.</param>
    /// <param name="category">The middle of the bar on the category axis.</param>
    /// <param name="categoryHalf">Half of its width.</param>
    /// <param name="depth">The middle of its depth.</param>
    /// <param name="depthHalf">Half of its depth.</param>
    /// <param name="start">Where it starts on the value axis.</param>
    /// <param name="end">Where it ends on the value axis.</param>
    /// <param name="startSize">The share of its size at the start.</param>
    /// <param name="endSize">The share of its size at the end.</param>
    /// <param name="color">The colour of the front in full light.</param>
    /// <param name="style">The stored formatting.</param>
    private static void AddThreeDSolid(ThreeDSpace space, OfficeChartSolid solid, double category, double categoryHalf, double depth, double depthHalf,
        double start, double end, double startSize, double endSize, OfficeColor color, OfficeChartPointStyle? style) {
        bool round = solid is OfficeChartSolid.Cylinder or OfficeChartSolid.Cone or OfficeChartSolid.ConeToMaximum;
        int sides = round ? RoundSolidSides : 4;
        // The categories run across the front, so the unit of depth is that of the space.
        OfficeChartSpacePoint[] base1 = GetRing(start, startSize), base2 = GetRing(end, endSize);
        OfficeChartSpacePoint inside = space.At(category, (start + end) / 2D, depth);
        if (round) AddRoundSide(space, base1, base2, startSize == endSize, color, style);
        for (int side = 0; side < sides && !round; side++) {
            int next = (side + 1) % sides;
            // The first side of a box is its front.
            space.Face(new[] { base1[side], base1[next], base2[next], base2[side] }, inside, color, style, front: side == (space.BackWall > 0D ? 0 : 2));
        }
        if (startSize > 1E-6D) space.Face(base1, inside, color, style);
        if (endSize > 1E-6D) space.Face(base2, inside, color, style);

        OfficeChartSpacePoint[] GetRing(double value, double size) {
            var ring = new OfficeChartSpacePoint[sides];
            for (int side = 0; side < sides; side++) {
                double angle = Math.PI * 2D * side / sides;
                double x = round ? Math.Cos(angle) : side is 0 or 3 ? -1D : 1D, z = round ? Math.Sin(angle) : side < 2 ? -1D : 1D;
                ring[side] = space.At(category + categoryHalf * size * x, value, depth + depthHalf * size * z);
            }
            return ring;
        }
    }

    // The visible part of a round side is one area: cylinders are shaded across it, and cones in strips that meet at the top.
    private static void AddRoundSide(ThreeDSpace space, OfficeChartSpacePoint[] first, OfficeChartSpacePoint[] second, bool straight, OfficeColor color, OfficeChartPointStyle? style) {
        int count = first.Length;
        var normals = new OfficeChartSpacePoint[count];
        var visible = new bool[count];
        OfficeChartSpacePoint middle = GetMiddle(first), end = GetMiddle(second);
        var axis = new OfficeChartSpacePoint((middle.X + end.X) / 2D, (middle.Y + end.Y) / 2D, (middle.Z + end.Z) / 2D);
        for (int side = 0; side < count; side++) {
            int next = (side + 1) % count;
            OfficeChartSpacePoint[] strip = { first[side], first[next], second[next], second[side] };
            normals[side] = ThreeDSpace.GetNormal(strip);
            if (normals[side].Dot(OfficeChartSpacePoint.Subtract(first[side], axis)) < 0D) normals[side] = normals[side].Scale(-1D);
            visible[side] = space.Camera.Faces(first[side], normals[side]);
        }
        int hidden = Array.IndexOf(visible, false);
        int[] shown = Enumerable.Range(1, count).Select(offset => (Math.Max(0, hidden) + offset) % count).Where(side => visible[side]).ToArray();
        if (shown.Length == 0) return;
        OfficeColor fill = style?.FillColor ?? color;
        OfficePoint[] outline = shown.Select(side => space.Project(first[side])).Concat(new[] { space.Project(first[(shown[shown.Length - 1] + 1) % count]) })
            .Concat(new[] { space.Project(second[(shown[shown.Length - 1] + 1) % count]) }).Concat(shown.AsEnumerable().Reverse().Select(side => space.Project(second[side]))).ToArray();
        if (style is { Fill: OfficeChartPatternFill }) {
            // The pattern covers the round side without shades, as it does the front of a box.
            AddStyledPointPolygon(space.Drawing, outline, color, style.FillOnly(), null, 0D);
        } else if (style?.NoFill != true) {
            if (straight && hidden >= 0) {
                double low = outline.Min(Across), high = outline.Max(Across);
                var stops = new SortedDictionary<double, OfficeColor>();
                foreach (int side in shown) {
                    double at = (Across(space.Project(first[side])) + Across(space.Project(first[(side + 1) % count]))) / 2D;
                    if (high > low) stops[Math.Round(Math.Max(0D, Math.Min(1D, (at - low) / (high - low))), 4)] = space.Shade(fill, normals[side]);
                }
                AddThreeDGradient(space.Drawing, outline, stops, space.Horizontal, fill);
            } else {
                foreach (int side in shown) {
                    int next = (side + 1) % count;
                    OfficeColor strip = space.Shade(fill, normals[side]);
                    // A hairline in the colour of the strip closes the seam to the next one.
                    AddPolygonShape(space.Drawing, new[] { first[side], first[next], second[next], second[side] }.Select(space.Project).ToArray(), strip,
                        strip.A == 255 ? strip : null, 0.2D, strokeLineJoin: OfficeStrokeLineJoin.Round);
                }
            }
        }
        (OfficeColor? line, double width) = GetThreeDOutline(style);
        if (line.HasValue) AddPolygonShape(space.Drawing, outline, null, line, width, strokeLineJoin: style?.OutlineJoin ?? OfficeStrokeLineJoin.Round);

        double Across(OfficePoint point) => space.Horizontal ? point.Y : point.X;

        static OfficeChartSpacePoint GetMiddle(OfficeChartSpacePoint[] ring) =>
            new(ring.Average(point => point.X), ring.Average(point => point.Y), ring.Average(point => point.Z));
    }

    private static void AddThreeDGradient(OfficeDrawing drawing, IReadOnlyList<OfficePoint> points, SortedDictionary<double, OfficeColor> stops, bool vertical, OfficeColor fallback) {
        double left = points.Min(point => point.X), top = points.Min(point => point.Y);
        if (points.Max(point => point.X) - left <= 0D || points.Max(point => point.Y) - top <= 0D) return;
        OfficeShape shape = OfficeShape.Polygon(points);
        if (stops.Count > 1) {
            // A gradient reaches from edge to edge.
            stops[0D] = stops.First().Value;
            stops[1D] = stops.Last().Value;
            shape.FillGradient = OfficeLinearGradient.CreateImported(vertical ? 0.5D : 0D, vertical ? 0D : 0.5D, vertical ? 0.5D : 1D, vertical ? 1D : 0.5D,
                stops.Select(stop => new OfficeGradientStop(stop.Key, stop.Value)).ToArray());
        }
        AddShape(drawing, shape, left, top, stops.Count > 0 ? stops.First().Value : fallback, null, 0D);
    }
}
