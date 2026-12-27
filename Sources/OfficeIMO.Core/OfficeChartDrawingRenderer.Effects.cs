namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // A chart that has a shape with more edges than this is only lit, not bevelled.
    private const int MaximumBevelEdges = 600;
    // Curves are split for facets of about the size that this many pixels per point need.
    private const double BevelDensity = 0.25D;
    // A chart with more facets than this is only lit. Each of them is a shape with a gradient.
    private const int MaximumChartFacets = 6000;
    // The shadows of a chart with more of them than the first number have hard edges, and beyond the second number none are drawn.
    private const int MaximumSoftShadows = 500, MaximumShadows = 5000;
    // Soft shadows are pictures, which together may cover the chart this many times.
    private const double MaximumSoftCover = 50D;
    // Neighbouring facets overlap by this much, so that no line shows between them.
    private const double FacetOverlap = 0.35D;

    /// <summary>Bevels the shapes of a finished chart. The bevels and shadows of a chart with very many of them are simplified, the same
    /// way for all of its shapes.</summary>
    private static OfficeDrawing FinishEffects(OfficeDrawing drawing, string source) {
        int facets = 0, shadows = 0;
        double cover = 0D;
        bool undrawn = false;
        Count(drawing);
        bool flat = facets > MaximumChartFacets, hard = shadows > MaximumSoftShadows || cover > MaximumSoftCover, none = shadows > MaximumShadows;
        Finish(drawing);
        if (undrawn) ReportRenderApproximation(source, "The bevels of shapes without an opaque, solid fill are not drawn.");
        if (flat || hard) _renderPassDiagnostics?.Add(OfficeImageExportDiagnostics.Create(OfficeDiagnosticSeverity.Information, OfficeDiagnosticCodes.ChartApproximation,
            "The chart has so many points that " + (flat ? hard ? "its bevels and shadows are" : "its bevels are" : "its shadows are") + " simplified or left out.",
            source, OfficeConversionLossKind.Approximation));
        return drawing;

        void Count(OfficeDrawing part) {
            foreach (OfficeDrawingElement element in part.Elements) {
                if (element is OfficeDrawingGroup group) Count(group.InnerDrawing);
                if (element is not OfficeDrawingShape { Shape: OfficeShape shape }) continue;
                if (shape.Shadow != null) shadows++;
                if (shadows <= MaximumSoftShadows && OfficeBlurredShapeEffect.CreateShadow(shape) is { } blurred)
                    cover += blurred.LocalWidth * blurred.LocalHeight / (drawing.Width * drawing.Height);
                if (ReferenceEquals(shape.ChartBevel, UndrawnBevel)) {
                    undrawn = true;
                    shape.ChartBevel = null;
                }
                if (facets > MaximumChartFacets || shape.ChartBevel is not { Width: > 0D, Height: > 0D }) continue;
                foreach (OfficeFlattenedPathContour contour in OfficeStrokeGeometry.FlattenShape(shape, BevelDensity)) {
                    int edges = GetBevelCorners(contour.Points).Count;
                    facets += edges > MaximumBevelEdges ? MaximumChartFacets + 1 : edges;
                }
            }
        }

        void Finish(OfficeDrawing part) {
            // Shadows are shapes of their own by now.
            if (none) part.RemoveShapes(shape => shape is { Shadow: not null, FillOpacity: 0D, StrokeOpacity: 0D });
            for (int index = part.Elements.Count - 1; index >= 0; index--) {
                if (part.Elements[index] is OfficeDrawingGroup group) Finish(group.InnerDrawing);
                if (part.Elements[index] is not OfficeDrawingShape { Shape: OfficeShape shape }) continue;
                if (hard && shape.Shadow is OfficeShadow shadow)
                    shape.Shadow = new OfficeShadow(shadow.Color, shadow.Opacity, shadow.OffsetX, shadow.OffsetY, 0D);
                if (shape.ChartBevel != null) AddBevel(part, index, flat);
            }
        }
    }

    // Marks a shape whose bevel the renderer cannot shade.
    private static readonly OfficeChartBevel UndrawnBevel = new(0D, 0D, 0D);

    /// <summary>Gives the shapes added since <paramref name="from"/> the shadow of a series or of a marker without an area.</summary>
    private static void AddSeriesShadow(OfficeDrawing drawing, int from, OfficeChartPointStyle? style) {
        if (style?.Effects is not OfficeChartEffects effects) return;
        for (int index = from; index < drawing.Elements.Count; index++) {
            if (drawing.Elements[index] is not OfficeDrawingShape { Shape: OfficeShape shape }) continue;
            shape.Shadow = effects.Shadow;
            if (effects.Bevel != null) shape.ChartBevel = UndrawnBevel;
        }
    }

    /// <summary>Sets the shadow and the bevel of the filled shape that was added at an index, if there is one.</summary>
    private static void AddShapeEffects(OfficeDrawing drawing, int added, OfficeChartPointStyle? style) {
        if (style?.Effects is not OfficeChartEffects effects || drawing.Elements.Count <= added ||
            drawing.Elements[added] is not OfficeDrawingShape element || !element.Shape.FillColor.HasValue) return;
        OfficeShape shape = element.Shape;
        shape.Shadow = effects.Shadow;
        // The shadow of a half transparent fill is only half as strong.
        if (shape.Shadow is OfficeShadow shadow && shape.FillColor.Value.A < 255 && shape.FillGradient == null && shape.FillRadialGradient == null)
            shape.Shadow = new OfficeShadow(shadow.Color, shadow.Opacity * shape.FillColor.Value.A / 255D, shadow.OffsetX, shadow.OffsetY, shadow.BlurRadius);
        bool solid = style.Hatch == null && shape.FillColor.Value.A == 255 && shape.FillGradient == null && shape.FillRadialGradient == null;
        shape.ChartBevel = solid || effects.Bevel == null ? effects.Bevel : UndrawnBevel;
    }

    /// <summary>Draws the bevel that a shape of a finished chart asks for, or only its light.</summary>
    private static void AddBevel(OfficeDrawing drawing, int index, bool flat) {
        var element = (OfficeDrawingShape)drawing.Elements[index];
        OfficeShape shape = element.Shape;
        OfficeChartBevel bevel = shape.ChartBevel!;
        OfficeColor color = shape.FillColor!.Value;
        shape.ChartBevel = null;
        shape.FillColor = bevel.Shade(color);
        if (flat || !(bevel.Width > 0D) || !(bevel.Height > 0D)) return;
        var facets = new OfficeDrawing(drawing.Width, drawing.Height);
        IReadOnlyList<OfficeFlattenedPathContour> contours = OfficeStrokeGeometry.FlattenShape(shape, BevelDensity);
        for (int contour = 0; contour < contours.Count; contour++)
            AddBevelFacets(facets, contours[contour].Points, hole: contour > 0, element.X, element.Y, color, bevel);
        if (shape.StrokeColor.HasValue && shape.StrokeWidth > 0D) {
            OfficeShape outline = shape.Clone();
            outline.FillColor = null;
            facets.AddShapeForClippedRendering(outline, element.X, element.Y);
            shape.StrokeColor = null;
            shape.StrokeWidth = 0D;
        }
        drawing.InsertShapes(index + 1, facets.Shapes);
    }

    // The corners of a contour without repeated points; none when it has no area.
    private static List<OfficePoint> GetBevelCorners(IReadOnlyList<OfficePoint> contour) {
        var corners = new List<OfficePoint>(contour.Count);
        foreach (OfficePoint point in contour)
            if (corners.Count == 0 || Distance(corners[corners.Count - 1], point) > 1E-4D) corners.Add(point);
        while (corners.Count > 1 && Distance(corners[0], corners[corners.Count - 1]) <= 1E-4D) corners.RemoveAt(corners.Count - 1);
        if (corners.Count < 3) corners.Clear();
        return corners;

        static double Distance(OfficePoint first, OfficePoint second) =>
            Math.Max(Math.Abs(first.X - second.X), Math.Abs(first.Y - second.Y));
    }

    // Every edge has a facet that reaches inwards to the width of the bevel, or to where another edge becomes the nearest one.
    private static void AddBevelFacets(OfficeDrawing drawing, IReadOnlyList<OfficePoint> contour, bool hole, double left, double top,
        OfficeColor color, OfficeChartBevel bevel) {
        List<OfficePoint> corners = GetBevelCorners(contour);
        int count = corners.Count;
        double area = 0D;
        for (int index = 0; index < count; index++) {
            OfficePoint point = corners[index], next = corners[(index + 1) % count];
            area += point.X * next.Y - next.X * point.Y;
        }
        // The inside is to the right of every edge as it runs, seen with Y pointing down.
        if (area < 0D != hole) corners.Reverse();
        var edges = new BevelEdge[count];
        for (int index = 0; index < count; index++) edges[index] = new BevelEdge(corners[index], corners[(index + 1) % count]);
        for (int index = 0; index < count; index++) {
            BevelEdge edge = edges[index];
            int before = (index + count - 1) % count, after = (index + 1) % count;
            var facet = new List<OfficePoint> {
                new OfficePoint(IsInwardCorner(edges[before], edge) ? -bevel.Width : 0D, 0D),
                new OfficePoint(edge.Length + (IsInwardCorner(edge, edges[after]) ? bevel.Width : 0D), 0D)
            };
            facet.Add(new OfficePoint(facet[1].X, bevel.Width));
            facet.Add(new OfficePoint(facet[0].X, bevel.Width));
            for (int other = 0; other < count && facet.Count >= 3; other++) {
                if (other == index) continue;
                BevelEdge limit = edges[other];
                // How deep a point of the facet lies behind the other edge: a linear function of its place along this edge and of its depth.
                double along = edge.X * limit.InwardX + edge.Y * limit.InwardY, inwards = edge.InwardX * limit.InwardX + edge.InwardY * limit.InwardY;
                double start = limit.Depth(edge.Start), overlap = other > index ? FacetOverlap : 0D;
                bool neighbour = other == before || other == after;
                if (neighbour && (other == before ? IsInwardCorner(limit, edge) : IsInwardCorner(edge, limit))) {
                    facet = Cut(facet, -along, 1D - inwards, overlap - start);
                } else if (neighbour || start >= -1E-4D && limit.Depth(edge.End) >= -1E-4D && edge.IsNear(limit, 2D * bevel.Width)) {
                    // Two edges in line with each other share a facet's side only up to rounding.
                    facet = Cut(facet, along, inwards - 1D, start + Math.Max(overlap, 1E-6D));
                    if (neighbour) facet = Cut(facet, along, inwards, start + 1E-6D);
                }
            }
            if (facet.Count >= 3) AddFacet(facet, edge);
        }

        void AddFacet(List<OfficePoint> facet, BevelEdge edge) {
            double from = facet.Min(point => point.X), depth = facet.Max(point => point.Y), highest = facet.Min(point => point.Y);
            if (!(facet.Max(point => point.X) - from > 1E-3D) || !(depth - highest > 1E-3D)) return;
            OfficeShape shape = OfficeShape.Polygon(facet.Select(point => new OfficePoint(point.X - from, point.Y - highest)).ToArray());
            var stops = new List<OfficeGradientStop>();
            foreach (double part in BevelStops) {
                double distance = part * bevel.Width;
                if (distance <= highest) stops.Clear();
                if (distance >= depth) break;
                stops.Add(Stop(Math.Max(distance, highest)));
            }
            stops.Add(Stop(depth));
            shape.FillGradient = OfficeLinearGradient.CreateImported(0D, 0D, 0D, 1D, stops);
            shape.FillColor = stops[0].Color;
            shape.StrokeColor = null;
            shape.StrokeWidth = 0D;
            // The facet lies along its edge, which keeps its shading square to the edge.
            shape.Transform = new OfficeTransform(edge.X, edge.Y, edge.InwardX, edge.InwardY,
                left + edge.Start.X + edge.X * from + edge.InwardX * highest, top + edge.Start.Y + edge.Y * from + edge.InwardY * highest);
            drawing.AddShapeForClippedRendering(shape, 0D, 0D);

            OfficeGradientStop Stop(double distance) =>
                new((distance - highest) / (depth - highest), bevel.Shade(color, -edge.InwardX, -edge.InwardY, distance));
        }

        // A corner that points into the shape.
        static bool IsInwardCorner(BevelEdge first, BevelEdge second) => first.X * second.Y - first.Y * second.X < -1E-9D;

        // Keeps the part of a polygon where a * x + b * y + c is not negative.
        static List<OfficePoint> Cut(List<OfficePoint> polygon, double a, double b, double c) {
            var kept = new List<OfficePoint>(polygon.Count + 1);
            for (int index = 0; index < polygon.Count; index++) {
                OfficePoint point = polygon[index], next = polygon[(index + 1) % polygon.Count];
                double here = a * point.X + b * point.Y + c, there = a * next.X + b * next.Y + c;
                if (here >= 0D) kept.Add(point);
                if (here >= 0D != there >= 0D) {
                    double part = here / (here - there);
                    kept.Add(new OfficePoint(point.X + (next.X - point.X) * part, point.Y + (next.Y - point.Y) * part));
                }
            }
            return kept;
        }
    }

    // The shading changes fastest at the edge.
    private static readonly double[] BevelStops = { 0D, 0.03D, 0.08D, 0.15D, 0.25D, 0.4D, 0.55D, 0.75D, 0.9D, 1D };

    /// <summary>An edge of a contour whose inside lies to the right of it.</summary>
    private readonly struct BevelEdge {
        internal BevelEdge(OfficePoint start, OfficePoint end) {
            Start = start;
            End = end;
            Length = Math.Sqrt((end.X - start.X) * (end.X - start.X) + (end.Y - start.Y) * (end.Y - start.Y));
            X = (end.X - start.X) / Length;
            Y = (end.Y - start.Y) / Length;
        }

        internal OfficePoint Start { get; }
        internal OfficePoint End { get; }
        internal double Length { get; }
        internal double X { get; }
        internal double Y { get; }
        internal double InwardX => -Y;
        internal double InwardY => X;

        internal double Depth(OfficePoint point) => (point.X - Start.X) * InwardX + (point.Y - Start.Y) * InwardY;

        internal bool IsNear(BevelEdge other, double distance) =>
            Math.Min(Math.Min(Reach(other.Start), Reach(other.End)), Math.Min(other.Reach(Start), other.Reach(End))) <= distance;

        private double Reach(OfficePoint point) {
            double along = Math.Max(0D, Math.Min(Length, (point.X - Start.X) * X + (point.Y - Start.Y) * Y));
            double x = point.X - Start.X - X * along, y = point.Y - Start.Y - Y * along;
            return Math.Sqrt(x * x + y * y);
        }
    }

    /// <summary>Draws the shadows of the shapes added since <paramref name="from"/> below all of them, as Office does for
    /// a group of series, and only inside <paramref name="bounds"/> when given. The shapes may also be those of a
    /// <paramref name="later"/> drawing that is about to be added.</summary>
    private static void MoveShadowsBelow(OfficeDrawing drawing, int from, ChartPlotBounds? bounds = null, OfficeDrawing? later = null) {
        OfficeDrawing? shadows = null;
        OfficeDrawing source = later ?? drawing;
        for (int index = later == null ? from : 0; index < source.Elements.Count; index++) {
            if (source.Elements[index] is not OfficeDrawingShape { Shape.Shadow: not null } element) continue;
            OfficeShape shadow = element.Shape.Clone();
            // The shape itself is painted later, so only its shadow shows here.
            shadow.FillOpacity = 0D;
            shadow.StrokeOpacity = 0D;
            shadow.ChartBevel = null;
            element.Shape.Shadow = null;
            (shadows ??= new OfficeDrawing(drawing.Width, drawing.Height)).AddShapeForClippedRendering(shadow, element.X, element.Y);
        }
        if (shadows == null) return;
        ChartPlotBounds clip = bounds ?? new ChartPlotBounds(0D, 0D, drawing.Width, drawing.Height);
        drawing.InsertClippedDrawing(from, shadows, clip.Left, clip.Top, OfficeClipPath.Rectangle(clip.Width, clip.Height), -clip.Left, -clip.Top);
    }
}
