using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    // The triangles one gradient is drawn with. A shape that needs more of them takes one colour.
    private const int MaximumGradientParts = 4096;

    /// <summary>
    /// Collects triangles whose colour changes from an edge to the opposite corner. Such a change is a linear gradient square
    /// to the edge, so only different colours along the edge itself need steps.
    /// </summary>
    private sealed class GradientFan {
        private readonly SvgCanvas _canvas;
        private readonly StringBuilder _markup = new();
        private readonly Func<uint, IReadOnlyList<(double Offset, uint Color)>> _stops;
        private readonly bool _opaque;

        /// <param name="canvas">The picture.</param>
        /// <param name="stops">The colours from an edge of the given colour (0) to the corner (1).</param>
        /// <param name="opaque">Opaque parts overlap a little, so that no seam shows between them.</param>
        internal GradientFan(SvgCanvas canvas, Func<uint, IReadOnlyList<(double Offset, uint Color)>> stops, bool opaque) {
            _canvas = canvas; _stops = stops; _opaque = opaque;
        }

        internal int Parts { get; private set; }

        internal static int Steps(uint first, uint second) {
            int largest = 0;
            for (int shift = 0; shift < 32; shift += 8) largest = Math.Max(largest, Math.Abs((int)(first >> shift & 0xFF) - (int)(second >> shift & 0xFF)));
            return Math.Max(1, Math.Min(32, (largest + 7) / 8));
        }

        /// <param name="first">The first end of the edge.</param>
        /// <param name="firstColor">Its colour.</param>
        /// <param name="second">The other end of the edge.</param>
        /// <param name="secondColor">Its colour.</param>
        /// <param name="corner">The corner across the edge.</param>
        /// <param name="innerFirst">Where the change ends on the way from the first end to the corner.</param>
        /// <param name="innerSecond">Where it ends on the way from the second end.</param>
        /// <param name="outward">The sign of the side of the edge that lies outside the shape, or zero for a side that is not known.</param>
        internal void Add((double X, double Y) first, uint firstColor, (double X, double Y) second, uint secondColor, (double X, double Y) corner,
            (double X, double Y) innerFirst, (double X, double Y) innerSecond, int outward = 0) {
            double dx = second.X - first.X, dy = second.Y - first.Y, length = Math.Sqrt(dx * dx + dy * dy);
            if (length < 1e-6) return;
            // The unit vector from the edge to the corner.
            (double nx, double ny) = (-dy / length, dx / length);
            double height = (corner.X - first.X) * nx + (corner.Y - first.Y) * ny;
            // A shape drawn under a clip of the same size needs a little more than its edge, but only where nothing else follows.
            bool facesOut = outward == 0 || Math.Sign(height) == -outward;
            if (height < 0) (nx, ny, height) = (-nx, -ny, -height);
            if (height < 0.001D) return;
            double end = Math.Max(0.001D, (((innerFirst.X + innerSecond.X) / 2D - first.X) * nx) + ((innerFirst.Y + innerSecond.Y) / 2D - first.Y) * ny);
            int steps = Steps(firstColor, secondColor);
            double overlap = _opaque ? _canvas.Hairline * 0.75D : 0D, along = overlap / length;
            for (int step = 0; step < steps; step++) {
                double from = step / (double)steps, to = (step + 1) / (double)steps;
                IReadOnlyList<(double Offset, uint Color)> stops = _stops(Blend(firstColor, secondColor, (from + to) / 2D));
                Parts++;
                if (!_canvas.TryChargePoints(6 + stops.Count)) return;
                string id = _canvas.AddDefinition(name => LinearGradient(name, first.X, first.Y, first.X + nx * end, first.Y + ny * end, "pad",
                    stops.Select(stop => new GradientStop(stop.Offset, ColorRef(stop.Color), (stop.Color >> 24) / 255D))));
                // Each part reaches under the next one, and the first one under the last.
                (from, to) = (step == 0 ? from - along : from, to + along);
                (double X, double Y) a = Between(first, second, from), b = Between(first, second, to);
                (double X, double Y) c = Between(innerFirst, innerSecond, to), d = Between(innerFirst, innerSecond, from);
                if (overlap > 0) {
                    if (facesOut) (a, b) = ((a.X - nx * overlap * 0.5D, a.Y - ny * overlap * 0.5D), (b.X - nx * overlap * 0.5D, b.Y - ny * overlap * 0.5D));
                    // At the corner itself both inner ends are one point, and the overlap keeps its width.
                    if (Math.Abs(innerFirst.X - innerSecond.X) + Math.Abs(innerFirst.Y - innerSecond.Y) < 1e-6)
                        c = (c.X + dx / length * overlap, c.Y + dy / length * overlap);
                }
                _markup.Append("<path d=\"M").Append(Number(a.X)).Append(' ').Append(Number(a.Y)).Append('L').Append(Number(b.X)).Append(' ').Append(Number(b.Y))
                    .Append('L').Append(Number(c.X)).Append(' ').Append(Number(c.Y)).Append('L').Append(Number(d.X)).Append(' ').Append(Number(d.Y))
                    .Append("Z\" fill=\"url(#").Append(id).Append(")\"/>");
            }
        }

        /// <summary>Fills a triangle with a colour in each corner.</summary>
        internal void Add((double X, double Y) a, uint colorA, (double X, double Y) b, uint colorB, (double X, double Y) c, uint colorC) {
            // The edge with the smallest change of colour needs the fewest steps.
            int ab = Steps(colorA, colorB), bc = Steps(colorB, colorC), ca = Steps(colorC, colorA);
            if (bc < ab && bc <= ca) (a, colorA, b, colorB, c, colorC) = (b, colorB, c, colorC, a, colorA);
            else if (ca < ab) (a, colorA, b, colorB, c, colorC) = (c, colorC, a, colorA, b, colorB);
            uint corner = colorC;
            new GradientFan(_canvas, edge => new[] { (0D, edge), (1D, corner) }, _opaque).AddTo(_markup, a, colorA, b, colorB, c);
            Parts += Steps(colorA, colorB);
        }

        private void AddTo(StringBuilder markup, (double X, double Y) a, uint colorA, (double X, double Y) b, uint colorB, (double X, double Y) c) {
            Add(a, colorA, b, colorB, c, c, c);
            markup.Append(_markup);
        }

        internal void AddMarkup(string markup) => _markup.Append(markup);

        public override string ToString() => _markup.ToString();

        private static (double X, double Y) Between((double X, double Y) from, (double X, double Y) to, double part) =>
            (from.X + (to.X - from.X) * part, from.Y + (to.Y - from.Y) * part);
    }

    private static int ColorRef(uint color) => (int)(color >> 16 & 0xFF | color & 0xFF00 | (color & 0xFF) << 16);

    /// <summary>Mixes two colours with alpha.</summary>
    private static uint Blend(uint first, uint second, double amount) {
        uint mixed = 0;
        for (int shift = 0; shift < 32; shift += 8)
            mixed |= (uint)Math.Round((first >> shift & 0xFF) * (1D - amount) + (second >> shift & 0xFF) * amount) << shift;
        return mixed;
    }

    /// <summary>Mixes two colours as light, as brushes with gamma correction do.</summary>
    private static uint BlendLight(uint first, uint second, double amount) {
        uint mixed = (uint)Math.Round((first >> 24) * (1D - amount) + (second >> 24) * amount) << 24;
        for (int shift = 0; shift < 24; shift += 8) {
            double light = Light(first >> shift & 0xFF) * (1D - amount) + Light(second >> shift & 0xFF) * amount;
            mixed |= (uint)Math.Round(255D * (light <= 0.0031308D ? light * 12.92D : 1.055D * Math.Pow(light, 1D / 2.4D) - 0.055D)) << shift;
        }
        return mixed;

        static double Light(uint value) => value <= 10 ? value / 255D / 12.92D : Math.Pow((value / 255D + 0.055D) / 1.055D, 2.4D);
    }

    /// <summary>Adds the colours between the stops of a gradient with gamma correction: SVG mixes the plain values.</summary>
    private static List<(double Offset, uint Color)> CorrectGamma(List<(double Offset, uint Color)> stops) {
        int steps = Math.Min(16, (MaximumGradientStops - 1) / Math.Max(1, stops.Count - 1));
        if (steps < 2) return stops;
        var all = new List<(double Offset, uint Color)>();
        for (int index = 0; index + 1 < stops.Count; index++) {
            (double from, uint first) = stops[index];
            (double to, uint second) = stops[index + 1];
            for (int step = 0; step < steps; step++) all.Add((from + (to - from) * step / steps, BlendLight(first, second, step / (double)steps)));
        }
        all.Add(stops[stops.Count - 1]);
        return all;
    }

    private static bool TryAddClipped(SvgCanvas canvas, string clipPath, bool evenOdd, string markup) {
        // One level for the clip group and one for the shapes in it.
        int nesting = ElementNestingDepth + 1;
        if ((canvas.State.ClipIds == null ? 0 : canvas.State.ClipDepth) + nesting > SvgReaderNestingDepth) return false;
        string id = canvas.AddDefinition(name => "<clipPath id=\"" + name + "\" clipPathUnits=\"userSpaceOnUse\"><path d=\"" + clipPath + '"' +
            (evenOdd ? " clip-rule=\"evenodd\"" : string.Empty) + "/></clipPath>\n");
        canvas.AddElement("<g clip-path=\"url(#" + id + ")\">" + markup + "</g>", nesting);
        return true;
    }

    private sealed partial class EmfPlusPlayer {
        /// <summary>The boundary of a path gradient as a polygon, with the colour each of its corners has.</summary>
        private static void SetBoundary(PlusBrush brush, List<(double X, double Y)> points, uint[] surrounding) {
            brush.Boundary = points;
            brush.BoundaryColors = new uint[points.Count];
            // The colours go to the corners of the flattened path in order; the last one is used for the rest.
            for (int index = 0; index < points.Count; index++) brush.BoundaryColors[index] = surrounding[Math.Min(index, surrounding.Length - 1)];
        }

        private void FillPathGradient(string path, PlusBrush brush) {
            List<(double X, double Y)>? boundary = brush.Boundary;
            if (boundary == null || boundary.Count < 3 || brush.Bounds.Width <= 0 || brush.Bounds.Height <= 0) return;
            Matrix toPage = BrushTransform(brush);
            bool uniform = brush.BoundaryColors.All(color => color == brush.BoundaryColors[0]);
            List<(double X, double Y)>? tiles = Tiles(path, brush, toPage);
            uint main = MainColor(brush);
            int parts = uniform && brush.IsEllipse ? 1 : Enumerable.Range(0, boundary.Count).Sum(index =>
                GradientFan.Steps(brush.BoundaryColors[index], brush.BoundaryColors[(index + 1) % boundary.Count]));
            // Counted before anything is written: a short record can repeat a long boundary many times.
            if (tiles == null || (long)parts * tiles.Count > MaximumGradientParts || !_canvas.TryChargePoints((long)boundary.Count * tiles.Count)) {
                _canvas.Omit("EMF+ path gradient brush");
                FillPath(path, new PlusBrush { Color = main });
                return;
            }

            bool opaque = brush.CenterColor >> 24 == 255 && brush.BoundaryColors.All(color => color >> 24 == 255) && brush.Blend.All(stop => stop.Preset == null || stop.Preset >> 24 == 255);
            var fan = new GradientFan(_canvas, edge => PathStops(brush, edge), opaque);
            // The focus area is left out when the boundary has several colours, as GDI+ does.
            (double focusX, double focusY) = uniform ? brush.Focus : (0D, 0D);
            string? single = null;
            foreach ((double tileX, double tileY) in tiles) {
                Matrix place = tiles.Count == 1 && tileX == 0 && tileY == 0 ? toPage : Matrix.Then(TileTransform(brush, tileX, tileY), toPage);
                if (uniform && brush.IsEllipse && focusX == 0 && focusY == 0) {
                    string ellipse = EllipseData(brush.Bounds, place);
                    string element = "<path d=\"" + ellipse + "\" fill=\"" + RadialPaint(brush, place) + "\"/>";
                    if (tiles.Count == 1 && ellipse == path) single = element;
                    fan.AddMarkup(element);
                    continue;
                }
                List<(double X, double Y)> outer = boundary.ConvertAll(point => ToOutput(place, point.X, point.Y));
                (double X, double Y) center = ToOutput(place, brush.Center.X, brush.Center.Y);
                List<(double X, double Y)> inner = focusX == 0 && focusY == 0 ? outer.ConvertAll(_ => center) : boundary.ConvertAll(point =>
                    ToOutput(place, brush.Center.X + (point.X - brush.Center.X) * focusX, brush.Center.Y + (point.Y - brush.Center.Y) * focusY));
                if (focusX != 0 || focusY != 0) {
                    uint color = PathStops(brush, brush.BoundaryColors[0]).Last().Color;
                    fan.AddMarkup("<path d=\"" + Polygon(inner) + "\" fill=\"" + Color(ColorRef(color)) + "\"" + OpacityAttribute("fill-opacity", (color >> 24) / 255D) + "/>");
                }
                int outward = -Math.Sign(Enumerable.Range(0, outer.Count).Sum(index => outer[index].X * outer[(index + 1) % outer.Count].Y - outer[(index + 1) % outer.Count].X * outer[index].Y));
                for (int index = 0; index < outer.Count; index++) {
                    int next = (index + 1) % outer.Count;
                    fan.Add(outer[index], brush.BoundaryColors[index], outer[next], brush.BoundaryColors[next], center, inner[index], inner[next], outward);
                }
            }
            if (single != null) _canvas.AddElement(single);
            else if (!TryAddClipped(_canvas, path, evenOdd: true, fan.ToString())) {
                _canvas.Omit("EMF+ path gradient brush");
                FillPath(path, new PlusBrush { Color = main });
            }

            static string Polygon(List<(double X, double Y)> points) => "M" + string.Join("L", points.Select(point => Number(point.X) + " " + Number(point.Y))) + "Z";
        }

        private Matrix BrushTransform(PlusBrush brush) => Matrix.Then(brush.Transform, brush.IgnoresWorld ? Matrix.Identity : _canvas.State.World);

        private (double X, double Y) ToOutput(Matrix matrix, double x, double y) {
            (double X, double Y) point = matrix.Apply(x, y);
            return (point.X * _canvas.OutputScale, point.Y * _canvas.OutputScale);
        }

        /// <summary>The copies of a repeated gradient that a shape needs, or <c>null</c> when there are too many.</summary>
        private List<(double X, double Y)>? Tiles(string path, PlusBrush brush, Matrix toPage) {
            var tiles = new List<(double X, double Y)>();
            if (brush.Wrap == 4) {
                tiles.Add((0, 0));
                return tiles;
            }
            double determinant = toPage.M11 * toPage.M22 - toPage.M12 * toPage.M21;
            if (Math.Abs(determinant) < 1e-12) return null;
            (double Left, double Top, double Right, double Bottom) shape = _canvas.Clipped(SvgCanvas.Bounds(path));
            shape = (Math.Max(shape.Left, _canvas.ViewLeft), Math.Max(shape.Top, _canvas.ViewTop),
                Math.Min(shape.Right, _canvas.ViewLeft + _canvas.ViewWidth), Math.Min(shape.Bottom, _canvas.ViewTop + _canvas.ViewHeight));
            if (shape.Right <= shape.Left || shape.Bottom <= shape.Top) return tiles;
            (double X, double Y)[] corners = { Back(shape.Left, shape.Top), Back(shape.Right, shape.Top), Back(shape.Right, shape.Bottom), Back(shape.Left, shape.Bottom) };
            PlusRectangle area = brush.Bounds;
            double firstX = Math.Floor((corners.Min(point => point.X) - area.X) / area.Width + 1e-6), lastX = Math.Ceiling((corners.Max(point => point.X) - area.X) / area.Width - 1e-6);
            double firstY = Math.Floor((corners.Min(point => point.Y) - area.Y) / area.Height + 1e-6), lastY = Math.Ceiling((corners.Max(point => point.Y) - area.Y) / area.Height - 1e-6);
            if (!((lastX - firstX) * (lastY - firstY) <= MaximumGradientParts)) return null;
            for (double y = firstY; y < lastY; y++) for (double x = firstX; x < lastX; x++) tiles.Add((x, y));
            return tiles;

            (double X, double Y) Back(double x, double y) {
                double dx = x / _canvas.OutputScale - toPage.Dx, dy = y / _canvas.OutputScale - toPage.Dy;
                return ((dx * toPage.M22 - dy * toPage.M21) / determinant, (dy * toPage.M11 - dx * toPage.M12) / determinant);
            }
        }

        /// <summary>Moves a brush to one of its copies, every second one mirrored in the modes that flip.</summary>
        private static Matrix TileTransform(PlusBrush brush, double column, double row) {
            PlusRectangle area = brush.Bounds;
            bool flipX = brush.Wrap is 1 or 3 && column % 2 != 0, flipY = brush.Wrap is 2 or 3 && row % 2 != 0;
            return new Matrix(flipX ? -1 : 1, 0, 0, flipY ? -1 : 1, column * area.Width + (flipX ? 2D * area.X + area.Width : 0),
                row * area.Height + (flipY ? 2D * area.Y + area.Height : 0));
        }

        /// <summary>The colours from a boundary colour (0) to the centre (1).</summary>
        private static List<(double Offset, uint Color)> PathStops(PlusBrush brush, uint edge) {
            List<(double Offset, uint Color)> stops = brush.Blend.ConvertAll(stop => (stop.Position,
                stop.Preset ?? (brush.IsGammaCorrected ? BlendLight(edge, brush.CenterColor, stop.Factor) : Blend(edge, brush.CenterColor, stop.Factor))));
            return brush.IsGammaCorrected ? CorrectGamma(stops) : stops;
        }

        private static string EllipseData(PlusRectangle area, Matrix place, double scale) {
            const double Kappa = 0.5522847498D;
            var points = new (double X, double Y)[] {
                (1, 0), (1, Kappa), (Kappa, 1), (0, 1), (-Kappa, 1), (-1, Kappa), (-1, 0), (-1, -Kappa), (-Kappa, -1), (0, -1), (Kappa, -1), (1, -Kappa), (1, 0)
            };
            var data = new StringBuilder();
            for (int index = 0; index < points.Length; index++) {
                (double x, double y) = place.Apply(area.X + area.Width / 2D * (1 + points[index].X), area.Y + area.Height / 2D * (1 + points[index].Y));
                data.Append(index == 0 ? "M" : index % 3 == 1 ? "C" : " ").Append(Number(x * scale)).Append(' ').Append(Number(y * scale));
            }
            return data.Append('Z').ToString();
        }

        private string EllipseData(PlusRectangle area, Matrix place) => EllipseData(area, place, _canvas.OutputScale);

        private string RadialPaint(PlusBrush brush, Matrix place) {
            PlusRectangle area = brush.Bounds;
            double scale = _canvas.OutputScale;
            // The unit circle placed over the ellipse of the boundary.
            Matrix circle = Matrix.Then(Matrix.Then(new Matrix(area.Width / 2D, 0, 0, area.Height / 2D, area.X + area.Width / 2D, area.Y + area.Height / 2D), place),
                new Matrix(scale, 0, 0, scale, 0, 0));
            double fx = (brush.Center.X - area.X) / area.Width * 2D - 1D, fy = (brush.Center.Y - area.Y) / area.Height * 2D - 1D;
            double distance = Math.Sqrt(fx * fx + fy * fy);
            if (distance > 0.95D) (fx, fy) = (fx / distance * 0.95D, fy / distance * 0.95D);
            // Positions run from the boundary to the centre, the other way round than in a radial gradient.
            IEnumerable<GradientStop> stops = PathStops(brush, brush.BoundaryColors[0]).AsEnumerable().Reverse()
                .Select(stop => new GradientStop(1D - stop.Offset, ColorRef(stop.Color), (stop.Color >> 24) / 255D));
            string id = _canvas.AddDefinition(name => "<radialGradient id=\"" + name + "\" gradientUnits=\"userSpaceOnUse\" cx=\"0\" cy=\"0\" r=\"1\" fx=\"" + Number(fx) +
                "\" fy=\"" + Number(fy) + "\" gradientTransform=\"matrix(" + Direction(circle.M11) + " " + Direction(circle.M12) + " " + Direction(circle.M21) + " " +
                Direction(circle.M22) + " " + Number(circle.Dx) + " " + Number(circle.Dy) + ")\">" + GradientStops(stops) + "</radialGradient>\n");
            return "url(#" + id + ")";
        }
    }
}
