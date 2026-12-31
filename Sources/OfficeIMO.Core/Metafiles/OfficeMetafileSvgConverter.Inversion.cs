using System.Globalization;
using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    // Every step of a gradient is a layer. A picture that keeps more of them open is not one that inverts them back.
    private const int MaximumInvertedLayers = 4096;

    private static bool IsInverting(int mode) => mode is 6 or 7 or 10;

    /// <summary>The colour that R2_NOT, R2_XORPEN and R2_NOTXORPEN invert the page with.</summary>
    private static int InvertingColor(int color, int mode) => mode == 6 ? 0xFFFFFF : mode == 10 ? ~color & 0xFFFFFF : color;

    /// <summary>One XOR fill or bitmap that is not taken back yet.</summary>
    private sealed class InvertedLayer {
        private List<List<(double X, double Y)>>? _rings;
        private List<(double X, double Y)>? _samples;

        internal InvertedLayer(string name, string path, bool evenOdd, MetafileBrush? brush, OfficeRasterImage? image, ImageFrame frame) {
            Name = name; Path = path; EvenOdd = evenOdd; Brush = brush; Image = image; Frame = frame;
        }

        /// <summary>The record to report when nothing inverts the layer back.</summary>
        internal string Name { get; }
        internal string Path { get; }
        internal bool EvenOdd { get; }
        /// <summary>The brush of a fill; a bitmap has none.</summary>
        internal MetafileBrush? Brush { get; }
        internal OfficeRasterImage? Image { get; }
        internal ImageFrame Frame { get; }
        internal int Ordinal { get; set; }
        internal string? ClipIds { get; set; }
        internal int ClipDepth { get; set; }
        internal (double Left, double Top, double Right, double Bottom)? ClipRectangle { get; set; }
        internal (double Left, double Top, double Right, double Bottom) Area { get; set; }
        /// <summary>The state of the open layers the shown colour was worked out for.</summary>
        internal int Version { get; set; } = -1;
        /// <summary>The colour of the part no later layer covers, or <c>null</c> when nothing of it is seen.</summary>
        internal int? Shown { get; set; }
        internal bool HasCurvedClip => ClipIds != null && ClipRectangle == null;

        internal bool Matches(InvertedLayer other) =>
            Path == other.Path && EvenOdd == other.EvenOdd && ClipIds == other.ClipIds &&
            (Brush == null ? other.Brush == null : other.Brush != null && SameBrush(Brush, other.Brush)) &&
            (Image == null ? other.Image == null : other.Image != null && Image.Width == other.Image.Width && Image.Height == other.Image.Height &&
                Image.PixelBuffer.SequenceEqual(other.Image.PixelBuffer));

        internal List<List<(double X, double Y)>> Rings => _rings ??= ParsePath(Path).Select(part => part.Flatten()).ToList();

        internal bool Contains(double x, double y) {
            if (x < Area.Left || x > Area.Right || y < Area.Top || y > Area.Bottom) return false;
            int winding = 0, crossings = 0;
            foreach (List<(double X, double Y)> ring in Rings) {
                for (int index = 0; index < ring.Count; index++) {
                    (double X, double Y) from = ring[index], to = ring[index + 1 == ring.Count ? 0 : index + 1];
                    if (from.Y <= y == to.Y <= y || from.X + (y - from.Y) / (to.Y - from.Y) * (to.X - from.X) <= x) continue;
                    crossings++;
                    winding += from.Y < to.Y ? 1 : -1;
                }
            }
            return EvenOdd ? (crossings & 1) != 0 : winding != 0;
        }

        /// <summary>A few points inside the layer, found on three lines across it.</summary>
        internal List<(double X, double Y)> Samples {
            get {
                if (_samples != null) return _samples;
                _samples = new List<(double X, double Y)>();
                foreach (double part in new[] { 0.23D, 0.49D, 0.77D }) {
                    double y = Area.Top + (Area.Bottom - Area.Top) * part;
                    var edges = new List<double>();
                    foreach (List<(double X, double Y)> ring in Rings) {
                        for (int index = 0; index < ring.Count; index++) {
                            (double X, double Y) from = ring[index], to = ring[index + 1 == ring.Count ? 0 : index + 1];
                            if (from.Y <= y != to.Y <= y) edges.Add(from.X + (y - from.Y) / (to.Y - from.Y) * (to.X - from.X));
                        }
                    }
                    edges.Sort();
                    _samples.AddRange(Enumerable.Range(0, Math.Max(0, edges.Count - 1)).OrderByDescending(index => edges[index + 1] - edges[index])
                        .Select(index => ((edges[index] + edges[index + 1]) / 2D, y)).Where(point => Contains(point.Item1, point.y)).Take(2));
                }
                return _samples;
            }
        }
    }

    /// <remarks>
    /// Pictures without clipping draw a gradient or bitmap into a shape by inverting the page with it (XOR), drawing the shape in
    /// black and inverting the page with the same content again: the page is back everywhere but in the shape, which now shows the
    /// content. Every inversion is kept as a layer until the same one follows, and a shape drawn meanwhile is written with the
    /// layers it lies under.
    /// </remarks>
    private sealed partial class SvgCanvas {
        private readonly List<InvertedLayer> _layers = new();
        private int _layerVersion, _inversionCount;

        /// <summary>The inversions a first playback found no counterpart for. They are left out from the start.</summary>
        internal HashSet<int>? UnmatchedInversions { get; set; }

        /// <summary>The brush the current line, text or bitmap shows through in, when it lies under an open inversion.</summary>
        internal MetafileBrush? InvertBrush { get; private set; }

        /// <summary>The colour a line, text or bitmap shows once the inversions it lies under are taken back.</summary>
        internal int Paint(int color) => InvertBrush is { } brush ? (brush.IsTiled ? AverageColor(this, brush) : brush.Color) ^ color : color;

        internal void Invert(string name, string path, MetafileBrush brush) =>
            Invert(new InvertedLayer(name, path, State.PolyFillMode != 2, brush, null, default));

        internal void Invert(string name, OfficeRasterImage image, ImageFrame frame, string? clipIds, int clipDepth) {
            (double X, double Y) far = (frame.Right.X + frame.Down.X - frame.Origin.X, frame.Right.Y + frame.Down.Y - frame.Origin.Y);
            string path = "M" + Point(frame.Origin) + "L" + Point(frame.Right) + "L" + Point(far) + "L" + Point(frame.Down) + "Z";
            var layer = new InvertedLayer(name, path, true, null, image, frame) { ClipIds = clipIds, ClipDepth = clipDepth };
            Invert(layer, clipIds == State.ClipIds);

            static string Point((double X, double Y) point) => Number(point.X) + " " + Number(point.Y);
        }

        private void Invert(InvertedLayer layer, bool currentClip = true) {
            if (Muted || layer.Path.Length == 0) return;
            FlushLoneInversion();
            layer.Ordinal = _inversionCount++;
            // Every inversion is compared with the open ones.
            if (UnmatchedInversions?.Contains(layer.Ordinal) == true || !TryChargeBitmap(4L * _layers.Count + 1, layer.Path.Length)) {
                Omit(layer.Name);
                return;
            }
            if (currentClip) {
                layer.ClipIds = State.ClipIds;
                layer.ClipDepth = State.ClipIds == null ? 0 : State.ClipDepth;
                layer.ClipRectangle = State.ClipRectangle;
            }
            _layerVersion++;
            int match = _layers.FindIndex(layer.Matches);
            if (match >= 0) {
                _layers.RemoveAt(match);
                return;
            }
            (double Left, double Top, double Right, double Bottom) area = Bounds(layer.Path);
            if (layer.ClipRectangle is { } clip)
                area = (Math.Max(area.Left, clip.Left), Math.Max(area.Top, clip.Top), Math.Min(area.Right, clip.Right), Math.Min(area.Bottom, clip.Bottom));
            layer.Area = area;
            if (_layers.Count < MaximumInvertedLayers) _layers.Add(layer);
            else Omit(layer.Name);
        }

        /// <summary>Reports the inversions nothing took back and returns their positions among all inversions.</summary>
        private HashSet<int>? FinishInversions() {
            foreach (InvertedLayer layer in _layers) Omit(layer.Name);
            return _layers.Count == 0 ? null : new HashSet<int>(_layers.Select(layer => layer.Ordinal));
        }

        /// <summary>A bitmap held back for its mask is a layer once anything else is drawn.</summary>
        private void FlushLoneInversion() {
            if (Pending is { IsLoneInversion: true }) FlushBitmap();
        }

        private List<InvertedLayer> LayersOver((double Left, double Top, double Right, double Bottom) bounds) {
            double tolerance = 0.01D * Hairline;
            return _layers.FindAll(layer => layer.Area.Left < bounds.Right - tolerance && layer.Area.Right > bounds.Left + tolerance &&
                layer.Area.Top < bounds.Bottom - tolerance && layer.Area.Bottom > bounds.Top + tolerance);
        }

        private static bool Covers(InvertedLayer layer, (double Left, double Top, double Right, double Bottom) bounds, double tolerance) =>
            layer.Area.Left <= bounds.Left + tolerance && layer.Area.Right >= bounds.Right - tolerance &&
            layer.Area.Top <= bounds.Top + tolerance && layer.Area.Bottom >= bounds.Bottom - tolerance;

        /// <summary>Finds the colour a line shows through in.</summary>
        /// <returns>The inversions to draw the line in one by one, when it runs through several colours.</returns>
        internal List<InvertedLayer>? PlaceStroke(string path) {
            InvertBrush = null;
            FlushLoneInversion();
            return _layers.Count == 0 ? null : PlaceShape(Bounds(path), split: State.ForegroundMix is not (9 or 15));
        }

        /// <summary>The clips a layer was drawn under that the current shape is not in.</summary>
        private string[] ClipsOf(InvertedLayer layer) =>
            layer.ClipIds == null || layer.ClipIds == State.ClipIds ? Array.Empty<string>() : layer.ClipIds.Split(' ');

        /// <summary>The groups around a shape that is drawn layer by layer.</summary>
        private int LayerNesting(List<InvertedLayer> layers) =>
            ElementNestingDepth + 1 + layers.Max(layer => layer.ClipIds == State.ClipIds ? 0 : layer.ClipDepth);

        /// <summary>Draws a line once more in each inversion it runs through, in the colour that part shows.</summary>
        internal void StrokeInParts(string path, List<InvertedLayer> layers) {
            int nesting = LayerNesting(layers);
            foreach (InvertedLayer layer in layers) {
                if (layer.Shown is not { } shown) continue;
                InvertBrush = new MetafileBrush { Color = shown };
                if (StrokeAttributes(this) is not { } stroke) continue;
                string clip = AddDefinition(id => "<clipPath id=\"" + id + "\" clipPathUnits=\"userSpaceOnUse\"><path d=\"" + layer.Path +
                    "\" clip-rule=\"" + (layer.EvenOdd ? "evenodd" : "nonzero") + "\"/></clipPath>\n");
                var element = new StringBuilder();
                string[] clips = ClipsOf(layer);
                foreach (string id in clips) element.Append("<g clip-path=\"url(#").Append(id).Append(")\">");
                element.Append("<g clip-path=\"url(#").Append(clip).Append(")\"><path d=\"").Append(path).Append("\" fill=\"none\"").Append(stroke).Append("/></g>");
                for (int index = 0; index < clips.Length; index++) element.Append("</g>");
                AddElement(element.ToString(), nesting);
            }
        }

        /// <summary>Finds the colour that lines, text and bitmaps in an area show through in. They can take one colour only.</summary>
        internal List<InvertedLayer>? PlaceShape((double Left, double Top, double Right, double Bottom) bounds, bool split = false) {
            InvertBrush = null;
            FlushLoneInversion();
            if (_layers.Count == 0) return null;
            bounds = Clipped(bounds);
            // A line across or down has no area of its own.
            double half = Hairline / 2D;
            if (bounds.Right - bounds.Left < Hairline) (bounds.Left, bounds.Right) = (bounds.Left - half, bounds.Right + half);
            if (bounds.Bottom - bounds.Top < Hairline) (bounds.Top, bounds.Bottom) = (bounds.Top - half, bounds.Bottom + half);
            List<InvertedLayer> over = LayersOver(bounds);
            if (over.Count == 0) return null;
            string name = over[0].Name;
            if (over.Any(layer => layer.Image != null || layer.HasCurvedClip && layer.ClipIds != State.ClipIds)) {
                Omit(name);
                return null;
            }
            if (over.Count == 1 && over[0].Brush!.IsTiled) {
                InvertBrush = over[0].Brush;
                if (!Covers(over[0], bounds, 2D * Hairline)) Omit(name);
                return null;
            }
            int? color = null;
            bool uniform = true;
            foreach (double down in new[] { 0.5D, 0.03D, 0.97D }) {
                foreach (double across in new[] { 0.5D, 0.03D, 0.97D }) {
                    if (!TryColorAt(over, bounds.Left + (bounds.Right - bounds.Left) * across, bounds.Top + (bounds.Bottom - bounds.Top) * down, out int shown)) return null;
                    color ??= shown;
                    uniform &= color == shown;
                }
            }
            if (color != 0) InvertBrush = new MetafileBrush { Color = color!.Value };
            if (uniform) return null;
            split &= over.All(layer => !layer.Brush!.IsTiled) && (State.ClipIds == null ? 0 : State.ClipDepth) + LayerNesting(over) <= SvgReaderNestingDepth;
            if (split && TryShowLayers(over)) {
                // The parts are drawn over the whole line, which keeps its own colour beside them.
                InvertBrush = null;
                return over;
            }
            if (!split) Omit(name);
            return null;
        }

        private bool TryColorAt(List<InvertedLayer> layers, double x, double y, out int color) {
            color = 0;
            long tested = 0;
            foreach (InvertedLayer layer in layers) {
                tested += 1 + layer.Path.Length / 8;
                if (layer.Contains(x, y)) color ^= layer.Brush == null ? 0 : layer.Brush.IsTiled ? AverageColor(this, layer.Brush) : layer.Brush.Color;
            }
            return TryChargeBitmap(tested, 0);
        }

        /// <summary>
        /// Works out what each layer shows where no later one covers it. Layers beside each other or inside each other have one
        /// colour there; others are reported.
        /// </summary>
        private bool TryShowLayers(List<InvertedLayer> layers) {
            for (int index = 0; index < layers.Count; index++) {
                InvertedLayer layer = layers[index];
                if (layer.Version == _layerVersion) continue;
                layer.Version = _layerVersion;
                layer.Shown = null;
                List<InvertedLayer> near = LayersOver(layer.Area);
                int position = near.IndexOf(layer);
                bool alone = near.Count == 1;
                // Each point is looked up in every layer near it.
                if (!TryChargeBitmap(8L * _layers.Count + near.Sum(other => 32L + other.Path.Length), 0)) return false;
                foreach ((double x, double y) in layer.Samples) {
                    if (near.Skip(position + 1).Any(later => later.Contains(x, y))) continue;
                    if (!TryColorAt(near, x, y, out int color)) return false;
                    if (!alone && (layer.Image != null || near.Take(position).Any(earlier => earlier.Image != null && earlier.Contains(x, y))) ||
                        layer.Shown is { } before && before != color) {
                        Omit(layer.Name);
                        return false;
                    }
                    layer.Shown = color;
                }
                // Too thin to find a point inside: nothing can lie over it that matters.
                if (layer.Samples.Count == 0) layer.Shown = layer.Brush?.Color ?? 0;
            }
            return true;
        }

        /// <summary>Writes a filled shape that lies under open inversions.</summary>
        /// <returns><c>false</c> when no inversion reaches the shape, so that it is filled like any other.</returns>
        internal bool TryFillInverted(string path, bool evenOdd, MetafileBrush brush, int mode) {
            if (Muted) return false;
            // The colour found for the last line says nothing about this shape.
            InvertBrush = null;
            FlushLoneInversion();
            if (_layers.Count == 0) return false;
            (double Left, double Top, double Right, double Bottom) bounds = Clipped(Bounds(path));
            List<InvertedLayer> over = LayersOver(bounds);
            if (over.Count == 0 || !TryChargeBitmap(8L * _layers.Count, 0)) return false;
            if (ShapeUnderInversion(brush, mode) is not { } shape) return true;
            string opacity = OpacityAttribute("opacity", shape.Opacity), rule = evenOdd ? "evenodd" : "nonzero";
            InvertedLayer first = over[0];
            if (over.Count == 1 && first.Brush != null && !first.HasCurvedClip && Rectangle(first) && Covers(first, bounds, 2D * Hairline)) {
                AddElement("<path d=\"" + path + "\" fill=\"" + LayerPaint(first, first.Brush.Color, shape.Color) + "\"" + opacity + " fill-rule=\"" + rule + "\" stroke=\"none\"/>");
                return true;
            }
            if (!TryShowLayers(over)) return true;
            int nesting = LayerNesting(over);
            if ((State.ClipIds == null ? 0 : State.ClipDepth) + nesting > SvgReaderNestingDepth) {
                Omit(first.Name);
                return true;
            }

            string clip = AddDefinition(id => "<clipPath id=\"" + id + "\" clipPathUnits=\"userSpaceOnUse\"><path d=\"" + path + "\" clip-rule=\"" + rule + "\"/></clipPath>\n");
            var group = new StringBuilder("<g clip-path=\"url(#" + clip + ")\"" + opacity + ">");
            double margin = 2D * Hairline;
            group.Append("<path d=\"").Append(RectanglePath(bounds.Left - margin, bounds.Top - margin, bounds.Right + margin, bounds.Bottom + margin))
                .Append("\" fill=\"").Append(Color(shape.Color)).Append("\"/>");
            foreach (InvertedLayer layer in over) {
                if (layer.Shown is not { } shown) continue;
                string[] clips = ClipsOf(layer);
                foreach (string id in clips) group.Append("<g clip-path=\"url(#").Append(id).Append(")\">");
                if (layer.Image is { } image) {
                    if (shape.Color != 0) Omit(layer.Name);
                    group.Append(ImageMarkup(PngUri(image), image.Width, image.Height, 0, 0, image.Width, image.Height, layer.Frame, 1D));
                } else {
                    // A line of the same colour closes the seam to the neighbour, which covers it again on its own side.
                    string paint = LayerPaint(layer, shown, shape.Color);
                    group.Append("<path d=\"").Append(layer.Path).Append("\" fill=\"").Append(paint).Append("\" fill-rule=\"").Append(layer.EvenOdd ? "evenodd" : "nonzero").Append('"');
                    if (paint[0] == '#') group.Append(" stroke=\"").Append(paint).Append("\" stroke-width=\"").Append(Number(Hairline)).Append("\" stroke-linejoin=\"bevel\"");
                    group.Append("/>");
                }
                for (int index = 0; index < clips.Length; index++) group.Append("</g>");
                // The group is collected before it is counted, so a large one must not grow without limit.
                if (group.Length > MaximumSvgCharacters / 2) throw new InvalidDataException("The metafile is too large to convert.");
            }
            AddElement(group.Append("</g>").ToString(), nesting);
            return true;

            // A frame or a slanted strip does not fill the box around it.
            static bool Rectangle(InvertedLayer layer) => layer.Rings.Count == 1 && layer.Rings[0] is { Count: 4 } corners &&
                Math.Abs(Math.Abs((corners[2].X - corners[0].X) * (corners[3].Y - corners[1].Y) - (corners[3].X - corners[1].X) * (corners[2].Y - corners[0].Y)) / 2D -
                    (corners.Max(point => point.X) - corners.Min(point => point.X)) * (corners.Max(point => point.Y) - corners.Min(point => point.Y))) < 0.01D;
        }

        private string LayerPaint(InvertedLayer layer, int shown, int color) =>
            !layer.Brush!.IsTiled ? Color(shown ^ color) : color == 0 ? TiledPaint(this, layer.Brush, 13) : Color(AverageColor(this, layer.Brush) ^ color);

        /// <summary>The colour a fill leaves on an inverted page, and how much of the shape it covers.</summary>
        private (int Color, double Opacity)? ShapeUnderInversion(MetafileBrush brush, int mode) {
            int color = brush.IsTiled ? AverageColor(this, brush) : brush.Color;
            switch (mode) {
                case 11: return null;
                case 1: return (0, 1D);
                case 16: return (0xFFFFFF, 1D);
                case 4: return (~color & 0xFFFFFF, 1D);
                case 9 or 15: {
                    // Where the brush is white, AND leaves the page as it is; where it is black, OR does. A pattern of dots in
                    // black and white stands for transparency.
                    int neutral = mode == 9 ? 0xFFFFFF : 0;
                    if (color == neutral) return null;
                    if (color == (~neutral & 0xFFFFFF)) return (color, 1D);
                    int gray = color & 0xFF;
                    if (!brush.IsTiled || (color >> 8 & 0xFF) != gray || (color >> 16 & 0xFF) != gray) {
                        Omit("inverting raster mode");
                        return null;
                    }
                    return (~neutral & 0xFFFFFF, mode == 9 ? 1D - gray / 255D : gray / 255D);
                }
                default: return (color, 1D);
            }
        }
    }

    /// <summary>One part of path data written by this converter: its points, and which of them are the ends of lines and curves.</summary>
    private sealed class PathPart {
        /// <summary>The start point, then one point for a line or three for a curve.</summary>
        internal List<(double X, double Y)> Points { get; } = new();
        /// <summary>For every line or curve, whether it is a curve.</summary>
        internal List<bool> Curves { get; } = new();
        internal bool IsClosed { get; set; }

        /// <summary>The part as a polygon with eight lines for each curve.</summary>
        internal List<(double X, double Y)> Flatten(int steps = 8) {
            var flat = new List<(double X, double Y)> { Points[0] };
            int at = 0;
            foreach (bool curve in Curves) {
                if (!curve) {
                    flat.Add(Points[++at]);
                    continue;
                }
                for (int step = 1; step <= steps; step++) flat.Add(OnCurve(Points[at], Points[at + 1], Points[at + 2], Points[at + 3], step / (double)steps));
                at += 3;
            }
            if (flat.Count > 1 && flat[0] == flat[flat.Count - 1]) flat.RemoveAt(flat.Count - 1);
            return flat;
        }
    }

    private static (double X, double Y) OnCurve((double X, double Y) a, (double X, double Y) b, (double X, double Y) c, (double X, double Y) d, double t) {
        double u = 1D - t, wa = u * u * u, wb = 3D * u * u * t, wc = 3D * u * t * t, wd = t * t * t;
        return (wa * a.X + wb * b.X + wc * c.X + wd * d.X, wa * a.Y + wb * b.Y + wc * c.Y + wd * d.Y);
    }

    /// <summary>Reads back absolute path data with the commands M, L, H, V, C and Z.</summary>
    private static List<PathPart> ParsePath(string path) {
        var parts = new List<PathPart>();
        PathPart? part = null;
        int at = 0;
        while (at < path.Length) {
            char command = path[at++];
            if (command == 'Z') {
                if (part != null) part.IsClosed = true;
                continue;
            }
            int pairs = command == 'C' ? 3 : 1;
            // A line after a closed part starts where that part started.
            if (command == 'M' || part == null || part.IsClosed) {
                (double X, double Y)? start = command == 'M' || part == null ? null : part.Points[0];
                parts.Add(part = new PathPart());
                if (start is { } point) part.Points.Add(point);
            }
            if (command != 'M' && part.Points.Count > 0) part.Curves.Add(command == 'C');
            if (command is 'H' or 'V') {
                (double X, double Y) before = part.Points[part.Points.Count - 1];
                part.Points.Add(command == 'H' ? (Next(), before.Y) : (before.X, Next()));
                continue;
            }
            for (int pair = 0; pair < pairs; pair++) {
                double x = Next();
                part.Points.Add((x, Next()));
            }
        }
        return parts;

        double Next() {
            while (at < path.Length && path[at] == ' ') at++;
            int start = at;
            while (at < path.Length && (path[at] is >= '0' and <= '9' or '.' or '-')) at++;
            return double.Parse(path.Substring(start, at - start), CultureInfo.InvariantCulture);
        }
    }
}
