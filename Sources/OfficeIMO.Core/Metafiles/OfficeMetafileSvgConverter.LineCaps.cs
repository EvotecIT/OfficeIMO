using System.Text;

namespace OfficeIMO.Drawing;

internal static partial class OfficeMetafileSvgConverter {
    private sealed partial class EmfPlusPlayer {
        /// <summary>The shape a custom line end draws, in pen widths. Its origin is the end of the line and y points away from the line.</summary>
        private sealed class PlusCap {
            /// <summary>How far the line stops before its end.</summary>
            internal double Inset { get; set; }
            internal double Scale { get; set; } = 1D;
            internal PlusPath? Fill { get; set; }
            internal PlusPath? Line { get; set; }
            internal int Join { get; set; }
        }

        private static PlusCap ReadCap(Reader reader) {
            reader.UInt32();
            var cap = new PlusCap();
            if (reader.Int32() == 1) {
                // An arrow of adjustable size.
                double width = reader.Single(), height = reader.Single(), middle = reader.Single();
                bool filled = reader.Int32() != 0;
                reader.Int32();
                reader.Int32();
                cap.Join = reader.Int32();
                reader.Single();
                cap.Scale = reader.Single();
                cap.Inset = width > 0 ? height / width : 0;
                var points = new List<(double X, double Y)> { (-width / 2D, -height), (0, 0), (width / 2D, -height) };
                if (filled && middle != 0) points.Add((0, middle - height));
                var path = new PlusPath { Points = points, Types = points.Select((_, index) => (byte)(index == 0 ? 0 : filled && index == points.Count - 1 ? 0x81 : 1)).ToArray() };
                if (filled) cap.Fill = path;
                else cap.Line = path;
                return cap;
            }
            int flags = reader.Int32();
            reader.Int32();
            cap.Inset = reader.Single();
            reader.Int32();
            reader.Int32();
            cap.Join = reader.Int32();
            reader.Single();
            cap.Scale = reader.Single();
            reader.Singles(4);
            if ((flags & 1) != 0) cap.Fill = ReadPath(reader.Part(reader.Int32()));
            if ((flags & 2) != 0) cap.Line = ReadPath(reader.Part(reader.Int32()));
            return cap;
        }

        /// <summary>The standard line ends as shapes. Anchors are never drawn for a line thinner than two pixels.</summary>
        private static PlusCap? StandardCap(int kind) {
            const double Kappa = 0.5522847498D;
            switch (kind) {
                case 1: return Polygon((-0.5, -0.1), (-0.5, 0.5), (0.5, 0.5), (0.5, -0.1));
                case 2: return Curves(0.5D);
                case 3: return Polygon((-0.5, -0.1), (-0.5, 0), (0, 0.5), (0.5, 0), (0.5, -0.1));
                case 0x11: return Polygon((-0.7071, -0.7071), (-0.7071, 0.7071), (0.7071, 0.7071), (0.7071, -0.7071));
                case 0x12: return Curves(1D);
                case 0x13: return Polygon((-1, 0), (0, 1), (1, 0), (0, -1));
                case 0x14: {
                    PlusCap arrow = Polygon((-1, -1.7321), (0, 0), (1, -1.7321));
                    arrow.Inset = 1D;
                    return arrow;
                }
                default: return null;
            }

            static PlusCap Polygon(params (double X, double Y)[] points) => new() {
                Fill = new PlusPath { Points = points.ToList(), Types = points.Select((_, index) => (byte)(index == 0 ? 0 : index == points.Length - 1 ? 0x81 : 1)).ToArray() }
            };
            static PlusCap Curves(double r) {
                const double K = Kappa;
                var points = new List<(double X, double Y)> {
                    (r, 0), (r, r * K), (r * K, r), (0, r), (-r * K, r), (-r, r * K), (-r, 0), (-r, -r * K), (-r * K, -r), (0, -r), (r * K, -r), (r, -r * K), (r, 0)
                };
                return new PlusCap { Fill = new PlusPath { Points = points, Types = points.Select((_, index) => (byte)(index == 0 ? 0 : index == 12 ? 0x83 : 3)).ToArray() } };
            }
        }

        /// <summary>Draws lines whose ends are shapes of their own: both ends differ, or they are anchors, arrows or custom shapes.</summary>
        private void StrokeWithCaps(string path, PlusPen pen, int color, double opacity, double width, string join) {
            PlusCap? start = pen.StartShape ?? StandardCap(pen.StartCap), end = pen.EndShape ?? StandardCap(pen.EndCap);
            var lines = new StringBuilder();
            var fills = new StringBuilder();
            var strokes = new StringBuilder();
            string? strokeJoin = null;
            bool closedShapes = true;
            foreach (PathPart part in ParsePath(path)) {
                if (part.IsClosed || part.Curves.Count == 0) {
                    Append(lines, part);
                    continue;
                }
                (double X, double Y) first = part.Points[0], last = part.Points[part.Points.Count - 1];
                if (part.Points.All(point => point == first)) continue;
                // Both ends are measured on the whole line, so that a short one keeps the directions of its ends.
                (double X, double Y) beforeEnd = Cut(part, end?.Inset * width ?? 0, out PathPart? rest);
                PathPart reversed = Reverse(rest ?? part);
                (double X, double Y) afterStart = Cut(reversed, start?.Inset * width ?? 0, out PathPart? line);
                if (line != null && rest != null) Append(lines, Reverse(line));
                AddShape(start, first, afterStart);
                AddShape(end, last, beforeEnd);
            }
            if (lines.Length == 0 && fills.Length == 0 && strokes.Length == 0) return;

            // Line and shapes overlap, so transparency belongs to all of them together.
            int nesting = ElementNestingDepth + (opacity < 1D ? 1 : 0);
            bool grouped = opacity < 1D && (_canvas.State.ClipIds == null ? 0 : _canvas.State.ClipDepth) + nesting <= SvgReaderNestingDepth;
            double own = grouped ? 1D : opacity;
            string strokeAttributes = " fill=\"none\"" + StrokeMarkup(_canvas, color, own, width, DashCap(pen), join, pen.Dashes, width, pen.DashOffset);
            var elements = new List<string>();
            if (lines.Length > 0) elements.Add("<path d=\"" + lines + "\"" + strokeAttributes + "/>");
            if (fills.Length > 0) elements.Add("<path d=\"" + fills + "\" fill=\"" + Color(color) + "\"" + OpacityAttribute("fill-opacity", own) + (closedShapes ? string.Empty : " fill-rule=\"nonzero\"") + " stroke=\"none\"/>");
            if (strokes.Length > 0) elements.Add("<path d=\"" + strokes + "\" fill=\"none\"" + StrokeMarkup(_canvas, color, own, width, "butt", strokeJoin!, null, width, 0) + "/>");
            if (grouped) _canvas.AddElement("<g" + OpacityAttribute("opacity", opacity) + ">" + string.Concat(elements) + "</g>", nesting);
            else foreach (string element in elements) _canvas.AddElement(element);

            void AddShape(PlusCap? cap, (double X, double Y) at, (double X, double Y) from) {
                if (cap == null) return;
                double x = at.X - from.X, y = at.Y - from.Y, length = Math.Sqrt(x * x + y * y);
                if (length <= 0) return;
                (x, y) = (x / length, y / length);
                // Filled shapes keep a size of two pixels at least.
                double filled = Math.Max(width, IsPlain(cap) ? 0 : 2D * _canvas.Hairline) * cap.Scale;
                if (cap.Fill != null) AppendShape(fills, cap.Fill, new Matrix(-y * filled, x * filled, x * filled, y * filled, at.X, at.Y));
                if (cap.Line == null) return;
                AppendShape(strokes, cap.Line, new Matrix(-y * width * cap.Scale, x * width * cap.Scale, x * width * cap.Scale, y * width * cap.Scale, at.X, at.Y));
                strokeJoin ??= Join(cap.Join);
            }

            bool IsPlain(PlusCap cap) => cap == start && pen.StartShape == null && pen.StartCap < 0x10 || cap == end && pen.EndShape == null && pen.EndCap < 0x10;

            void AppendShape(StringBuilder target, PlusPath shape, Matrix place) {
                // A long shape is written for every line.
                if (!_canvas.TryChargePoints(shape.Points.Count)) return;
                for (int index = 0; index < shape.Points.Count; index++) {
                    int type = shape.Types[index] & 7;
                    if (type == 3 && index > 0 && index + 2 < shape.Points.Count) {
                        target.Append('C').Append(At(index)).Append(' ').Append(At(index + 1)).Append(' ').Append(At(index + 2));
                        index += 2;
                    } else {
                        target.Append(type == 0 || index == 0 ? 'M' : 'L').Append(At(index));
                    }
                    if ((shape.Types[index] & 0x80) != 0) target.Append('Z');
                }
                closedShapes = false;
                if (target.Length > MaximumSvgCharacters / 2) throw new InvalidDataException("The metafile is too large to convert.");

                string At(int index) {
                    (double x, double y) = place.Apply(shape.Points[index].X, shape.Points[index].Y);
                    return Number(x) + " " + Number(y);
                }
            }

            static void Append(StringBuilder target, PathPart part) {
                target.Append('M').Append(Number(part.Points[0].X)).Append(' ').Append(Number(part.Points[0].Y));
                int at = 1;
                foreach (bool curve in part.Curves) {
                    target.Append(curve ? 'C' : 'L');
                    for (int point = 0; point < (curve ? 3 : 1); point++, at++)
                        target.Append(point == 0 ? string.Empty : " ").Append(Number(part.Points[at].X)).Append(' ').Append(Number(part.Points[at].Y));
                }
                if (part.IsClosed) target.Append('Z');
            }
        }

        private static string Join(int join) => join == 1 ? "bevel" : join == 2 ? "round" : "miter";

        private static string DashCap(PlusPen pen) => pen.Dashes == null || pen.DashCap == 0 ? "butt" : "round";

        private static PathPart Reverse(PathPart part) {
            var reversed = new PathPart();
            reversed.Points.AddRange(part.Points);
            reversed.Points.Reverse();
            reversed.Curves.AddRange(part.Curves);
            reversed.Curves.Reverse();
            return reversed;
        }

        /// <summary>Ends a line before a distance from its last point.</summary>
        /// <param name="part">The line.</param>
        /// <param name="distance">How much of it is left out.</param>
        /// <param name="rest">The shorter line, or <c>null</c> when nothing is left.</param>
        /// <returns>The point at that distance, or one close to the end when nothing is cut.</returns>
        private (double X, double Y) Cut(PathPart part, double distance, out PathPart? rest) {
            (double X, double Y) end = part.Points[part.Points.Count - 1];
            double reach = Math.Max(distance, 0.1D * _canvas.Hairline);
            rest = distance > 0 ? null : part;
            int last = part.Points.Count - 1;
            for (int segment = part.Curves.Count - 1; segment >= 0; segment--) {
                bool curve = part.Curves[segment];
                int first = last - (curve ? 3 : 1);
                if (Away(part.Points[first]) < reach && !(curve && (Away(part.Points[first + 1]) >= reach || Away(part.Points[first + 2]) >= reach) && Away(At(0.5D)) >= reach)) {
                    last = first;
                    continue;
                }
                double outside = Away(part.Points[first]) >= reach ? 0D : 0.5D, inside = 1D;
                for (int step = 0; step < 40; step++) {
                    double middle = (outside + inside) / 2D;
                    if (Away(At(middle)) >= reach) outside = middle;
                    else inside = middle;
                }
                (double X, double Y) cut = At(outside);
                if (distance > 0) {
                    rest = new PathPart();
                    rest.Points.AddRange(part.Points.Take(first + 1));
                    rest.Curves.AddRange(part.Curves.Take(segment + 1));
                    if (curve) {
                        (double X, double Y) a = part.Points[first], b = part.Points[first + 1], c = part.Points[first + 2];
                        (double X, double Y) ab = Between(a, b, outside), bc = Between(b, c, outside);
                        rest.Points.Add(ab);
                        rest.Points.Add(Between(ab, bc, outside));
                    }
                    rest.Points.Add(cut);
                }
                return cut;

                (double X, double Y) At(double t) => curve ? OnCurve(part.Points[first], part.Points[first + 1], part.Points[first + 2], part.Points[first + 3], t)
                    : Between(part.Points[first], part.Points[first + 1], t);
            }
            return part.Points[0];

            double Away((double X, double Y) point) => Math.Sqrt((point.X - end.X) * (point.X - end.X) + (point.Y - end.Y) * (point.Y - end.Y));
            static (double X, double Y) Between((double X, double Y) from, (double X, double Y) to, double t) => (from.X + (to.X - from.X) * t, from.Y + (to.Y - from.Y) * t);
        }
    }
}
