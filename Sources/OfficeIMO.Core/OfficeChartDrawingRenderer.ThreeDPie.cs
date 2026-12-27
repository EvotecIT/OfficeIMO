namespace OfficeIMO.Drawing;

public static partial class OfficeChartDrawingRenderer {
    // The height of a pie as a share of its diameter, and the light on it, measured in PowerPoint's own output.
    private const double PieThickness = 0.12D;
    private static readonly OfficeChartSpacePoint PieLight = new(-0.43D, 0.383D, -0.413D);
    private const double PieArcStep = Math.PI / 60D;

    /// <summary>How a pie is seen: the share of its width that is left of its depth, negative from below, and the height of its rim.</summary>
    private readonly record struct PieTilt(double Flatten, double Rim) {
        internal static PieTilt None => new(1D, 0D);
    }

    /// <summary>A pie with a height that is seen from above, in an area as large as a view allows.</summary>
    private sealed class ThreeDPie {
        private readonly OfficeDrawing _drawing;
        private readonly OfficeChartCamera _camera;
        private readonly double _thickness, _sin, _cos;

        internal ThreeDPie(OfficeDrawing drawing, OfficeChartThreeD view, double centerX, double centerY, double width, double height, double explosion) {
            _drawing = drawing;
            _thickness = PieThickness * (view.HeightPercent ?? 100D) / 100D;
            _sin = Math.Sin(view.Elevation * Math.PI / 180D);
            _cos = Math.Cos(view.Elevation * Math.PI / 180D);
            double reach = 1D + explosion;
            var outline = new List<OfficeChartSpacePoint>();
            for (int step = 0; step < 72; step++) {
                outline.Add(At(Math.PI * step / 36D, reach, 0D, 0D, 0D));
                outline.Add(At(Math.PI * step / 36D, reach, 0D, 0D, _thickness));
            }
            // The first slice turns with the angle of the pie, not with the view.
            _camera = new OfficeChartCamera(view with { Rotation = 0D, RightAngles = false }, outline, new OfficeChartSpacePoint(0D, _thickness / 2D, 0D),
                centerX - width / 2D, centerY - height / 2D, width, height);
            double level = view.Elevation >= 0D ? _thickness : 0D;
            OfficePoint[] rim = Enumerable.Range(0, 72).Select(step => _camera.Project(At(Math.PI * step / 36D, 1D, 0D, 0D, level))).ToArray();
            double left = rim.Min(point => point.X), right = rim.Max(point => point.X), top = rim.Min(point => point.Y), bottom = rim.Max(point => point.Y);
            Center = new OfficePoint((left + right) / 2D, (top + bottom) / 2D);
            Radius = (right - left) / 2D;
            Tilt = new PieTilt((view.Elevation >= 0D ? 1D : -1D) * Math.Max(0.05D, (bottom - top) / Math.Max(1E-9D, right - left)),
                Math.Abs(_camera.Project(At(Math.PI / 2D, 1D, 0D, 0D, 0D)).Y - _camera.Project(At(Math.PI / 2D, 1D, 0D, 0D, _thickness)).Y));
        }

        internal OfficePoint Center { get; }
        internal double Radius { get; }
        internal PieTilt Tilt { get; }

        internal void AddSlice(double start, double sweep, double offsetX, double offsetY, OfficeColor color, OfficeChartPointStyle? style) {
            OfficeColor fill = style?.FillColor ?? color;
            bool filled = style?.NoFill != true;
            (OfficeColor? line, double lineWidth) = GetThreeDOutline(style);
            bool whole = sweep >= Math.PI * 2D - 1E-9D;
            int steps = Math.Max(1, (int)Math.Ceiling(sweep / PieArcStep));
            double[] angles = Enumerable.Range(0, steps + 1).Select(step => start + sweep * step / steps).ToArray();
            if (!whole) {
                foreach (double angle in new[] { start, start + sweep }) {
                    // The sides of a slice look away from it.
                    double side = angle == start ? angle - Math.PI / 2D : angle + Math.PI / 2D;
                    OfficeChartSpacePoint[] cut = { At(angle, 0D, offsetX, offsetY, 0D), At(angle, 1D, offsetX, offsetY, 0D),
                        At(angle, 1D, offsetX, offsetY, _thickness), At(angle, 0D, offsetX, offsetY, _thickness) };
                    if (_camera.Faces(cut[0], new OfficeChartSpacePoint(Math.Cos(side), 0D, -Math.Sin(side)))) Paint(cut, Shade(fill, AmbientLight));
                }
            }
            AddRim();
            bool above = _camera.Faces(At(0D, 0D, 0D, 0D, _thickness), new OfficeChartSpacePoint(0D, 1D, 0D));
            // A pie that is seen straight from its side shows neither of its faces.
            if (!above && _sin >= 0D) return;
            double level = above ? _thickness : 0D;
            OfficePoint[] top = angles.Select(angle => _camera.Project(At(angle, 1D, offsetX, offsetY, level)))
                .Concat(whole ? Array.Empty<OfficePoint>() : new[] { _camera.Project(At(0D, 0D, offsetX, offsetY, level)) }).ToArray();
            double light = above ? AmbientLight + PieLight.Y * _cos - PieLight.Z * _sin + 0.2D * _sin * _cos : AmbientLight;
            if (style != null && (style.Hatch != null || style.FillGradient != null)) AddStyledPointPolygon(_drawing, top, color, style, null, 0.75D);
            else if (filled || line.HasValue) AddPolygonShape(_drawing, top, filled ? Shade(fill, light) : null, line, lineWidth, strokeLineJoin: OfficeStrokeLineJoin.Round);

            void AddRim() {
                var run = new List<double>();
                for (int step = 0; step <= steps; step++) {
                    bool seen = _camera.Faces(At(angles[step], 1D, offsetX, offsetY, _thickness / 2D), new OfficeChartSpacePoint(Math.Cos(angles[step]), 0D, -Math.Sin(angles[step])));
                    if (seen) run.Add(angles[step]);
                    if (seen && step < steps) continue;
                    if (run.Count > 1) AddRimPart(run);
                    run.Clear();
                }
            }

            void AddRimPart(List<double> part) {
                OfficePoint[] outline = part.Select(angle => _camera.Project(At(angle, 1D, offsetX, offsetY, _thickness)))
                    .Concat(part.AsEnumerable().Reverse().Select(angle => _camera.Project(At(angle, 1D, offsetX, offsetY, 0D)))).ToArray();
                double left = outline.Min(point => point.X), width = outline.Max(point => point.X) - left;
                if (filled && width > 0D) {
                    var stops = new SortedDictionary<double, OfficeColor>();
                    foreach (double angle in part) {
                        // The normal of the rim as the viewer sees it, with the light fixed to the page.
                        double facing = Math.Sin(angle), shade = AmbientLight + Math.Max(0D, Math.Cos(angle) * PieLight.X - facing * (PieLight.Z * _cos + PieLight.Y * _sin));
                        stops[Math.Round(Math.Max(0D, Math.Min(1D, (_camera.Project(At(angle, 1D, offsetX, offsetY, _thickness)).X - left) / width)), 4)] = Shade(fill, shade);
                    }
                    AddThreeDGradient(_drawing, outline, stops, vertical: false, fill);
                }
                if (line.HasValue) AddPolygonShape(_drawing, outline, null, line, lineWidth, strokeLineJoin: OfficeStrokeLineJoin.Round);
            }

            void Paint(OfficeChartSpacePoint[] points, OfficeColor paint) {
                if (filled || line.HasValue) AddPolygonShape(_drawing, points.Select(_camera.Project).ToArray(), filled ? paint : null, line, lineWidth, strokeLineJoin: OfficeStrokeLineJoin.Round);
            }
        }

        // Angles run clockwise from the right as they do on the page, where the far side of the pie is at the top.
        private static OfficeChartSpacePoint At(double angle, double radius, double offsetX, double offsetY, double level) =>
            new((Math.Cos(angle) * radius + offsetX) / 2D, level, -(Math.Sin(angle) * radius + offsetY) / 2D);

        private static OfficeColor Shade(OfficeColor color, double light) {
            return OfficeColor.FromRgba(Scale(color.R), Scale(color.G), Scale(color.B), color.A);

            byte Scale(byte channel) => (byte)Math.Max(0D, Math.Min(255D, Math.Round(channel * light)));
        }
    }
}
