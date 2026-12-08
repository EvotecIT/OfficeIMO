using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointAutoShape {
        private const int GeometryDrawing = OfficeXmlNamespaces.DrawingML;

        /// <summary>
        /// The shape's freeform outline as a path in its own coordinate space, or null for a preset shape. Arcs read as
        /// cubic curves; several paths read as one path scaled to the first path's size.
        /// </summary>
        /// <exception cref="NotSupportedException">The path uses guide formulas rather than plain coordinates.</exception>
        public OfficeShape? CustomGeometry {
            get {
                OfficeXmlNode custom = ShapePropertiesElement(create: false).Child(GeometryDrawing, "custGeom");
                return custom.IsNone ? null : ReadCustomGeometry(custom, Width.ToEmus(), Height.ToEmus());
            }
        }

        /// <summary>
        /// Replaces the shape's outline, preset or freeform, with <paramref name="geometry"/> scaled to the shape's bounds.
        /// The fill, outline and text are kept.
        /// </summary>
        public void SetCustomGeometry(OfficeShape geometry) {
            ArgumentNullException.ThrowIfNull(geometry);
            OfficeXmlNode properties = ShapePropertiesElement(create: true);
            OfficeXmlNode transform = properties.Child(GeometryDrawing, "xfrm");
            IReadOnlyList<OfficePathCommand> commands = PowerPointSlide.GetCustomGeometryCommands(geometry);
            if (commands.Count > PowerPointSlide.MaximumCustomGeometryCommands) {
                throw new ArgumentException($"Custom geometry supports at most {PowerPointSlide.MaximumCustomGeometryCommands} path commands.", nameof(geometry));
            }
            // DrawingML fills with the nonzero rule. The rules differ only for several contours, such as a ring whose
            // contours wind the same way and would lose its hole, or for a contour that crosses itself.
            int contours = commands.Count(command => command.Kind == OfficePathCommandKind.MoveTo);
            bool straight = commands.All(command => command.Kind is OfficePathCommandKind.MoveTo or OfficePathCommandKind.LineTo or OfficePathCommandKind.Close);
            bool crossing = straight && commands.Count(command => command.Kind == OfficePathCommandKind.LineTo) >= 2
                && !PowerPointSlide.CanEncodeEvenOddFillAsNonZero(commands);
            if (geometry.FillRule == OfficeFillRule.EvenOdd && (contours > 1 || crossing)) {
                throw new NotSupportedException(
                    "DrawingML custom geometry cannot faithfully encode the even-odd fill rule. Use a non-zero fill rule or split the geometry into separate shapes.");
            }
            OfficeXmlNode replacement = PowerPointSlide.CreateCustomGeometry(properties, geometry, commands);
            properties.RemoveChildren(GeometryDrawing, "prstGeom");
            properties.RemoveChildren(GeometryDrawing, "custGeom");
            if (transform.Exists) properties.InsertBefore(replacement, transform.NextNode());
            else properties.InsertBefore(replacement, properties.FirstChild);
            OwnerPartRef.MarkEdited();
        }

        /// <summary>
        /// The preset shape's adjustment values by name (such as <c>adj</c> for a rounded rectangle's corner), as stored:
        /// usually 1/100,000 of the shape's shorter side or 1/60,000 of a degree. Shapes with no overrides return an empty
        /// list, meaning PowerPoint's defaults apply.
        /// </summary>
        public IReadOnlyDictionary<string, long> AdjustmentValues {
            get {
                var values = new Dictionary<string, long>(StringComparer.Ordinal);
                OfficeXmlNode list = AdjustmentList(create: false);
                foreach (OfficeXmlNode guide in list.Children(GeometryDrawing, "gd")) {
                    if (guide.Attribute("name") is { Length: > 0 } name && TryParseGuideValue(guide.Attribute("fmla"), out long value)) values[name] = value;
                }
                return values;
            }
        }

        /// <summary>Sets one adjustment value of a preset shape, or removes it when <paramref name="value"/> is null.</summary>
        /// <exception cref="InvalidOperationException">The shape isn't a preset shape.</exception>
        public void SetAdjustmentValue(string name, long? value) {
            if (string.IsNullOrWhiteSpace(name) || name.Any(char.IsWhiteSpace)) throw new ArgumentException("An adjustment name such as 'adj' is required.", nameof(name));
            OfficeXmlNode list = AdjustmentList(create: true);
            OfficeXmlNode guide = default;
            foreach (OfficeXmlNode candidate in list.Children(GeometryDrawing, "gd")) {
                if (candidate.Attribute("name") != name) continue;
                guide = candidate;
                break;
            }
            if (value is not long number) {
                if (guide.Exists) guide.Remove();
            } else {
                if (guide.IsNone) {
                    guide = list.Append(list.CreateElement(GeometryDrawing, "gd"));
                    guide.SetAttribute("name", name);
                }
                guide.SetAttribute("fmla", "val " + number.ToString(CultureInfo.InvariantCulture));
            }
            OwnerPartRef.MarkEdited();
        }

        private OfficeXmlNode AdjustmentList(bool create) {
            OfficeXmlNode preset = ShapePropertiesElement(create: false).Child(GeometryDrawing, "prstGeom");
            if (preset.IsNone) {
                return create ? throw new InvalidOperationException("Adjustment values belong to preset shapes; this shape has no preset geometry.") : default;
            }
            OfficeXmlNode list = preset.Child(GeometryDrawing, "avLst");
            if (list.IsNone && create) list = preset.Append(preset.CreateElement(GeometryDrawing, "avLst"));
            return list;
        }

        private static bool TryParseGuideValue(string? formula, out long value) {
            value = 0;
            string text = formula?.Trim() ?? string.Empty;
            return text.StartsWith("val ", StringComparison.Ordinal)
                && long.TryParse(text.Substring(4).Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        private static OfficeShape ReadCustomGeometry(OfficeXmlNode custom, long shapeWidth, long shapeHeight) {
            var commands = new List<OfficePathCommand>();
            double width = 0, height = 0;
            foreach (OfficeXmlNode path in custom.Child(GeometryDrawing, "pathLst").Children(GeometryDrawing, "path")) {
                double pathWidth = path.Int64Attribute("w") is long w and > 0 ? w : Math.Max(1L, shapeWidth);
                double pathHeight = path.Int64Attribute("h") is long h and > 0 ? h : Math.Max(1L, shapeHeight);
                if (width == 0) {
                    width = pathWidth;
                    height = pathHeight;
                }
                double scaleX = width / pathWidth, scaleY = height / pathHeight;
                OfficePoint current = default, start = default;
                OfficePoint Point(OfficeXmlNode point) => new(Coordinate(point.Attribute("x")) * scaleX, Coordinate(point.Attribute("y")) * scaleY);
                foreach (OfficeXmlNode command in path.Children()) {
                    if (command.NamespaceId != GeometryDrawing) continue;
                    List<OfficeXmlNode> points = command.Children(GeometryDrawing, "pt").ToList();
                    switch (command.LocalName) {
                        case "moveTo":
                            current = start = Point(points[0]);
                            commands.Add(OfficePathCommand.MoveTo(current));
                            break;
                        case "lnTo":
                            current = Point(points[0]);
                            commands.Add(OfficePathCommand.LineTo(current));
                            break;
                        case "quadBezTo":
                            current = Point(points[1]);
                            commands.Add(OfficePathCommand.QuadraticBezierTo(Point(points[0]), current));
                            break;
                        case "cubicBezTo":
                            current = Point(points[2]);
                            commands.Add(OfficePathCommand.CubicBezierTo(Point(points[0]), Point(points[1]), current));
                            break;
                        case "arcTo":
                            current = AppendArc(commands, current, Coordinate(command.Attribute("wR")) * scaleX, Coordinate(command.Attribute("hR")) * scaleY,
                                Coordinate(command.Attribute("stAng")) / 60000D, Coordinate(command.Attribute("swAng")) / 60000D);
                            break;
                        case "close":
                            commands.Add(OfficePathCommand.Close());
                            current = start;
                            break;
                    }
                }
            }
            if (commands.Count == 0) throw new NotSupportedException("The custom geometry has no path commands.");
            // DrawingML fills every path with the nonzero winding rule.
            OfficeShape shape = OfficeShape.Path(width, height, commands);
            shape.FillRule = OfficeFillRule.NonZero;
            return shape;
        }

        private static double Coordinate(string? value) =>
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
                ? number
                : throw new NotSupportedException("The custom geometry uses the guide '" + value + "'; only plain coordinates can be read.");

        // A DrawingML arc starts at the current point, on an ellipse with radii wR and hR, at the start angle, and
        // sweeps by the sweep angle (degrees, clockwise with y down). Both angles are the direction from the centre, so
        // they become the ellipse's parametric angles first. It's written as cubic segments of at most 90°.
        private static OfficePoint AppendArc(List<OfficePathCommand> commands, OfficePoint current, double radiusX, double radiusY,
            double startDegrees, double sweepDegrees) {
            double visualStart = startDegrees * Math.PI / 180D, visualSweep = sweepDegrees * Math.PI / 180D;
            double start = Parametric(visualStart), sweep = 0D;
            if (visualSweep != 0D) {
                const double turn = 2D * Math.PI;
                sweep = Parametric(visualStart + visualSweep) - start;
                if (visualSweep > 0D) {
                    while (sweep <= 0D) sweep += turn;
                    while (sweep > turn) sweep -= turn;
                } else {
                    while (sweep >= 0D) sweep -= turn;
                    while (sweep < -turn) sweep += turn;
                }
                double fullTurns = Math.Floor(Math.Abs(visualSweep) / turn);
                if (fullTurns > 0D && Math.Abs(Math.Abs(sweep) - turn) < 1e-9) fullTurns--;
                sweep += Math.Sign(visualSweep) * fullTurns * turn;
            }
            double centerX = current.X - radiusX * Math.Cos(start), centerY = current.Y - radiusY * Math.Sin(start);
            int segments = Math.Max(1, (int)Math.Ceiling(Math.Abs(sweep) / (Math.PI / 2D)));
            double step = sweep / segments, k = 4D / 3D * Math.Tan(step / 4D);
            double angle = start;
            for (int index = 0; index < segments; index++) {
                double next = angle + step;
                var p1 = new OfficePoint(centerX + radiusX * (Math.Cos(angle) - k * Math.Sin(angle)), centerY + radiusY * (Math.Sin(angle) + k * Math.Cos(angle)));
                var p2 = new OfficePoint(centerX + radiusX * (Math.Cos(next) + k * Math.Sin(next)), centerY + radiusY * (Math.Sin(next) - k * Math.Cos(next)));
                current = new OfficePoint(centerX + radiusX * Math.Cos(next), centerY + radiusY * Math.Sin(next));
                commands.Add(OfficePathCommand.CubicBezierTo(p1, p2, current));
                angle = next;
            }
            return current;

            double Parametric(double angle) => Math.Atan2(radiusX * Math.Sin(angle), radiusY * Math.Cos(angle));
        }
    }
}
