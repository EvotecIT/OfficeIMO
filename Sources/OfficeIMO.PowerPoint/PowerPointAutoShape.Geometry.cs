using System.Globalization;
using OfficeIMO.Core.Internal.OpenXml;
using OfficeIMO.Drawing;
using OfficeIMO.PowerPoint.OpenXml;

namespace OfficeIMO.PowerPoint {
    public sealed partial class PowerPointAutoShape {
        private const int GeometryDrawing = OfficeXmlNamespaces.DrawingML;

        /// <summary>
        /// The shape's freeform outline as a path in its own coordinate space, or null for a preset shape. Arcs read as
        /// cubic curves.
        /// </summary>
        /// <exception cref="NotSupportedException">The outline uses guide formulas rather than plain coordinates, has
        /// several paths (each filled on its own), or a path that is unfilled, shaded or has no outline; one path
        /// can't hold those, so writing it back would change the shape.</exception>
        [PowerForge.Fluent.NoFluent]
        public OfficeShape? CustomGeometry {
            get {
                OfficeXmlNode custom = ShapePropertiesElement(create: false).Child(GeometryDrawing, "custGeom");
                return custom.IsNone ? null : ReadCustomGeometry(custom, Width.ToEmus(), Height.ToEmus());
            }
        }

        /// <summary>
        /// Replaces the shape's outline, preset or freeform, with <paramref name="geometry"/> scaled to the shape's bounds.
        /// The fill, outline and text are kept, and so are a freeform's connection sites and text area.
        /// </summary>
        [PowerForge.Fluent.FluentMutator]
        internal void SetCustomGeometry(OfficeShape geometry) {
            ArgumentNullException.ThrowIfNull(geometry);
            OfficeXmlNode properties = ShapePropertiesElement(create: true);
            OfficeXmlNode transform = properties.Child(GeometryDrawing, "xfrm");
            IReadOnlyList<OfficePathCommand> commands = PowerPointSlide.GetCustomGeometryCommands(geometry);
            if (commands.Count > PowerPointSlide.MaximumCustomGeometryCommands) {
                throw new ArgumentException($"Custom geometry supports at most {PowerPointSlide.MaximumCustomGeometryCommands} path commands.", nameof(geometry));
            }
            // DrawingML fills with the nonzero rule. The rules agree only for a single contour that doesn't cross itself,
            // curved or straight, or for a line that encloses nothing; several contours, such as a ring whose contours
            // wind the same way, would fill differently.
            if (geometry.FillRule == OfficeFillRule.EvenOdd && !PowerPointSlide.CanEncodeEvenOddFillAsNonZero(commands)
                && !EnclosesNothing(commands)) {
                throw new NotSupportedException(
                    "DrawingML custom geometry cannot faithfully encode the even-odd fill rule. Use a non-zero fill rule or split the geometry into separate shapes.");
            }
            OfficeXmlNode replacement = PowerPointSlide.CreateCustomGeometry(properties, geometry, commands);
            // A freeform's connection sites, with the adjustments and guides they're placed by, and its text area stay:
            // they're in the shape's own coordinates, so connectors glued to the shape keep their sites.
            OfficeXmlNode previous = properties.Child(GeometryDrawing, "custGeom");
            OfficeXmlNode paths = replacement.Child(GeometryDrawing, "pathLst");
            foreach (string kept in new[] { "avLst", "gdLst", "cxnLst", "rect" }) {
                OfficeXmlNode source = previous.Child(GeometryDrawing, kept);
                if (source.IsNone) continue;
                replacement.RemoveChildren(GeometryDrawing, kept);
                // The text area comes after the other parts.
                replacement.InsertBefore(source.Clone(preserveMarkup: true), kept == "rect" ? paths : replacement.Child(GeometryDrawing, "rect"));
            }
            properties.RemoveChildren(GeometryDrawing, "prstGeom");
            properties.RemoveChildren(GeometryDrawing, "custGeom");
            if (transform.Exists) properties.InsertBefore(replacement, transform.NextNode());
            else properties.InsertBefore(replacement, properties.FirstChild);
            OwnerPartRef.MarkEdited();
        }

        /// <summary>Edits the shape's freeform outline and writes the result back.</summary>
        /// <exception cref="InvalidOperationException">The shape has a preset outline rather than a freeform one.</exception>
        [PowerForge.Fluent.FluentMutator]
        internal void SetCustomGeometry(Action<OfficeShape> configure) {
            ArgumentNullException.ThrowIfNull(configure);
            OfficeShape geometry = CustomGeometry
                ?? throw new InvalidOperationException("The shape has a preset outline; set a freeform one with SetCustomGeometry first.");
            configure(geometry);
            SetCustomGeometry(geometry);
        }

        /// <summary>
        /// The preset shape's adjustment values by name (such as <c>adj</c> for a rounded rectangle's corner), as stored:
        /// usually 1/100,000 of the shape's shorter side or 1/60,000 of a degree. Shapes with no overrides return an empty
        /// list, meaning PowerPoint's defaults apply.
        /// </summary>
        public IReadOnlyDictionary<string, long> AdjustmentValues {
            get => OfficeDrawingGeometryReader.ReadAdjustmentValues(AdjustmentList(create: false));
        }

        /// <summary>
        /// Sets one adjustment value of a preset shape, or puts it back to its default when <paramref name="value"/> is null. The other
        /// adjustments of the shape are stored with it, and none is when all have their defaults again.
        /// </summary>
        /// <exception cref="InvalidOperationException">The shape isn't a preset shape.</exception>
        /// <exception cref="ArgumentException">The shape has no adjustment of this name. PowerPoint does not open a file with such a value.</exception>
        public void SetAdjustmentValue(string name, long? value) {
            if (string.IsNullOrWhiteSpace(name) || name.Any(char.IsWhiteSpace)) throw new ArgumentException("An adjustment name such as 'adj' is required.", nameof(name));
            OfficeXmlNode list = AdjustmentList(create: true);
            IReadOnlyDictionary<string, long> defaults = OfficeShapePresets.GetDefaultAdjustments(list.Parent.Attribute("prst"));
            if (value.HasValue && !defaults.ContainsKey(name)) {
                throw new ArgumentException(defaults.Count == 0 ? $"The shape has no adjustments, so '{name}' can't be set."
                    : $"The shape has no adjustment '{name}'. It has: {string.Join(", ", defaults.Keys)}.", nameof(name));
            }
            var guides = new List<(string Name, string Formula)>();
            foreach (OfficeXmlNode guide in list.Children(GeometryDrawing, "gd")) {
                if (guide.Attribute("name") is { } existing && existing != name) guides.Add((existing, guide.Attribute("fmla") ?? string.Empty));
            }
            if (value is long number) guides.Add((name, Formula(number)));
            // Office expects a list with one adjustment to have all of them, so the others get the values they have without a list.
            if (value == null && guides.All(guide => defaults.TryGetValue(guide.Name, out long usual) && guide.Formula == Formula(usual))) guides.Clear();
            if (guides.Count != 0) {
                guides = defaults.Select(item => guides.FirstOrDefault(guide => guide.Name == item.Key) is { Name: not null } own ? own : (item.Key, Formula(item.Value)))
                    .Concat(guides.Where(guide => !defaults.ContainsKey(guide.Name))).ToList();
            }
            list.RemoveChildren(GeometryDrawing, "gd");
            foreach ((string guideName, string formula) in guides) {
                OfficeXmlNode guide = list.Append(list.CreateElement(GeometryDrawing, "gd"));
                guide.SetAttribute("name", guideName);
                guide.SetAttribute("fmla", formula);
            }
            OwnerPartRef.MarkEdited();

            static string Formula(long number) => "val " + number.ToString(CultureInfo.InvariantCulture);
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

        private static OfficeShape ReadCustomGeometry(OfficeXmlNode custom, long shapeWidth, long shapeHeight) {
            var commands = new List<OfficePathCommand>();
            double width = 0, height = 0;
            List<OfficeXmlNode> paths = custom.Child(GeometryDrawing, "pathLst").Children(GeometryDrawing, "path").ToList();
            if (paths.Count > 1) throw new NotSupportedException("The custom geometry has several paths, which DrawingML fills separately; one path can't hold them.");
            foreach (OfficeXmlNode path in paths) {
                if ((path.Attribute("fill") is { } fill && fill != "norm") || path.Attribute("stroke") is "0" or "false") {
                    throw new NotSupportedException("The custom geometry path is unfilled, shaded or has no outline, which one plain path can't hold.");
                }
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

        private static bool EnclosesNothing(IReadOnlyList<OfficePathCommand> commands) =>
            PowerPointSlide.ContourCount(commands) == 1
            && PowerPointSlide.FlattenContour(commands).Select(point => (point.X, point.Y)).Distinct().Count() < 3;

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
