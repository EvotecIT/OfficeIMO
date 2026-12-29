using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumGradientReferenceDepth = 16;
    private const int MaximumGradientStops = 256;

    private static bool TryPaint(string value, SvgPaintServerRegistry paintServers, OfficeColor currentColor, out SvgResolvedPaint paint) {
        paint = default;
        if (value.Equals("none", StringComparison.OrdinalIgnoreCase)) return true;
        if (value.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) {
            paint = new SvgResolvedPaint(currentColor);
            return true;
        }
        if (value.StartsWith("url(", StringComparison.OrdinalIgnoreCase)) {
            if (paintServers.TryResolve(value, out paint)) return true;
            // A colour after the reference replaces a paint server that does not exist.
            int close = value.IndexOf(')');
            string fallback = close < 0 ? string.Empty : value.Substring(close + 1).Trim();
            if (fallback.Length == 0 || fallback.StartsWith("url(", StringComparison.OrdinalIgnoreCase)) return false;
            return paintServers.TryResolve(value.Substring(0, close + 1), out paint) || TryPaint(fallback, paintServers, currentColor, out paint);
        }
        if (!OfficeColor.TryParse(value, OfficeColorSyntax.Css, out OfficeColor color)) return false;
        paint = new SvgResolvedPaint(color);
        return true;
    }

    private static string? FindSvgAttribute(IReadOnlyList<XElement> chain, string name) {
        foreach (XElement element in chain) {
            if (element.Attribute(name)?.Value is string value) return value;
        }
        return null;
    }

    private readonly partial struct SvgResolvedPaint {
        internal OfficeColor? Color { get; }
        internal OfficeLinearGradient? LinearGradient { get; }
        internal OfficeRadialGradient? RadialGradient { get; }
        internal SvgGradientDefinition? DeferredGradient { get; }
        internal XElement? Pattern { get; }
        /// <summary>The element that places the pattern, when it is not the painted shape.</summary>
        internal SvgPaintAnchor? PatternAnchor { get; }

        internal SvgResolvedPaint(OfficeColor color) : this(color, null, null, null, null, null) { }

        internal SvgResolvedPaint(OfficeLinearGradient gradient) : this(null, gradient, null, null, null, null) { }

        internal SvgResolvedPaint(OfficeRadialGradient gradient) : this(null, null, gradient, null, null, null) { }

        internal SvgResolvedPaint(SvgGradientDefinition gradient) : this(null, null, null, gradient, null, null) { }

        internal SvgResolvedPaint(XElement pattern) : this(null, null, null, null, pattern, null) { }
    }

    private sealed class SvgPaintServerRegistry {
        private readonly SvgDefinitionRegistry _definitions;
        private readonly bool _useFirstRadialIntersection;
        private readonly Dictionary<string, SvgGradientDefinition> _resolved = new(StringComparer.Ordinal);
        private readonly Dictionary<XElement, List<XElement>> _chains = new();
        // Many gradients can take their stops and transform from one element, which is read once.
        private readonly Dictionary<XElement, OfficeTransform?> _transforms = new();
        private readonly Dictionary<XElement, IReadOnlyList<OfficeGradientStop>?>? _stops;

        internal SvgPaintServerRegistry(SvgDefinitionRegistry definitions, string defaultFontFamily = "Arial", bool useFirstRadialIntersection = false, bool stopsCanChange = false) {
            _stops = stopsCanChange ? null : new();
            _definitions = definitions;
            DefaultFontFamily = defaultFontFamily;
            _useFirstRadialIntersection = useFirstRadialIntersection;
        }

        internal string DefaultFontFamily { get; }

        /// <summary>The font size of the outermost element and the diagonal of its view box, for lengths inside definitions.</summary>
        internal double RootFontSize { get; set; } = 16D;
        /// <summary>What <c>rem</c> means on the outermost element itself.</summary>
        internal double InitialFontSize { get; set; } = 16D;
        internal double ViewDiagonal { get; set; }

        /// <summary>Whether a paint names an element of this document that is not there or is no paint server.</summary>
        internal bool IsMissing(string value) =>
            TryReadLocalReference(value, requireUrl: true, out string id) && !_definitions.IsAmbiguous(id) &&
            (!_definitions.TryGetUnique(id, out XElement? element) || element!.Name.LocalName is not ("linearGradient" or "radialGradient" or "pattern"));

        internal bool TryResolve(string value, out SvgResolvedPaint paint) {
            paint = default;
            if (!TryReadLocalReference(value, requireUrl: true, out string id)
                || !_definitions.TryGetUnique(id, out XElement? element)
                || (!element!.Name.LocalName.Equals("linearGradient", StringComparison.OrdinalIgnoreCase)
                    && !element.Name.LocalName.Equals("radialGradient", StringComparison.OrdinalIgnoreCase)
                    && !element.Name.LocalName.Equals("pattern", StringComparison.OrdinalIgnoreCase))) return false;

            if (element.Name.LocalName.Equals("pattern", StringComparison.OrdinalIgnoreCase)) {
                paint = new SvgResolvedPaint(element);
                return true;
            }

            if (!_resolved.TryGetValue(id, out SvgGradientDefinition? definition)) {
                definition = ResolveDefinition(element);
                _resolved[id] = definition;
            }
            if (!definition.Complete) return false;
            // A gradient without stops paints nothing.
            if (definition.Stops.Count == 0) return true;
            if (definition.Solid.HasValue) {
                paint = new SvgResolvedPaint(definition.Solid.Value);
                return true;
            }
            try {
                if (definition!.UserSpaceOnUse || definition.GradientTransform != OfficeTransform.Identity || definition.SpreadMode != OfficeGradientSpreadMode.Pad || definition.UseFirstRadialIntersection) {
                    paint = new SvgResolvedPaint(definition);
                } else if (definition.Kind == SvgGradientKind.Linear) {
                    paint = new SvgResolvedPaint(OfficeLinearGradient.CreateImported(
                        definition.X1.Value,
                        definition.Y1.Value,
                        definition.X2.Value,
                        definition.Y2.Value,
                        definition.Stops).WithColorInterpolation(definition.ColorInterpolation).WithSeparateAlphaInterpolation());
                } else {
                    paint = new SvgResolvedPaint(new OfficeRadialGradient(
                        definition.X1.Value,
                        definition.Y1.Value,
                        definition.Radius1.Value,
                        definition.X2.Value,
                        definition.Y2.Value,
                        definition.Radius2.Value,
                        definition.Stops).WithColorInterpolation(definition.ColorInterpolation).WithSeparateAlphaInterpolation());
                }
                return true;
            } catch (ArgumentException) {
                return false;
            }
        }

        /// <summary>The paint server and those it refers to for missing attributes. A broken or circular reference ends the chain.</summary>
        internal IReadOnlyList<XElement> GetReferenceChain(XElement server) {
            if (_chains.TryGetValue(server, out List<XElement>? chain)) return chain;
            chain = new List<XElement> { server };
            bool pattern = server.Name.LocalName.Equals("pattern", StringComparison.OrdinalIgnoreCase);
            for (XElement current = server; chain.Count < MaximumGradientReferenceDepth;) {
                XAttribute? href = current.Attribute("href")
                    ?? current.Attributes().FirstOrDefault(attribute => attribute.Name.LocalName.Equals("href", StringComparison.Ordinal));
                if (href == null || !TryReadLocalReference(href.Value, requireUrl: false, out string id)
                    || !_definitions.TryGetUnique(id, out XElement? next) || chain.Contains(next!)
                    || !(pattern ? next!.Name.LocalName.Equals("pattern", StringComparison.OrdinalIgnoreCase) : IsGradient(next!))) break;
                chain.Add(next!);
                current = next!;
            }
            _chains.Add(server, chain);
            return chain;
        }

        /// <summary>The first readable transform of the chain.</summary>
        internal OfficeTransform ResolveServerTransform(IReadOnlyList<XElement> chain, string name) {
            foreach (XElement server in chain) {
                if (!_transforms.TryGetValue(server, out OfficeTransform? transform)) {
                    string? text = server.Attribute(name)?.Value;
                    transform = !string.IsNullOrWhiteSpace(text) && OfficeSvgTransformParser.TryParse(text, out OfficeTransform parsed) ? parsed : null;
                    _transforms.Add(server, transform);
                }
                if (transform.HasValue) return transform.Value;
            }
            return OfficeTransform.Identity;
        }

        private static bool IsGradient(XElement element) =>
            element.Name.LocalName.Equals("linearGradient", StringComparison.OrdinalIgnoreCase)
            || element.Name.LocalName.Equals("radialGradient", StringComparison.OrdinalIgnoreCase);

        private SvgGradientDefinition ResolveDefinition(XElement element) {
            IReadOnlyList<XElement> chain = GetReferenceChain(element);
            // Browsers use the default for an attribute they cannot read.
            string? units = FindSvgAttribute(chain, "gradientUnits")?.Trim();
            bool userSpaceOnUse = units != null && units.Equals("userSpaceOnUse", StringComparison.OrdinalIgnoreCase);
            OfficeTransform transform = ResolveServerTransform(chain, "gradientTransform");
            string? spread = FindSvgAttribute(chain, "spreadMethod")?.Trim();
            OfficeGradientSpreadMode spreadMode = spread == null ? OfficeGradientSpreadMode.Pad
                : spread.Equals("repeat", StringComparison.OrdinalIgnoreCase) ? OfficeGradientSpreadMode.Repeat
                : spread.Equals("reflect", StringComparison.OrdinalIgnoreCase) ? OfficeGradientSpreadMode.Reflect
                : OfficeGradientSpreadMode.Pad;
            XElement? stopOwner = chain.FirstOrDefault(server => server.Elements().Any(child => child.Name.LocalName.Equals("stop", StringComparison.OrdinalIgnoreCase)));
            IReadOnlyList<OfficeGradientStop> stops = Array.Empty<OfficeGradientStop>();
            bool complete = stopOwner == null || TryGetStops(stopOwner, out stops);

            // The two kinds of gradient share everything but their geometry.
            XElement[] geometry = chain.Where(server => server.Name.LocalName.Equals(element.Name.LocalName, StringComparison.OrdinalIgnoreCase)).ToArray();
            SvgGradientCoordinate Coordinate(string name, SvgGradientCoordinate fallback, bool allowNegative = true) =>
                TryCoordinate(FindSvgAttribute(geometry, name), out SvgGradientCoordinate value) && (allowNegative || value.Value >= 0D) ? value : fallback;
            SvgGradientDefinition definition;
            bool degenerate;
            if (element.Name.LocalName.Equals("linearGradient", StringComparison.OrdinalIgnoreCase)) {
                SvgGradientCoordinate x1 = Coordinate("x1", SvgGradientCoordinate.CreateDefault(0D)), y1 = Coordinate("y1", SvgGradientCoordinate.CreateDefault(0D));
                SvgGradientCoordinate x2 = Coordinate("x2", SvgGradientCoordinate.CreateDefault(1D)), y2 = Coordinate("y2", SvgGradientCoordinate.CreateDefault(0D));
                degenerate = IsSameCoordinate(x1, x2) && IsSameCoordinate(y1, y2);
                definition = SvgGradientDefinition.Linear(x1, y1, x2, y2, stops, userSpaceOnUse, transform, spreadMode);
            } else {
                SvgGradientCoordinate centerX = Coordinate("cx", SvgGradientCoordinate.CreateDefault(0.5D)), centerY = Coordinate("cy", SvgGradientCoordinate.CreateDefault(0.5D));
                SvgGradientCoordinate radius = Coordinate("r", SvgGradientCoordinate.CreateDefault(0.5D), allowNegative: false);
                SvgGradientCoordinate focalX = Coordinate("fx", centerX), focalY = Coordinate("fy", centerY);
                SvgGradientCoordinate focalRadius = Coordinate("fr", SvgGradientCoordinate.CreateDefault(0D), allowNegative: false);
                degenerate = radius.Value == 0D || IsSameCoordinate(focalX, centerX) && IsSameCoordinate(focalY, centerY) && IsSameCoordinate(focalRadius, radius);
                // A gradient that shrinks to a point is written with a tiny radius. The point itself samples more precisely.
                if (radius.Value > 0D && radius.Value < 0.000001D && focalRadius.Value > radius.Value) radius = SvgGradientCoordinate.CreateDefault(0D);
                definition = SvgGradientDefinition.Radial(focalX, focalY, focalRadius, centerX, centerY, radius, stops, userSpaceOnUse, transform, spreadMode);
                definition.UseFirstRadialIntersection = _useFirstRadialIntersection;
            }
            definition.ColorInterpolation = ResolveGradientColorInterpolation(element);
            definition.Complete = complete;
            // A gradient without a length or radius is painted in its last colour.
            if (degenerate && stops.Count > 0) definition.Solid = stops[stops.Count - 1].Color;
            return definition;
        }

        /// <summary>Zero is the same place in every unit.</summary>
        private static bool IsSameCoordinate(SvgGradientCoordinate first, SvgGradientCoordinate second) =>
            first.Equals(second) || first.Value == 0D && second.Value == 0D;

        private static OfficeGradientColorInterpolation ResolveGradientColorInterpolation(XElement element) {
            // This CSS property inherits through ancestors, not through gradient href.
            foreach (var ancestor in element.AncestorsAndSelf()) {
                string? value = ReadPresentationProperty(ancestor, "color-interpolation")?.Trim().ToLowerInvariant();
                if (string.IsNullOrEmpty(value) || value == "inherit" || value == "unset") continue;
                if (value == "linearrgb") return OfficeGradientColorInterpolation.LinearRgb;
                if (value == "srgb" || value == "auto" || value == "initial") return OfficeGradientColorInterpolation.Srgb;
            }
            return OfficeGradientColorInterpolation.Srgb;
        }

        private bool TryGetStops(XElement gradient, out IReadOnlyList<OfficeGradientStop> stops) {
            if (_stops == null) return TryReadStops(gradient, out stops);
            if (!_stops.TryGetValue(gradient, out IReadOnlyList<OfficeGradientStop>? known)) {
                known = TryReadStops(gradient, out IReadOnlyList<OfficeGradientStop> read) ? read : null;
                _stops.Add(gradient, known);
            }
            stops = known ?? Array.Empty<OfficeGradientStop>();
            return known != null;
        }

        private static bool TryReadStops(XElement gradient, out IReadOnlyList<OfficeGradientStop> stops) {
            stops = Array.Empty<OfficeGradientStop>();
            XElement[] elements = gradient.Elements()
                .Where(element => element.Name.Namespace == gradient.Name.Namespace &&
                    element.Name.LocalName.Equals("stop", StringComparison.OrdinalIgnoreCase))
                .ToArray();
            if (elements.Length == 0 || elements.Length > MaximumGradientStops) return false;
            if (!TryResolveCurrentColor(gradient, out OfficeColor inheritedCurrentColor)) return false;

            var parsed = new List<OfficeGradientStop>(elements.Length + 2);
            double previous = -1D;
            foreach (XElement element in elements) {
                if (!TryStopOffset(element.Attribute("offset")?.Value, out double offset)) return false;
                offset = Math.Max(previous, offset);
                if (!TryStopColor(element, inheritedCurrentColor, out OfficeColor color)) return false;
                parsed.Add(new OfficeGradientStop(offset, color));
                previous = offset;
            }

            if (parsed.Count == 1) {
                OfficeColor color = parsed[0].Color;
                stops = new[] { new OfficeGradientStop(0D, color), new OfficeGradientStop(1D, color) };
                return true;
            }
            if (parsed[0].Offset > 0D) parsed.Insert(0, new OfficeGradientStop(0D, parsed[0].Color));
            if (parsed[parsed.Count - 1].Offset < 1D) parsed.Add(new OfficeGradientStop(1D, parsed[parsed.Count - 1].Color));
            stops = parsed;
            return true;
        }

        private static bool TryStopOffset(string? value, out double offset) {
            if (string.IsNullOrWhiteSpace(value)) {
                offset = 0D;
                return true;
            }
            if (!TryUnitOrPercentage(value!, clamp: true, out offset)) offset = 0D;
            return true;
        }

        private static bool TryStopColor(XElement element, OfficeColor inheritedCurrentColor,
            out OfficeColor color) {
            color = OfficeColor.Black;
            OfficeColor currentColor = inheritedCurrentColor;
            string? currentColorText = element.Attribute("color")?.Value;
            string? colorText = element.Attribute("stop-color")?.Value;
            string? opacityText = element.Attribute("stop-opacity")?.Value;
            string? declarations = element.Attribute("style")?.Value;
            if (!string.IsNullOrWhiteSpace(declarations)) {
                foreach (string declaration in declarations!.Split(';')) {
                    int colon = declaration.IndexOf(':');
                    if (colon <= 0) continue;
                    string name = declaration.Substring(0, colon).Trim();
                    string value = declaration.Substring(colon + 1).Trim();
                    if (name.Equals("stop-color", StringComparison.OrdinalIgnoreCase)) colorText = value;
                    else if (name.Equals("stop-opacity", StringComparison.OrdinalIgnoreCase)) opacityText = value;
                    else if (name.Equals("color", StringComparison.OrdinalIgnoreCase)) currentColorText = value;
                }
            }

            if (!string.IsNullOrWhiteSpace(currentColorText) &&
                !currentColorText!.Trim().Equals("currentcolor", StringComparison.OrdinalIgnoreCase) &&
                !OfficeColor.TryParse(currentColorText.Trim(), OfficeColorSyntax.Css, out currentColor)) return false;

            // stop-color does not inherit by itself.
            for (XElement? parent = element.Parent; parent != null && colorText?.Trim().Equals("inherit", StringComparison.OrdinalIgnoreCase) == true; parent = parent.Parent) {
                colorText = ReadPresentationProperty(parent, "stop-color");
            }
            if (string.IsNullOrWhiteSpace(colorText) || colorText!.Trim().Equals("inherit", StringComparison.OrdinalIgnoreCase)) color = OfficeColor.Black;
            else if (colorText!.Trim().Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) color = currentColor;
            else if (!OfficeColor.TryParse(colorText.Trim(), OfficeColorSyntax.Css, out color)) return false;

            double opacity = 1D;
            if (!string.IsNullOrWhiteSpace(opacityText) && !TryUnitOrPercentage(opacityText!, clamp: true, out opacity)) return false;
            color = OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(color.A * opacity));
            return true;
        }

        private static bool TryResolveCurrentColor(XElement element, out OfficeColor color) {
            color = OfficeColor.Black;
            foreach (XElement candidate in element.AncestorsAndSelf().Reverse()) {
                string? value = candidate.Attribute("color")?.Value;
                string? declarations = candidate.Attribute("style")?.Value;
                if (!string.IsNullOrWhiteSpace(declarations)) {
                    foreach (string declaration in declarations!.Split(';')) {
                        int colon = declaration.IndexOf(':');
                        if (colon <= 0 || !declaration.Substring(0, colon).Trim().Equals("color", StringComparison.OrdinalIgnoreCase)) continue;
                        value = declaration.Substring(colon + 1).Trim();
                    }
                }

                if (string.IsNullOrWhiteSpace(value) || value!.Trim().Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) continue;
                if (!OfficeColor.TryParse(value.Trim(), OfficeColorSyntax.Css, out color)) return false;
            }
            return true;
        }

        private static bool TryCoordinate(
            string? text,
            out SvgGradientCoordinate coordinate) {
            coordinate = default;
            if (string.IsNullOrWhiteSpace(text)) return false;
            string normalized = text!.Trim();
            bool percentage = normalized.EndsWith("%", StringComparison.Ordinal);
            if (percentage) {
                if (HasSeparatedSvgNumericSuffix(normalized, 1)
                    || !OfficeCssNumber.TryParse(normalized.Substring(0, normalized.Length - 1), out double percent)) return false;
                coordinate = new SvgGradientCoordinate(percent / 100D, isPercentage: true);
                return true;
            }
            if (!TrySvgLength(normalized, out double value)) return false;
            coordinate = new SvgGradientCoordinate(value, isPercentage: false);
            return true;
        }

        private static bool TryUnitOrPercentage(string text, bool clamp, out double value) {
            string normalized = text.Trim();
            bool percentage = normalized.EndsWith("%", StringComparison.Ordinal);
            if (percentage) {
                if (HasSeparatedSvgNumericSuffix(normalized, 1)) {
                    value = 0D;
                    return false;
                }
                normalized = normalized.Substring(0, normalized.Length - 1);
            }
            if (!OfficeCssNumber.TryParse(normalized, out value)) return false;
            if (percentage) value /= 100D;
            if (clamp) value = value < 0D ? 0D : value > 1D ? 1D : value;
            return true;
        }

        private static bool TryReadLocalReference(string text, bool requireUrl, out string id) {
            id = string.Empty;
            if (requireUrl) {
                if (!TryReadSvgLocalUrlReference(text, out string reference)) return false;
                try {
                    id = Uri.UnescapeDataString(reference.Substring(1));
                } catch (UriFormatException) {
                    return false;
                }
                return id.Length > 0;
            }
            string normalized = TrimSvgCssWhitespace(text);
            if (normalized.Length < 2 || normalized[0] != '#') return false;
            id = normalized.Substring(1);
            return id.Length > 0 && id.IndexOfAny(new[] { ' ', '\t', '\r', '\n', '#', '(', ')' }) < 0;
        }
    }

    private enum SvgGradientKind {
        Linear,
        Radial
    }

    private sealed partial class SvgGradientDefinition {
        internal SvgGradientKind Kind { get; private set; }
        internal SvgGradientCoordinate X1 { get; private set; }
        internal SvgGradientCoordinate Y1 { get; private set; }
        internal SvgGradientCoordinate Radius1 { get; private set; }
        internal SvgGradientCoordinate X2 { get; private set; }
        internal SvgGradientCoordinate Y2 { get; private set; }
        internal SvgGradientCoordinate Radius2 { get; private set; }
        internal bool UserSpaceOnUse { get; private set; }
        internal OfficeTransform GradientTransform { get; private set; }
        internal OfficeGradientSpreadMode SpreadMode { get; private set; }
        internal OfficeGradientColorInterpolation ColorInterpolation { get; set; }
        internal bool UseFirstRadialIntersection { get; set; }
        /// <summary>False when the stops cannot be read.</summary>
        internal bool Complete { get; set; }
        internal OfficeColor? Solid { get; set; }
        internal IReadOnlyList<OfficeGradientStop> Stops { get; private set; } = Array.Empty<OfficeGradientStop>();

        internal static SvgGradientDefinition Linear(
            SvgGradientCoordinate x1,
            SvgGradientCoordinate y1,
            SvgGradientCoordinate x2,
            SvgGradientCoordinate y2,
            IReadOnlyList<OfficeGradientStop> stops,
            bool userSpaceOnUse,
            OfficeTransform gradientTransform,
            OfficeGradientSpreadMode spreadMode) =>
            new SvgGradientDefinition { Kind = SvgGradientKind.Linear, X1 = x1, Y1 = y1, X2 = x2, Y2 = y2, Stops = stops, UserSpaceOnUse = userSpaceOnUse, GradientTransform = gradientTransform, SpreadMode = spreadMode };

        internal static SvgGradientDefinition Radial(
            SvgGradientCoordinate x1,
            SvgGradientCoordinate y1,
            SvgGradientCoordinate radius1,
            SvgGradientCoordinate x2,
            SvgGradientCoordinate y2,
            SvgGradientCoordinate radius2,
            IReadOnlyList<OfficeGradientStop> stops,
            bool userSpaceOnUse,
            OfficeTransform gradientTransform,
            OfficeGradientSpreadMode spreadMode) =>
            new SvgGradientDefinition { Kind = SvgGradientKind.Radial, X1 = x1, Y1 = y1, Radius1 = radius1, X2 = x2, Y2 = y2, Radius2 = radius2, Stops = stops, UserSpaceOnUse = userSpaceOnUse, GradientTransform = gradientTransform, SpreadMode = spreadMode };

        internal bool TryCreateForShape(
            OfficeShape shape,
            double shapeX,
            double shapeY,
            double viewportWidth,
            double viewportHeight,
            double viewX,
            double viewY,
            OfficeTransform elementTransform,
            out OfficeLinearGradient? linear,
            out OfficeRadialGradient? radial) {
            linear = null;
            radial = null;
            if (shape.Width <= 0D || shape.Height <= 0D || viewportWidth <= 0D || viewportHeight <= 0D) return false;
            OfficeTransform gradientTransform = GradientTransform;
            if (Anchored) {
                // Back from the drawing to the coordinates of the shape.
                if (!elementTransform.TryInvert(out OfficeTransform toShape)) return false;
                gradientTransform = gradientTransform.Then(toShape);
                viewX = viewY = 0D;
            }
            try {
                OfficePoint first = ResolvePoint(X1, Y1, viewportWidth, viewportHeight, viewX, viewY);
                OfficePoint second = ResolvePoint(X2, Y2, viewportWidth, viewportHeight, viewX, viewY);
                if (Kind == SvgGradientKind.Linear) {
                    OfficeTransform coordinates = gradientTransform;
                    if (UserSpaceOnUse) {
                        coordinates = coordinates
                            .Then(OfficeTransform.Translate(-viewX - shapeX, -viewY - shapeY))
                            .Then(OfficeTransform.Scale(1D / shape.Width, 1D / shape.Height));
                    }
                    OfficeLinearGradient field = OfficeLinearGradient.CreateImported(
                        first.X, first.Y, second.X, second.Y, Stops).TransformCoordinates(coordinates);
                    linear = OfficeLinearGradient.CreateSpread(field.StartX, field.StartY, field.EndX, field.EndY, Stops, SpreadMode,
                        ColorInterpolation, interpolateAlphaSeparately: true, MaximumGradientStops);
                    if (linear == null) return false;
                    linear = linear.WithColorInterpolation(ColorInterpolation).WithSeparateAlphaInterpolation();
                    return true;
                }
                double diagonal = Math.Sqrt((viewportWidth * viewportWidth) + (viewportHeight * viewportHeight)) / Math.Sqrt(2D);
                double radius1 = ResolveRadius(Radius1, diagonal, UserSpaceOnUse);
                double radius2 = ResolveRadius(Radius2, diagonal, UserSpaceOnUse);
                if (radius2 < 0D || radius1 < 0D || (radius1 == 0D && radius2 == 0D)) return false;
                OfficeTransform radialCoordinates = gradientTransform;
                if (UserSpaceOnUse) radialCoordinates = radialCoordinates
                    .Then(OfficeTransform.Translate(-viewX - shapeX, -viewY - shapeY))
                    .Then(OfficeTransform.Scale(1D / shape.Width, 1D / shape.Height));
                if (radius2 > 0D && radialCoordinates.M12 == 0D && radialCoordinates.M21 == 0D) {
                    first = radialCoordinates.TransformPoint(first); second = radialCoordinates.TransformPoint(second);
                    radial = new OfficeRadialGradient(first.X, first.Y, radius1 * Math.Abs(radialCoordinates.M11), radius1 * Math.Abs(radialCoordinates.M22),
                        second.X, second.Y, radius2 * Math.Abs(radialCoordinates.M11), radius2 * Math.Abs(radialCoordinates.M22), Stops);
                } else {
                    radial = new OfficeRadialGradient(first.X, first.Y, radius1, second.X, second.Y, radius2, Stops)
                        .TransformCoordinates(radialCoordinates);
                }
                if (UseFirstRadialIntersection && SpreadMode == OfficeGradientSpreadMode.Pad && radial.StartRadiusX == 0D) {
                    radial = radial.WithFirstIntersection();
                }
                if (!TryCreateRadialSpread(radial, shape, out radial)) return false;
                radial = radial!.WithColorInterpolation(ColorInterpolation).WithSeparateAlphaInterpolation();
                return true;
            } catch (ArgumentException) {
                return false;
            }
        }

        private OfficePoint ResolvePoint(
            SvgGradientCoordinate x,
            SvgGradientCoordinate y,
            double viewportWidth,
            double viewportHeight,
            double viewX,
            double viewY) {
            if (!UserSpaceOnUse) return new OfficePoint(x.Value, y.Value);
            return new OfficePoint(
                x.IsPercentage ? viewX + (x.Value * viewportWidth) : x.Value,
                y.IsPercentage ? viewY + (y.Value * viewportHeight) : y.Value);
        }

        private static double ResolveRadius(SvgGradientCoordinate coordinate, double viewportDiagonal, bool userSpaceOnUse) =>
            userSpaceOnUse && coordinate.IsPercentage ? coordinate.Value * viewportDiagonal : coordinate.Value;


    }

    private readonly struct SvgGradientCoordinate : IEquatable<SvgGradientCoordinate> {
        internal double Value { get; }
        internal bool IsPercentage { get; }

        internal SvgGradientCoordinate(double value, bool isPercentage) {
            Value = value;
            IsPercentage = isPercentage;
        }

        internal static SvgGradientCoordinate CreateDefault(double value) => new SvgGradientCoordinate(value, isPercentage: true);

        public bool Equals(SvgGradientCoordinate other) => Value.Equals(other.Value) && IsPercentage == other.IsPercentage;
        public override bool Equals(object? obj) => obj is SvgGradientCoordinate other && Equals(other);
        public override int GetHashCode() => unchecked((Value.GetHashCode() * 397) ^ IsPercentage.GetHashCode());
    }
}
