using System.Xml.Linq;

namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    private const int MaximumFilterPrimitives = 128;
    private const int MaximumFilterStages = 16;
    private const int FilterSource = -1, FilterSourceAlpha = -2;

    private enum SvgFilterOperation { Blur, Offset, Matrix, Transfer, Composite, Blend, Merge, Flood, Image, Tile, Morphology, Convolve, Displacement, Lighting, Turbulence }

    private sealed class SvgFilterNode {
        internal SvgFilterOperation Operation;
        internal int[] Inputs = Array.Empty<int>();
        internal double X, Y;
        internal double[] Values = Array.Empty<double>();
        internal string Mode = string.Empty;
        internal OfficeBlendMode BlendMode;
        internal OfficeColor Color;
        internal bool Linear, Specular;
        /// <summary>Lookup curves of the red, green, blue and alpha channels.</summary>
        internal Func<double, double>?[]? Curves;
        internal SvgFilterLight? Light;
        /// <summary>A picture of its own size, or content of the document in scene coordinates.</summary>
        internal OfficeDrawing? Image, Content;
        internal SvgAspectAlignment Alignment;
        internal bool Slice;
        internal string? RegionX, RegionY, RegionWidth, RegionHeight;
        /// <summary>A step inside one primitive, which leaves clipping to the primitive's last step.</summary>
        internal bool Unclipped;
        internal SvgFilterNode Clone() => (SvgFilterNode)MemberwiseClone();
        internal bool HasRegion => RegionX != null || RegionY != null || RegionWidth != null || RegionHeight != null;
    }

    private sealed class SvgFilterLight {
        internal string Kind = string.Empty;
        internal double X, Y, Z, AtX, AtY, AtZ, Exponent = 1D, Azimuth, Elevation;
        internal double? Cone;
    }

    /// <summary>Which steps the result of a filter needs, and how many of their results exist at the same time.</summary>
    private sealed class SvgFilterPlan {
        internal SvgFilterPlan(int[] lastUse, int liveResults) {
            LastUse = lastUse;
            LiveResults = liveResults;
        }

        /// <summary>The last step that reads each result, or -1 for a step that nothing needs.</summary>
        internal int[] LastUse { get; }
        internal int LiveResults { get; }
    }

    /// <summary>A resolved, acyclic list: input indices refer only to preceding results or the two source images.</summary>
    private sealed class SvgFilterGraph {
        internal List<SvgFilterNode> Nodes { get; private set; } = new();
        internal bool UserRegion, ObjectPrimitives;
        /// <summary>A CSS filter function, which paints as far as its effect reaches.</summary>
        internal bool Unbounded;
        /// <summary>The element itself is painted over the result, so it can stay as it is.</summary>
        internal bool SourceOnTop;
        /// <summary>The last step with the element in it, when it mixes colours in linear light and the drawing does not.</summary>
        private SvgFilterNode? _linearOverlay;
        internal double ViewX, ViewY;
        internal string X = "-10%", Y = "-10%", Width = "120%", Height = "120%";

        internal int Add(SvgFilterNode node) {
            Nodes.Add(node);
            return Nodes.Count - 1;
        }

        internal SvgFilterPlan Plan() {
            var lastUse = new int[Nodes.Count];
            for (int index = 0; index < lastUse.Length; index++) lastUse[index] = -1;
            if (lastUse.Length > 0) lastUse[lastUse.Length - 1] = lastUse.Length;
            for (int index = lastUse.Length - 1; index >= 0; index--) {
                if (lastUse[index] < 0) continue;
                foreach (int input in Nodes[index].Inputs) if (input >= 0) lastUse[input] = Math.Max(lastUse[input], index);
            }
            int live = 0, most = 0;
            var ending = new int[lastUse.Length + 1];
            for (int index = 0; index < lastUse.Length; index++) {
                if (lastUse[index] >= 0) {
                    most = Math.Max(most, ++live);
                    ending[lastUse[index]]++;
                }
                live -= ending[index];
            }
            return new SvgFilterPlan(lastUse, most);
        }

        /// <summary>Takes the element out of the last step when that step only paints it over the other results.</summary>
        internal void KeepSourceOnTop() {
            if (Nodes.Count == 0) return;
            SvgFilterNode last = Nodes[Nodes.Count - 1];
            if (last.HasRegion) return;
            SvgFilterNode complete = last.Clone();
            if (last.Operation == SvgFilterOperation.Merge && last.Inputs.Length > 1 && last.Inputs[last.Inputs.Length - 1] == FilterSource) {
                last.Inputs = last.Inputs.Take(last.Inputs.Length - 1).ToArray();
            } else if (last.Inputs.Length == 2 && last.Inputs[0] == FilterSource
                && (last.Operation == SvgFilterOperation.Blend && last.BlendMode == OfficeBlendMode.Normal
                    || last.Operation == SvgFilterOperation.Composite && last.Mode == "over")) {
                last.Operation = SvgFilterOperation.Merge;
                last.Inputs = new[] { last.Inputs[1] };
            } else {
                return;
            }
            SourceOnTop = true;
            if (complete.Linear) _linearOverlay = complete;
        }

        /// <summary>Puts a translucent element back into a last step that mixes colours in linear light. Opaque paint covers either way.</summary>
        internal SvgFilterGraph ForSource(OfficeDrawing source) {
            if (_linearOverlay == null || !ContainsTranslucentFilterPaint(source)) return this;
            var graph = (SvgFilterGraph)MemberwiseClone();
            graph.Nodes = new List<SvgFilterNode>(Nodes) { [Nodes.Count - 1] = _linearOverlay };
            graph.SourceOnTop = false;
            graph._linearOverlay = null;
            return graph;
        }
    }

    private static SvgFilterGraph? ParseSvgFilterGraph(XElement filter, SvgPaintContext style, Func<XElement, SvgFilterNode, bool> resolveImage, ref int unsupported) {
        var graph = new SvgFilterGraph {
            UserRegion = filter.Attribute("filterUnits")?.Value.Trim() == "userSpaceOnUse",
            ObjectPrimitives = filter.Attribute("primitiveUnits")?.Value.Trim() == "objectBoundingBox",
            X = FilterLength(filter, "x") ?? "-10%", Y = FilterLength(filter, "y") ?? "-10%",
            Width = FilterLength(filter, "width") ?? "120%", Height = FilterLength(filter, "height") ?? "120%"
        };
        var results = new Dictionary<string, int>(StringComparer.Ordinal);
        int previous = FilterSource, count = 0;
        foreach (XElement p in filter.Elements()) {
            string name = p.Name.LocalName;
            if (p.Name.Namespace != filter.Name.Namespace || !name.StartsWith("fe", StringComparison.Ordinal)) continue;
            if (++count > MaximumFilterPrimitives) return null;
            int input = Input("in");
            var node = new SvgFilterNode {
                Linear = IsLinearFilterColorSpace(p),
                RegionX = FilterLength(p, "x"), RegionY = FilterLength(p, "y"),
                RegionWidth = FilterLength(p, "width"), RegionHeight = FilterLength(p, "height")
            };
            switch (name) {
                case "feGaussianBlur":
                    Blur(p, node, input, 0D);
                    break;
                case "feOffset":
                    Offset(p, node, input, 0D);
                    break;
                // HTML parsers that do not know this element yet write its name in small letters.
                case "feDropShadow" or "fedropshadow": {
                    SvgFilterNode Step(SvgFilterOperation operation, params int[] inputs) =>
                        new SvgFilterNode { Operation = operation, Inputs = inputs, Linear = node.Linear, Unclipped = true };
                    SvgFilterNode blur = Step(SvgFilterOperation.Blur, input), offset = Step(SvgFilterOperation.Offset), flood = Step(SvgFilterOperation.Flood);
                    Blur(p, blur, input, 2D);
                    Offset(p, offset, graph.Add(blur), 2D);
                    int shifted = graph.Add(offset);
                    flood.Color = FilterColor(p, "flood-color", "flood-opacity", OfficeColor.Black);
                    SvgFilterNode shade = Step(SvgFilterOperation.Composite, graph.Add(flood), shifted);
                    shade.Mode = "in";
                    node.Operation = SvgFilterOperation.Merge;
                    node.Inputs = new[] { graph.Add(shade), input };
                    break;
                }
                case "feFlood":
                    node.Operation = SvgFilterOperation.Flood;
                    node.Color = FilterColor(p, "flood-color", "flood-opacity", OfficeColor.Black);
                    break;
                case "feColorMatrix":
                    node.Operation = SvgFilterOperation.Matrix;
                    node.Inputs = new[] { input };
                    node.Values = ReadFilterMatrix(p);
                    break;
                case "feComponentTransfer":
                    node.Operation = SvgFilterOperation.Transfer;
                    node.Inputs = new[] { input };
                    node.Curves = ReadFilterCurves(p);
                    break;
                case "feComposite":
                    node.Operation = SvgFilterOperation.Composite;
                    node.Inputs = new[] { input, Input("in2") };
                    node.Mode = p.Attribute("operator")?.Value.Trim() ?? "over";
                    if (node.Mode is not ("in" or "out" or "atop" or "xor" or "lighter" or "arithmetic")) node.Mode = "over";
                    node.Values = new[] { Number(p, "k1", 0D), Number(p, "k2", 0D), Number(p, "k3", 0D), Number(p, "k4", 0D) };
                    break;
                case "feBlend":
                    node.Operation = SvgFilterOperation.Blend;
                    node.Inputs = new[] { input, Input("in2") };
                    TryParseBlendMode(p.Attribute("mode")?.Value ?? "normal", out node.BlendMode);
                    break;
                case "feMerge":
                    node.Operation = SvgFilterOperation.Merge;
                    node.Inputs = p.Elements().Where(child => child.Name.LocalName == "feMergeNode").Take(MaximumFilterPrimitives + 1)
                        .Select(child => Resolve(child.Attribute("in")?.Value)).ToArray();
                    if (node.Inputs.Length > MaximumFilterPrimitives) return null;
                    break;
                case "feTile":
                    node.Operation = SvgFilterOperation.Tile;
                    node.Inputs = new[] { input };
                    break;
                case "feMorphology":
                    node.Operation = SvgFilterOperation.Morphology;
                    node.Inputs = new[] { input };
                    node.Mode = p.Attribute("operator")?.Value.Trim() == "dilate" ? "dilate" : "erode";
                    (node.X, node.Y) = Pair(p, "radius", 0D);
                    break;
                case "feConvolveMatrix":
                    node.Inputs = new[] { input };
                    if (!TryReadFilterKernel(p, node)) Clear(node);
                    break;
                case "feDisplacementMap":
                    node.Operation = SvgFilterOperation.Displacement;
                    node.Inputs = new[] { input, Input("in2") };
                    node.X = Number(p, "scale", 0D);
                    node.Values = new[] { Channel("xChannelSelector"), Channel("yChannelSelector") };
                    break;
                case "feDiffuseLighting":
                case "feSpecularLighting":
                    node.Operation = SvgFilterOperation.Lighting;
                    node.Inputs = new[] { input };
                    node.Specular = name == "feSpecularLighting";
                    node.Light = ReadFilterLight(p);
                    node.Color = FilterColor(p, "lighting-color", null, OfficeColor.White);
                    node.Values = new[] { Number(p, "surfaceScale", 1D), Math.Max(0D, Number(p, node.Specular ? "specularConstant" : "diffuseConstant", 1D)),
                        Math.Min(128D, Math.Max(1D, Number(p, "specularExponent", 1D))) };
                    if (node.Light == null) Clear(node);
                    break;
                case "feTurbulence":
                    ReadFilterTurbulence(p, node);
                    break;
                case "feImage":
                    node.Operation = SvgFilterOperation.Image;
                    if (!TryParsePreserveAspectRatio(p.Attribute("preserveAspectRatio")?.Value, out node.Alignment, out node.Slice)) node.Alignment = SvgAspectAlignment.XMidYMid;
                    if (!resolveImage(p, node)) unsupported++;
                    break;
                default:
                    // Browsers skip steps they do not know.
                    continue;
            }
            previous = graph.Add(node);
            string? result = p.Attribute("result")?.Value.Trim();
            if (!string.IsNullOrEmpty(result)) results[result!] = previous;

            int Input(string attribute) => Resolve(p.Attribute(attribute)?.Value);
            double Channel(string attribute) => p.Attribute(attribute)?.Value.Trim() switch { "R" => 0D, "G" => 1D, "B" => 2D, _ => 3D };
        }
        graph.KeepSourceOnTop();
        return graph;

        int Resolve(string? input) => input?.Trim() switch {
            null or "" => previous,
            "SourceGraphic" => FilterSource,
            "SourceAlpha" => FilterSourceAlpha,
            // An unknown name counts as no name, as in a browser.
            string known => results.TryGetValue(known, out int index) ? index : previous
        };
        // A step that is not valid paints nothing.
        static void Clear(SvgFilterNode node) {
            node.Operation = SvgFilterOperation.Merge;
            node.Inputs = Array.Empty<int>();
        }
        OfficeColor FilterColor(XElement p, string property, string? opacityProperty, OfficeColor fallback) {
            string? text = ReadPresentationProperty(p, property)?.Trim();
            OfficeColor color = fallback;
            if (!string.IsNullOrEmpty(text)) {
                if (text!.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) color = ReadFilterCurrentColor(p, style.Color);
                else if (OfficeColor.TryParse(text, OfficeColorSyntax.Css, out OfficeColor parsed)) color = parsed;
            }
            if (opacityProperty == null) return color;
            string? opacity = ReadPresentationProperty(p, opacityProperty);
            double alpha = 1D;
            if (!string.IsNullOrWhiteSpace(opacity) && TryViewportLength(opacity, 1D, out double value, out _)) alpha = FilterClamp(value);
            return OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(color.A * alpha));
        }
    }

    private static void Blur(XElement p, SvgFilterNode node, int input, double fallback) {
        node.Operation = SvgFilterOperation.Blur;
        node.Inputs = new[] { input };
        (node.X, node.Y) = Pair(p, "stdDeviation", fallback);
    }

    private static void Offset(XElement p, SvgFilterNode node, int input, double fallback) {
        node.Operation = SvgFilterOperation.Offset;
        node.Inputs = new[] { input };
        node.X = Number(p, "dx", fallback);
        node.Y = Number(p, "dy", fallback);
    }

    private static double Number(XElement element, string name, double fallback) =>
        TryParseFiniteNumber(element.Attribute(name)?.Value, fallback, out double value) && Math.Abs(value) <= 1E6D ? value : fallback;

    /// <summary>Reads one or two amounts. A negative amount switches the effect off in its direction.</summary>
    private static (double X, double Y) Pair(XElement element, string name, double fallback) {
        string? text = element.Attribute(name)?.Value;
        if (string.IsNullOrWhiteSpace(text)) return (fallback, fallback);
        if (!TryParseNumberList(text, 2, out IReadOnlyList<double> values) || values.Count is < 1 or > 2 ||
            values.Any(value => !FiniteFilterNumber(value) || value < 0D || value > 1E6D)) return (0D, 0D);
        return (values[0], values[values.Count - 1]);
    }

    private static string? FilterLength(XElement element, string name) {
        string? text = element.Attribute(name)?.Value;
        return !string.IsNullOrWhiteSpace(text) && TryViewportLength(text, 1D, out _, out _) ? text : null;
    }

    private static bool FiniteFilterNumber(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    private static bool IsLinearFilterColorSpace(XElement element) {
        foreach (XElement ancestor in element.AncestorsAndSelf()) {
            string? value = ReadPresentationProperty(ancestor, "color-interpolation-filters")?.Trim();
            if (value is null or "inherit" or "unset") continue;
            if (value is "linearRGB" or "initial") return true;
            if (value is "sRGB" or "auto") return false;
        }
        return true;
    }

    private static OfficeColor ReadFilterCurrentColor(XElement element, OfficeColor fallback) {
        foreach (XElement ancestor in element.AncestorsAndSelf()) {
            if (OfficeColor.TryParse(ReadPresentationProperty(ancestor, "color")?.Trim(), OfficeColorSyntax.Css, out OfficeColor color)) return color;
        }
        return fallback;
    }

    private static readonly double[] IdentityFilterMatrix = { 1D, 0D, 0D, 0D, 0D, 0D, 1D, 0D, 0D, 0D, 0D, 0D, 1D, 0D, 0D, 0D, 0D, 0D, 1D, 0D };

    private static double[] ReadFilterMatrix(XElement p) {
        string? text = p.Attribute("values")?.Value;
        bool read = TryParseNumberList(text, 20, out IReadOnlyList<double> values)
            && values.All(value => Math.Abs(value) <= float.MaxValue);
        switch (p.Attribute("type")?.Value.Trim()) {
            case "saturate": return read && values.Count == 1 ? SaturateFilterMatrix(values[0]) : IdentityFilterMatrix;
            case "hueRotate": return read && values.Count == 1 ? HueRotateFilterMatrix(values[0]) : IdentityFilterMatrix;
            case "luminanceToAlpha":
                return new[] { 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0D, 0.2125D, 0.7154D, 0.0721D, 0D, 0D };
            default: return read && values.Count == 20 ? values.ToArray() : IdentityFilterMatrix;
        }
    }

    // Both matrices move a color between itself and its luminance, whose weights are those of the sRGB primaries.
    private static double[] SaturateFilterMatrix(double amount) {
        double r = 0.213D * (1D - amount), g = 0.715D * (1D - amount), b = 0.072D * (1D - amount);
        return new[] { r + amount, g, b, 0D, 0D, r, g + amount, b, 0D, 0D, r, g, b + amount, 0D, 0D, 0D, 0D, 0D, 1D, 0D };
    }

    private static double[] HueRotateFilterMatrix(double degrees) {
        double radians = degrees * Math.PI / 180D, cos = Math.Cos(radians), sin = Math.Sin(radians);
        const double R = 0.213D, G = 0.715D, B = 0.072D;
        return new[] {
            R + cos * (1D - R) - sin * R, G - cos * G - sin * G, B - cos * B + sin * (1D - B), 0D, 0D,
            R - cos * R + sin * 0.143D, G + cos * (1D - G) + sin * 0.140D, B - cos * B - sin * 0.283D, 0D, 0D,
            R - cos * R - sin * (1D - R), G - cos * G + sin * G, B + cos * (1D - B) + sin * B, 0D, 0D,
            0D, 0D, 0D, 1D, 0D
        };
    }

    private static Func<double, double>?[] ReadFilterCurves(XElement p) {
        var curves = new Func<double, double>?[4];
        foreach (XElement function in p.Elements()) {
            int channel = function.Name.LocalName switch { "feFuncR" => 0, "feFuncG" => 1, "feFuncB" => 2, "feFuncA" => 3, _ => -1 };
            if (channel < 0) continue;
            double[] table = TryParseNumberList(function.Attribute("tableValues")?.Value, 1024, out IReadOnlyList<double> values)
                && values.All(FiniteFilterNumber) ? values.ToArray() : Array.Empty<double>();
            double slope = Number(function, "slope", 1D), intercept = Number(function, "intercept", 0D);
            double amplitude = Number(function, "amplitude", 1D), exponent = Number(function, "exponent", 1D), offset = Number(function, "offset", 0D);
            curves[channel] = function.Attribute("type")?.Value.Trim() switch {
                "table" when table.Length > 0 => value => {
                    double position = value * (table.Length - 1);
                    int index = Math.Min(table.Length - 1, (int)position);
                    return table[index] + (position - index) * (table[Math.Min(table.Length - 1, index + 1)] - table[index]);
                },
                "discrete" when table.Length > 0 => value => table[Math.Min(table.Length - 1, (int)(value * table.Length))],
                "linear" => value => slope * value + intercept,
                "gamma" => value => amplitude * Math.Pow(value, exponent) + offset,
                _ => null
            };
        }
        return curves;
    }

    /// <summary>Values hold the kernel in reading order after its size, target, divisor and bias.</summary>
    private static bool TryReadFilterKernel(XElement p, SvgFilterNode node) {
        const int MaximumKernelLength = 1024;
        string? orderText = p.Attribute("order")?.Value;
        int columns = 3, rows = 3;
        if (!string.IsNullOrWhiteSpace(orderText)) {
            if (!TryParseNumberList(orderText, 2, out IReadOnlyList<double> order) || order.Count is < 1 or > 2 ||
                order.Any(value => value < 1D || value > MaximumKernelLength || value != Math.Floor(value))) return false;
            columns = (int)order[0];
            rows = (int)order[order.Count - 1];
        }
        if (columns * (long)rows > MaximumKernelLength ||
            !TryParseNumberList(p.Attribute("kernelMatrix")?.Value, MaximumKernelLength, out IReadOnlyList<double> kernel) ||
            kernel.Count != columns * rows || kernel.Any(value => !FiniteFilterNumber(value))) return false;
        double sum = kernel.Sum();
        double divisor = Number(p, "divisor", 0D);
        if (divisor == 0D) divisor = sum == 0D ? 1D : sum;
        if (!FiniteFilterNumber(divisor)) return false;
        double targetX = Number(p, "targetX", columns / 2), targetY = Number(p, "targetY", rows / 2);
        if (targetX < 0D || targetX >= columns || targetY < 0D || targetY >= rows) return false;
        node.Operation = SvgFilterOperation.Convolve;
        node.Mode = p.Attribute("edgeMode")?.Value.Trim() is "wrap" or "none" ? p.Attribute("edgeMode")!.Value.Trim() : "duplicate";
        // A preserved alpha is carried by the X of the node.
        node.X = p.Attribute("preserveAlpha")?.Value.Trim() == "true" ? 1D : 0D;
        node.Values = new[] { columns, rows, Math.Floor(targetX), Math.Floor(targetY), divisor, Number(p, "bias", 0D) }.Concat(kernel).ToArray();
        return true;
    }

    private static SvgFilterLight? ReadFilterLight(XElement p) {
        XElement? source = p.Elements().FirstOrDefault(child => child.Name.LocalName is "feDistantLight" or "fePointLight" or "feSpotLight");
        if (source == null) return null;
        return new SvgFilterLight {
            Kind = source.Name.LocalName,
            X = Number(source, "x", 0D), Y = Number(source, "y", 0D), Z = Number(source, "z", 0D),
            AtX = Number(source, "pointsAtX", 0D), AtY = Number(source, "pointsAtY", 0D), AtZ = Number(source, "pointsAtZ", 0D),
            Exponent = Math.Min(128D, Math.Max(1D, Number(source, "specularExponent", 1D))),
            Azimuth = Number(source, "azimuth", 0D), Elevation = Number(source, "elevation", 0D),
            Cone = Number(source, "limitingConeAngle", 0D) == 0D ? null : Math.Min(90D, Math.Abs(Number(source, "limitingConeAngle", 90D)))
        };
    }
}
