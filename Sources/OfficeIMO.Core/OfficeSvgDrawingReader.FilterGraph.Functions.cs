namespace OfficeIMO.Drawing;

public static partial class OfficeSvgDrawingReader {
    /// <summary>Splits a filter list into its functions. False when the value is not such a list.</summary>
    private static bool TrySplitSvgFilterFunctions(string value, out List<(string Name, string Arguments)> functions) {
        functions = new List<(string Name, string Arguments)>();
        int index = 0;
        while (index < value.Length) {
            if (char.IsWhiteSpace(value[index])) { index++; continue; }
            int open = value.IndexOf('(', index);
            if (open < 0 || functions.Count == MaximumFilterStages) return false;
            int depth = 0, close = open;
            char quote = '\0';
            for (; close < value.Length; close++) {
                char c = value[close];
                if (quote != '\0') { if (c == quote) quote = '\0'; }
                else if (c is '"' or '\'') quote = c;
                else if (c == '(') depth++;
                else if (c == ')' && --depth == 0) break;
            }
            if (close >= value.Length) return false;
            functions.Add((value.Substring(index, open - index).Trim().ToLowerInvariant(), value.Substring(open + 1, close - open - 1).Trim()));
            index = close + 1;
        }
        return functions.Count > 0;
    }

    /// <summary>Turns a CSS filter function into the filter it is defined by. Functions work in sRGB.</summary>
    private static SvgFilterGraph? ParseSvgFilterFunction(string name, string arguments, in SvgPaintContext style) {
        var graph = new SvgFilterGraph { Unbounded = true };
        var node = new SvgFilterNode { Inputs = new[] { FilterSource } };
        switch (name) {
            case "blur": {
                double deviation = 0D;
                // Unlike the lengths of a shadow, the one of a blur needs its unit.
                if (arguments.Length > 0 && (char.IsDigit(arguments[arguments.Length - 1]) && arguments.Trim('0', '.', '+', '-').Length > 0
                    || !TryFilterFunctionLength(arguments, style, out deviation)) || deviation < 0D) return null;
                node.Operation = SvgFilterOperation.Blur;
                node.X = node.Y = deviation;
                break;
            }
            case "drop-shadow":
                return ParseDropShadowFunction(arguments, style, graph);
            case "hue-rotate": {
                double degrees = 0D;
                if (arguments.Length > 0 && !TryFilterAngle(arguments, out degrees)) return null;
                node.Operation = SvgFilterOperation.Matrix;
                node.Values = HueRotateFilterMatrix(degrees);
                break;
            }
            default: {
                double amount = 1D;
                if (arguments.Length > 0) {
                    bool percent = arguments.EndsWith("%", StringComparison.Ordinal);
                    if (!TryParseFiniteNumber(percent ? arguments.Substring(0, arguments.Length - 1) : arguments, 1D, out amount) || amount < 0D) return null;
                    if (percent) amount /= 100D;
                }
                amount = Math.Min(10000D, amount);
                double part = Math.Min(1D, amount);
                double[]? matrix = name switch {
                    "grayscale" => SaturateFilterMatrix(1D - part),
                    "saturate" => SaturateFilterMatrix(amount),
                    "brightness" => Scaled(amount, 0D, 1D),
                    "contrast" => Scaled(amount, 0.5D - 0.5D * amount, 1D),
                    "invert" => Scaled(1D - 2D * part, part, 1D),
                    "opacity" => Scaled(1D, 0D, part),
                    "sepia" => Blend(part, new[] {
                        0.393D, 0.769D, 0.189D, 0D, 0D, 0.349D, 0.686D, 0.168D, 0D, 0D, 0.272D, 0.534D, 0.131D, 0D, 0D, 0D, 0D, 0D, 1D, 0D }),
                    _ => null
                };
                if (matrix == null) return null;
                node.Operation = SvgFilterOperation.Matrix;
                node.Values = matrix;
                break;
            }
        }
        graph.Add(node);
        return graph;

        static double[] Scaled(double scale, double add, double alpha) =>
            new[] { scale, 0D, 0D, 0D, add, 0D, scale, 0D, 0D, add, 0D, 0D, scale, 0D, add, 0D, 0D, 0D, alpha, 0D };
        static double[] Blend(double part, double[] full) =>
            full.Select((value, index) => IdentityFilterMatrix[index] + part * (value - IdentityFilterMatrix[index])).ToArray();
    }

    private static bool TryFilterFunctionLength(string text, in SvgPaintContext style, out double length) {
        length = 0D;
        return SvgHtmlLayout.TryHtmlLength(text, style.FontSize, 0D, out length)
            && FiniteFilterNumber(length) && Math.Abs(length) <= 1E6D;
    }

    private static SvgFilterGraph? ParseDropShadowFunction(string arguments, in SvgPaintContext style, SvgFilterGraph graph) {
        var lengths = new List<double>();
        OfficeColor color = style.Color;
        int colorPosition = -1, index = 0, position = 0;
        while (index < arguments.Length) {
            if (char.IsWhiteSpace(arguments[index])) { index++; continue; }
            int start = index, depth = 0;
            while (index < arguments.Length && (depth > 0 || !char.IsWhiteSpace(arguments[index]))) {
                if (arguments[index] == '(') depth++;
                else if (arguments[index] == ')') depth--;
                index++;
            }
            string token = arguments.Substring(start, index - start);
            if (TryFilterFunctionLength(token, style, out double length)) {
                // The lengths stand together, before or after the color.
                if (colorPosition > 0 && colorPosition == position - 1 && lengths.Count > 0) return null;
                lengths.Add(length);
            } else {
                if (colorPosition >= 0) return null;
                colorPosition = position;
                if (!token.Equals("currentcolor", StringComparison.OrdinalIgnoreCase) &&
                    !OfficeColor.TryParse(token, OfficeColorSyntax.Css, out color)) return null;
            }
            position++;
        }
        if (lengths.Count is < 2 or > 3 || lengths.Count == 3 && lengths[2] < 0D) return null;
        double deviation = lengths.Count == 3 ? lengths[2] : 0D;
        int blur = graph.Add(new SvgFilterNode { Operation = SvgFilterOperation.Blur, Inputs = new[] { FilterSource }, X = deviation, Y = deviation });
        int offset = graph.Add(new SvgFilterNode { Operation = SvgFilterOperation.Offset, Inputs = new[] { blur }, X = lengths[0], Y = lengths[1] });
        int flood = graph.Add(new SvgFilterNode { Operation = SvgFilterOperation.Flood, Color = color });
        int shade = graph.Add(new SvgFilterNode { Operation = SvgFilterOperation.Composite, Mode = "in", Inputs = new[] { flood, offset } });
        graph.Add(new SvgFilterNode { Operation = SvgFilterOperation.Merge, Inputs = new[] { shade, FilterSource } });
        graph.KeepSourceOnTop();
        return graph;
    }

    private static bool TryFilterAngle(string text, out double degrees) {
        string value = text.Trim().ToLowerInvariant();
        double factor = 1D;
        foreach ((string unit, double turn) in new[] { ("grad", 0.9D), ("turn", 360D), ("deg", 1D), ("rad", 180D / Math.PI) }) {
            if (!value.EndsWith(unit, StringComparison.Ordinal)) continue;
            value = value.Substring(0, value.Length - unit.Length);
            factor = turn;
            break;
        }
        degrees = 0D;
        if (value.Length == 0 || !TryParseFiniteNumber(value, 0D, out double number)) return false;
        // Only zero may stand without a unit.
        if (factor == 1D && !text.Trim().EndsWith("deg", StringComparison.OrdinalIgnoreCase) && number != 0D) return false;
        degrees = number * factor;
        return true;
    }
}
