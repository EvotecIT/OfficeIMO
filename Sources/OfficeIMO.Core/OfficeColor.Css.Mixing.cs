using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO;

public readonly partial struct OfficeColor {
    /// <summary>The interpolation method of a CSS color-mix(): a colour space and, for polar spaces, the way around the hue circle.</summary>
    private readonly struct CssMixMethod {
        private CssMixMethod(string space, string hue) {
            Space = space;
            Hue = hue;
        }

        private string Space { get; }
        private string Hue { get; }
        private int HueIndex => Space switch { "hsl" or "hwb" => 0, "lch" or "oklch" => 2, _ => -1 };

        internal static bool TryParse(string value, out CssMixMethod method) {
            method = default;
            string[] tokens = SplitWhitespace(value.Trim().ToLowerInvariant());
            if (tokens.Length is not (2 or 4) || tokens[0] != "in") return false;
            // The XYZ spaces are linear transforms of linear-light sRGB, so mixing there gives the same colour.
            string space = tokens[1] is "xyz" or "xyz-d50" or "xyz-d65" ? "srgb-linear" : tokens[1];
            if (space is not ("srgb" or "srgb-linear" or "lab" or "oklab" or "hsl" or "hwb" or "lch" or "oklch")) return false;
            method = new CssMixMethod(space, tokens.Length == 4 ? tokens[2] : "shorter");
            return tokens.Length == 2 || tokens[3] == "hue" && method.HueIndex >= 0
                && tokens[2] is "shorter" or "longer" or "increasing" or "decreasing";
        }

        internal CssMixColor Mix(CssMixColor first, CssMixColor second, double firstWeight, double secondWeight, double alphaMultiplier) {
            double firstAlpha = first.Alpha * firstWeight, secondAlpha = second.Alpha * secondWeight, alpha = firstAlpha + secondAlpha;
            if (alpha <= 0D) return new CssMixColor(0D, 0D, 0D, 0D);
            double[] from = first.ToChannels(Space), to = second.ToChannels(Space), mixed = new double[3];
            for (int index = 0; index < 3; index++) {
                mixed[index] = index == HueIndex
                    ? MixHue(from[index], to[index], secondWeight)
                    : PremultipliedMix(from[index], to[index], firstAlpha, secondAlpha, alpha);
            }
            return CssMixColor.FromChannels(Space, mixed, alpha * alphaMultiplier);
        }

        // Grays have no hue (NaN) and take the hue of the other colour. Hues are not weighted by alpha.
        private double MixHue(double from, double to, double weight) {
            if (double.IsNaN(from)) return double.IsNaN(to) ? 0D : to;
            if (double.IsNaN(to)) return from;
            double distance = to - from;
            switch (Hue) {
                case "longer":
                    if (distance is > 0D and < 180D) distance -= 360D;
                    else if (distance is > -180D and <= 0D) distance += 360D;
                    break;
                case "increasing":
                    if (distance < 0D) distance += 360D;
                    break;
                case "decreasing":
                    if (distance > 0D) distance -= 360D;
                    break;
                default:
                    if (distance > 180D) distance -= 360D;
                    else if (distance < -180D) distance += 360D;
                    break;
            }
            return NormalizeMixHue(from + distance * weight);
        }
    }

    private static double NormalizeMixHue(double hue) => (hue % 360D + 360D) % 360D;

    /// <summary>
    /// Rewrites a relative colour, such as <c>rgb(from #06c r g b / .5)</c>, into the same function with plain channels.
    /// Channels are the origin's keywords or literals; a calculation on a channel is not supported.
    /// </summary>
    private static bool TryResolveRelativeColor(string name, string arguments, int depth, out string resolved) {
        resolved = string.Empty;
        string[]? keywords = name switch {
            "rgb" or "rgba" => new[] { "r", "g", "b" },
            "hsl" or "hsla" => new[] { "h", "s", "l" },
            "hwb" => new[] { "h", "w", "b" },
            "lab" or "oklab" => new[] { "l", "a", "b" },
            "lch" or "oklch" => new[] { "l", "c", "h" },
            _ => null
        };
        string value = arguments.Trim().Substring("from".Length).Trim();
        int end = 0, nesting = 0;
        while (end < value.Length && (nesting > 0 || !char.IsWhiteSpace(value[end]))) {
            if (value[end] == '(') nesting++;
            else if (value[end] == ')') nesting--;
            end++;
        }
        if (keywords == null || depth > 8 || !TryParseColorStop(value.Substring(0, end), depth + 1, out CssMixColor origin, out _)
            || !TrySplitSlash(value.Substring(end), out string components, out string? alpha)) return false;
        string space = name switch { "rgb" or "rgba" => "srgb", "hsla" => "hsl", _ => name };
        double[] channels = origin.ToChannels(space);
        string[] tokens = SplitWhitespace(components);
        if (tokens.Length != 3) return false;
        for (int index = 0; index < tokens.Length; index++) {
            int channel = Array.IndexOf(keywords, tokens[index].ToLowerInvariant());
            if (channel < 0) {
                // Saturation, lightness, whiteness and blackness may leave out their percent sign.
                if (index > 0 && space is "hsl" or "hwb" && double.TryParse(tokens[index], NumberStyles.Float, CultureInfo.InvariantCulture, out _)) tokens[index] += "%";
                continue;
            }
            double number = double.IsNaN(channels[channel]) ? 0D : channels[channel];
            bool percentage = space is "hsl" or "hwb" && channel > 0;
            if (space == "srgb") number *= 255D;
            if (percentage) number *= 100D;
            tokens[index] = number.ToString("0.############", CultureInfo.InvariantCulture) + (percentage ? "%" : string.Empty);
        }
        string opacity = alpha == null || alpha.Equals("alpha", StringComparison.OrdinalIgnoreCase)
            ? origin.Alpha.ToString("0.######", CultureInfo.InvariantCulture) : alpha;
        resolved = string.Join(" ", tokens) + " / " + opacity;
        return true;
    }

    private readonly partial struct CssMixColor {
        /// <summary>Gets the coordinates in a CSS colour space. The hue of a gray is not a number.</summary>
        internal double[] ToChannels(string space) {
            double x, y, z;
            switch (space) {
                case "srgb-linear": return new[] { Red, Green, Blue };
                case "oklab":
                    ToOklab(out x, out y, out z);
                    return new[] { x, y, z };
                case "oklch":
                    ToOklab(out x, out y, out z);
                    return ToPolar(x, y, z, 0.00004D);
                case "lab": return ToLab();
                case "lch":
                    double[] lab = ToLab();
                    return ToPolar(lab[0], lab[1], lab[2], 0.015D);
                case "hsl":
                case "hwb": return ToHueChannels(space == "hwb");
                default: return new[] { EncodedRed, EncodedGreen, EncodedBlue };
            }
        }

        internal static CssMixColor FromChannels(string space, double[] channels, double alpha) {
            double first = channels[0], second = channels[1], third = channels[2], red, green, blue;
            switch (space) {
                case "srgb-linear": return new CssMixColor(first, second, third, alpha);
                case "oklch":
                case "lch":
                    double radians = third * Math.PI / 180D;
                    return FromChannels(space == "lch" ? "lab" : "oklab",
                        new[] { first, second * Math.Cos(radians), second * Math.Sin(radians) }, alpha);
                case "oklab":
                    OfficeColorSpaceConverter.ToLinearSrgbFromOklab(first, second, third, out red, out green, out blue);
                    return new CssMixColor(red, green, blue, alpha);
                case "lab":
                    OfficeColorSpaceConverter.ToLinearSrgbFromCssLab(first, second, third, out red, out green, out blue);
                    return new CssMixColor(red, green, blue, alpha);
                case "hsl":
                    double reach = second * Math.Min(third, 1D - third);
                    double Channel(double offset) {
                        double k = (offset + first / 30D) % 12D;
                        return third - reach * Math.Max(-1D, Math.Min(Math.Min(k - 3D, 9D - k), 1D));
                    }
                    return FromEncodedSrgb(Channel(0D), Channel(8D), Channel(4D), alpha);
                case "hwb":
                    if (second + third >= 1D) {
                        double gray = second / (second + third);
                        return FromEncodedSrgb(gray, gray, gray, alpha);
                    }
                    CssMixColor pure = FromChannels("hsl", new[] { first, 1D, 0.5D }, 1D);
                    double scale = 1D - second - third;
                    return FromEncodedSrgb(pure.EncodedRed * scale + second, pure.EncodedGreen * scale + second, pure.EncodedBlue * scale + second, alpha);
                default: return FromEncodedSrgb(first, second, third, alpha);
            }
        }

        private static double[] ToPolar(double lightness, double a, double b, double grayLimit) {
            double chroma = Math.Sqrt(a * a + b * b);
            return new[] { lightness, chroma, chroma <= grayLimit ? double.NaN : NormalizeMixHue(Math.Atan2(b, a) * 180D / Math.PI) };
        }

        // CIE Lab is defined for the D50 white point.
        private double[] ToLab() {
            double x = (0.4360747D * Red + 0.3850649D * Green + 0.1430804D * Blue) / 0.96422D;
            double y = 0.2225045D * Red + 0.7168786D * Green + 0.0606169D * Blue;
            double z = (0.0139322D * Red + 0.0971045D * Green + 0.7141733D * Blue) / 0.82521D;
            static double Curve(double value) => value > 216D / 24389D ? Math.Pow(value, 1D / 3D) : (24389D / 27D * value + 16D) / 116D;
            double fx = Curve(x), fy = Curve(y), fz = Curve(z);
            return new[] { 116D * fy - 16D, 500D * (fx - fy), 200D * (fy - fz) };
        }

        private double[] ToHueChannels(bool whiteness) {
            double maximum = Math.Max(EncodedRed, Math.Max(EncodedGreen, EncodedBlue));
            double minimum = Math.Min(EncodedRed, Math.Min(EncodedGreen, EncodedBlue));
            double delta = maximum - minimum, lightness = (maximum + minimum) / 2D;
            double hue = delta <= 0.00001D ? double.NaN
                : maximum == EncodedRed ? (EncodedGreen - EncodedBlue) / delta
                : maximum == EncodedGreen ? (EncodedBlue - EncodedRed) / delta + 2D
                : (EncodedRed - EncodedGreen) / delta + 4D;
            if (!double.IsNaN(hue)) hue = NormalizeMixHue(hue * 60D);
            if (whiteness) return new[] { hue, minimum, 1D - maximum };
            double range = Math.Min(lightness, 1D - lightness);
            return new[] { hue, delta <= 0.00001D || range <= 0D ? 0D : (maximum - lightness) / range, lightness };
        }
    }
}
