using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal enum HtmlCssFilterKind { Blur, DropShadow, Brightness, Contrast, Grayscale, HueRotate, Invert, Opacity, Saturate, Sepia }

/// <summary>One CSS filter function. <paramref name="Amount"/> is a factor, degrees, or a blur's standard deviation in CSS pixels.</summary>
internal sealed record HtmlCssFilter(HtmlCssFilterKind Kind, double Amount, OfficeShadow? Shadow = null);

internal static class HtmlCssFilterParser {
    // Browsers accept longer lists, but every pixel function multiplies the work of an untrusted page.
    internal const int MaximumFunctions = 16;

    internal static bool IsSupportedSyntax(string value) =>
        TryParse(value, length => HtmlRenderCssValues.TryLength(length, 0D, 16D, 16D, 100D, 100D, 100D, 100D, out double result) ? result : null,
            OfficeColor.Black, out _);

    internal static bool TryParse(string value, Func<string, double?> resolveLength, OfficeColor currentColor,
        out IReadOnlyList<HtmlCssFilter> filters) {
        filters = Array.Empty<HtmlCssFilter>();
        string normalized = value.Trim();
        if (normalized.Length == 0 || normalized.Equals("none", StringComparison.OrdinalIgnoreCase)) return true;
        var parsed = new List<HtmlCssFilter>();
        // Functions may follow each other without a space between them.
        foreach (string part in HtmlRenderCssValues.SplitWhitespace(SeparateFunctions(normalized))) {
            if (parsed.Count == MaximumFunctions || !TryParseFunction(part, resolveLength, currentColor, out HtmlCssFilter? filter)) return false;
            parsed.Add(filter!);
        }
        filters = parsed;
        return parsed.Count > 0;
    }

    private static string SeparateFunctions(string value) {
        var result = new System.Text.StringBuilder(value.Length + 8);
        int depth = 0;
        foreach (char current in value) {
            if (current == '(') depth++;
            result.Append(current);
            if (current == ')' && --depth == 0) result.Append(' ');
        }
        return result.ToString();
    }

    private static bool TryParseFunction(string value, Func<string, double?> resolveLength, OfficeColor currentColor, out HtmlCssFilter? filter) {
        filter = null;
        int open = value.IndexOf('(');
        if (open <= 0 || value[value.Length - 1] != ')') return false;
        string argument = value.Substring(open + 1, value.Length - open - 2).Trim();
        switch (value.Substring(0, open).ToLowerInvariant()) {
            case "blur":
                double deviation = argument.Length == 0 ? 0D : argument.IndexOf('%') >= 0 ? -1D : resolveLength(argument) ?? -1D;
                if (deviation < 0D) return false;
                filter = new HtmlCssFilter(HtmlCssFilterKind.Blur, deviation);
                return true;
            case "drop-shadow":
                return TryParseDropShadow(argument, resolveLength, currentColor, out filter);
            case "hue-rotate":
                double degrees = 0D;
                if (argument.Length > 0 && !HtmlCssTransformParser.TryAngle(argument, out degrees)) return false;
                filter = new HtmlCssFilter(HtmlCssFilterKind.HueRotate, degrees);
                return true;
            case "brightness": return TryFactor(HtmlCssFilterKind.Brightness, argument, clamp: false, out filter);
            case "contrast": return TryFactor(HtmlCssFilterKind.Contrast, argument, clamp: false, out filter);
            case "saturate": return TryFactor(HtmlCssFilterKind.Saturate, argument, clamp: false, out filter);
            case "grayscale": return TryFactor(HtmlCssFilterKind.Grayscale, argument, clamp: true, out filter);
            case "invert": return TryFactor(HtmlCssFilterKind.Invert, argument, clamp: true, out filter);
            case "opacity": return TryFactor(HtmlCssFilterKind.Opacity, argument, clamp: true, out filter);
            case "sepia": return TryFactor(HtmlCssFilterKind.Sepia, argument, clamp: true, out filter);
            default: return false;
        }
    }

    private static bool TryParseDropShadow(string argument, Func<string, double?> resolveLength, OfficeColor currentColor, out HtmlCssFilter? filter) {
        filter = null;
        OfficeColor? color = null;
        var lengths = new List<double>(3);
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(argument)) {
            if (!color.HasValue && token.Equals("currentcolor", StringComparison.OrdinalIgnoreCase)) color = currentColor;
            else if (!color.HasValue && HtmlRenderCssValues.TryColor(token, out OfficeColor parsed)) color = parsed;
            else if (token.IndexOf('%') < 0 && resolveLength(token) is { } length) lengths.Add(length);
            else return false;
        }
        if (lengths.Count is < 2 or > 3 || lengths.Count == 3 && lengths[2] < 0D) return false;
        OfficeColor shadow = color ?? currentColor;
        filter = new HtmlCssFilter(HtmlCssFilterKind.DropShadow, 0D, new OfficeShadow(OfficeColor.FromRgb(shadow.R, shadow.G, shadow.B),
            shadow.A / 255D, lengths[0], lengths[1], lengths.Count == 3 ? lengths[2] : 0D));
        return true;
    }

    private static bool TryFactor(HtmlCssFilterKind kind, string argument, bool clamp, out HtmlCssFilter? filter) {
        filter = null;
        double factor = 1D;
        if (argument.Length > 0) {
            bool percentage = argument[argument.Length - 1] == '%';
            if (!HtmlRenderCssValues.TryNumber(percentage ? argument.Substring(0, argument.Length - 1) : argument, out factor) || factor < 0D) return false;
            if (percentage) factor /= 100D;
        }
        // Larger factors already saturate every channel.
        filter = new HtmlCssFilter(kind, Math.Min(factor, clamp ? 1D : 10_000D));
        return true;
    }
}
