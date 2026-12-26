using System.Globalization;

namespace OfficeIMO.Html;

/// <summary>
/// Parses <c>corner-shape</c>. A shape is a superellipse curvature: 1 is the ordinary round corner, 2 a squircle,
/// 0 a bevel, -1 a scoop, and the infinities a square corner and a notch.
/// </summary>
internal static class HtmlCssCornerShapeParser {
    internal const double Round = 1D;

    internal static bool TryParse(string value, out double curvature) {
        string normalized = value.Trim().ToLowerInvariant();
        curvature = normalized switch {
            "round" => Round,
            "squircle" => 2D,
            "square" => double.PositiveInfinity,
            "bevel" => 0D,
            "scoop" => -1D,
            "notch" => double.NegativeInfinity,
            _ => double.NaN
        };
        if (!double.IsNaN(curvature)) return true;
        const string function = "superellipse(";
        if (!normalized.StartsWith(function, StringComparison.Ordinal) || normalized[normalized.Length - 1] != ')') return false;
        string argument = normalized.Substring(function.Length, normalized.Length - function.Length - 1).Trim();
        if (argument is "infinity" or "+infinity") curvature = double.PositiveInfinity;
        else if (argument == "-infinity") curvature = double.NegativeInfinity;
        else if (!HtmlRenderCssValues.TryNumber(argument, out curvature)) return false;
        return true;
    }

    /// <summary>Expands one to four corners in the order of border-radius; null when invalid.</summary>
    internal static string[]? ExpandShorthand(string value) {
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(value);
        if (parts.Count is < 1 or > 4 || parts.Any(part => !TryParse(part, out _))) return null;
        string topRight = parts.Count > 1 ? parts[1] : parts[0];
        return new[] { parts[0], topRight, parts.Count > 2 ? parts[2] : parts[0], parts.Count > 3 ? parts[3] : topRight };
    }
}

/// <summary>The height of an initial letter in lines, and the number of lines it sinks into.</summary>
internal sealed record HtmlInitialLetter(double Size, int Sink);

internal static class HtmlCssInitialLetterParser {
    private const double MaximumLines = 100D;

    internal static bool TryParse(string value, out HtmlInitialLetter? letter) {
        letter = null;
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(value.Trim().ToLowerInvariant());
        if (parts.Count == 1 && parts[0] == "normal") return true;
        if (parts.Count is < 1 or > 2 || !HtmlRenderCssValues.TryNumber(parts[0], out double size)
            || size < 1D || size > MaximumLines) return false;
        int sink = (int)Math.Floor(size);
        if (parts.Count == 2) {
            if (parts[1] == "raise") sink = 1;
            else if (parts[1] != "drop" && (!int.TryParse(parts[1], NumberStyles.None, CultureInfo.InvariantCulture, out sink)
                || sink < 1 || sink > MaximumLines)) return false;
        }
        letter = new HtmlInitialLetter(size, sink);
        return true;
    }
}
