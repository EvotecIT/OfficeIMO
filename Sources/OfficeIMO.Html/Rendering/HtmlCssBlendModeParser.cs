using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal static class HtmlCssBlendModeParser {
    internal static bool TryParse(string value, out OfficeBlendMode mode) {
        OfficeBlendMode? parsed = value.Trim().ToLowerInvariant() switch {
            "normal" => OfficeBlendMode.Normal,
            "multiply" => OfficeBlendMode.Multiply,
            "screen" => OfficeBlendMode.Screen,
            "overlay" => OfficeBlendMode.Overlay,
            "darken" => OfficeBlendMode.Darken,
            "lighten" => OfficeBlendMode.Lighten,
            "color-dodge" => OfficeBlendMode.ColorDodge,
            "color-burn" => OfficeBlendMode.ColorBurn,
            "hard-light" => OfficeBlendMode.HardLight,
            "soft-light" => OfficeBlendMode.SoftLight,
            "difference" => OfficeBlendMode.Difference,
            "exclusion" => OfficeBlendMode.Exclusion,
            "hue" => OfficeBlendMode.Hue,
            "saturation" => OfficeBlendMode.Saturation,
            "color" => OfficeBlendMode.Color,
            "luminosity" => OfficeBlendMode.Luminosity,
            _ => null
        };
        mode = parsed ?? OfficeBlendMode.Normal;
        return parsed.HasValue;
    }

    internal static bool TryParseList(string value, out IReadOnlyList<OfficeBlendMode> modes) {
        modes = Array.Empty<OfficeBlendMode>();
        var parsed = new List<OfficeBlendMode>();
        foreach (string item in HtmlRenderCssValues.SplitTopLevelCommas(value)) {
            if (!TryParse(item, out OfficeBlendMode mode)) return false;
            parsed.Add(mode);
        }
        modes = parsed;
        return parsed.Count > 0;
    }
}
