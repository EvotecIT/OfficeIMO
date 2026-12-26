using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    /// <summary>Makes a relative weight absolute and returns the keyword it came from, or null for any other weight.</summary>
    private static string? ResolveRelativeComputedFontWeight(
        IDictionary<string, string> properties,
        IReadOnlyDictionary<string, string>? parentProperties) {
        if (!properties.TryGetValue("font-weight", out string? value)) return null;
        value = value.Trim();
        if (!(string.Equals(value, "bolder", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "lighter", StringComparison.OrdinalIgnoreCase))) return null;

        // Relative keywords become an absolute computed value before descendants
        // inherit it or the inline SVG adapter projects it into a new reader.
        properties["font-weight"] = ResolveRelativeFontWeight(value, parentProperties);
        return value;
    }

    internal static string ResolveRelativeFontWeight(string keyword, IReadOnlyDictionary<string, string>? parentProperties) {
        int inheritedWeight = parentProperties != null && parentProperties.TryGetValue("font-weight", out string? parentWeight)
            && OfficeFontFaceCssParser.TryWeight(parentWeight, 400, out int parsedWeight) ? parsedWeight : 400;
        return OfficeFontFaceCssParser.TryWeight(keyword, inheritedWeight, out int weight)
            ? weight.ToString(CultureInfo.InvariantCulture)
            : keyword;
    }

    /// <summary>Makes a relative stretch absolute and returns the keyword it came from, or null for any other stretch.</summary>
    private static string? ResolveRelativeComputedFontStretch(
        IDictionary<string, string> properties,
        IReadOnlyDictionary<string, string>? parentProperties) {
        if (!properties.TryGetValue("font-stretch", out string? value)) return null;
        value = value.Trim();
        if (!(string.Equals(value, "wider", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "narrower", StringComparison.OrdinalIgnoreCase))) return null;
        properties["font-stretch"] = ResolveRelativeFontStretch(value, parentProperties);
        return value;
    }

    internal static string ResolveRelativeFontStretch(string keyword, IReadOnlyDictionary<string, string>? parentProperties) {
        double inheritedStretch = parentProperties != null && parentProperties.TryGetValue("font-stretch", out string? parentStretch)
            && OfficeFontFaceCssParser.TryStretch(parentStretch, 100D, out double parsedStretch) ? parsedStretch : 100D;
        return OfficeFontFaceCssParser.TryStretch(keyword, inheritedStretch, out double stretch)
            ? stretch.ToString(CultureInfo.InvariantCulture) + "%"
            : keyword;
    }
}

/// <summary>Relative font keywords kept so a style can be resolved again under another parent.</summary>
internal readonly struct HtmlRelativeFontKeywords {
    internal HtmlRelativeFontKeywords(string? weight, string? stretch) {
        Weight = weight;
        Stretch = stretch;
    }

    internal string? Weight { get; }
    internal string? Stretch { get; }
}
