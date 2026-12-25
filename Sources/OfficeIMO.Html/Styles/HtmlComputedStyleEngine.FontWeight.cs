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
}
