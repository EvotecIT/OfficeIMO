namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private static readonly string[] PhysicalBoxSides = { "top", "right", "bottom", "left" };

    private static readonly string[] CascadeShorthands = {
        "margin", "padding", "border", "border-width", "border-style", "border-color",
        "border-top", "border-right", "border-bottom", "border-left", "text-decoration"
    };
    private static readonly string[] InsetLonghands = PhysicalBoxSides;
    private static readonly string[] MarginLonghands = { "margin-top", "margin-right", "margin-bottom", "margin-left" };
    private static readonly string[] PaddingLonghands = { "padding-top", "padding-right", "padding-bottom", "padding-left" };
    private static readonly string[] BorderWidthLonghands = { "border-top-width", "border-right-width", "border-bottom-width", "border-left-width" };
    private static readonly string[] BorderStyleLonghands = { "border-top-style", "border-right-style", "border-bottom-style", "border-left-style" };
    private static readonly string[] BorderColorLonghands = { "border-top-color", "border-right-color", "border-bottom-color", "border-left-color" };

    private static bool TryExpandCascadeShorthand(
        string propertyName,
        string value,
        out IReadOnlyList<KeyValuePair<string, string>> longhands) {
        string normalizedName = propertyName.Trim().ToLowerInvariant();
        if (normalizedName == "background") return TryExpandBackgroundShorthand(value, out longhands);
        if (normalizedName == "font") return TryExpandFontShorthand(value, out longhands);
        if (normalizedName == "text-decoration") return TryExpandTextDecorationShorthand(value, out longhands);
        if (GetPaintShorthandLonghands(normalizedName) != null) return TryExpandPaintShorthand(normalizedName, value, out longhands);
        if (normalizedName is "gap" or "grid-gap") return TryExpandGapShorthand(value, out longhands);
        if (normalizedName is "grid-row-gap" or "grid-column-gap") {
            // Older names of the same properties.
            longhands = new[] { new KeyValuePair<string, string>(normalizedName.Substring("grid-".Length), value) };
            return true;
        }
        if (normalizedName is "grid-template" or "grid") return TryExpandGridTemplateShorthand(normalizedName, value, out longhands);
        if (normalizedName is "place-items" or "place-self" or "place-content") return TryExpandAlignmentShorthand(normalizedName, value, out longhands);
        if (normalizedName is "grid-column" or "grid-row" or "grid-area") return TryExpandGridShorthand(normalizedName, value, out longhands);
        if (normalizedName is "border" or "border-top" or "border-right" or "border-bottom" or "border-left") {
            string width, style, color;
            if (IsCssWideKeyword(value.Trim())) {
                width = style = color = value;
            } else if (!HtmlCssBoxStrokeParser.TryParseBorderComponents(value, out width, out style, out color)) {
                longhands = Array.Empty<KeyValuePair<string, string>>();
                return false;
            }
            if (normalizedName != "border") {
                longhands = new[] {
                    new KeyValuePair<string, string>(normalizedName + "-width", width),
                    new KeyValuePair<string, string>(normalizedName + "-style", style),
                    new KeyValuePair<string, string>(normalizedName + "-color", color)
                };
                return true;
            }
            var border = new KeyValuePair<string, string>[12];
            for (int index = 0; index < 4; index++) {
                border[index * 3] = new KeyValuePair<string, string>(BorderWidthLonghands[index], width);
                border[index * 3 + 1] = new KeyValuePair<string, string>(BorderStyleLonghands[index], style);
                border[index * 3 + 2] = new KeyValuePair<string, string>(BorderColorLonghands[index], color);
            }
            longhands = border;
            return true;
        }
        string[] names;
        switch (normalizedName) {
            case "inset": names = InsetLonghands; break;
            case "margin": names = MarginLonghands; break;
            case "padding": names = PaddingLonghands; break;
            case "border-width": names = BorderWidthLonghands; break;
            case "border-style": names = BorderStyleLonghands; break;
            case "border-color": names = BorderColorLonghands; break;
            default:
                longhands = Array.Empty<KeyValuePair<string, string>>();
                return false;
        }

        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count < 1 || tokens.Count > 4) {
            longhands = Array.Empty<KeyValuePair<string, string>>();
            return false;
        }
        longhands = new[] {
            new KeyValuePair<string, string>(names[0], tokens[0]),
            new KeyValuePair<string, string>(names[1], tokens.Count > 1 ? tokens[1] : tokens[0]),
            new KeyValuePair<string, string>(names[2], tokens.Count > 2 ? tokens[2] : tokens[0]),
            new KeyValuePair<string, string>(names[3], tokens.Count > 3 ? tokens[3] : tokens.Count > 1 ? tokens[1] : tokens[0])
        };
        return true;
    }
    private static bool IsSupportedBorderDeclarationSyntax(string propertyName, string value) {
        string name = propertyName.ToLowerInvariant();
        if (name is "border" or "border-top" or "border-right" or "border-bottom" or "border-left") {
            return HtmlCssBoxStrokeParser.IsSupportedBorderSyntax(value);
        }
        if (name == "border-width") return HtmlCssBoxStrokeParser.IsSupportedWidthSyntax(value);
        if (name == "border-style") return HtmlCssBoxStrokeParser.IsSupportedStyleSyntax(value);
        if (name == "border-color") return HtmlCssBoxStrokeParser.IsSupportedColorSyntax(value);
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count != 1) return false;
        if (name.EndsWith("-width", StringComparison.Ordinal)) return tokens.All(HtmlCssBoxStrokeParser.IsSupportedSideWidthSyntax);
        if (name.EndsWith("-style", StringComparison.Ordinal)) return tokens.All(HtmlCssBoxStrokeParser.IsSupportedSideStyleSyntax);
        return tokens.All(HtmlCssBoxStrokeParser.IsSupportedBorderColorSyntax);
    }

    private static void ExpandResolvedCascadeShorthands(
        Dictionary<string, string> properties,
        Dictionary<string, HtmlCssCascadePriority> priorities,
        ISet<string> inherited,
        ISet<string> reset,
        ISet<string> specified) {

        foreach (string shorthand in CascadeShorthands) {
            // CSS-wide inheritance copies each computed longhand independently.
            // The parent's retained shorthand can precede later longhand overrides.
            if (inherited.Contains(shorthand)) continue;
            if (!properties.TryGetValue(shorthand, out string? value)
                || !TryExpandCascadeShorthand(shorthand, value, out IReadOnlyList<KeyValuePair<string, string>> longhands)) {
                continue;
            }

            foreach (KeyValuePair<string, string> longhand in longhands) {
                // A missing value can still have a winning cascade priority:
                // CSS-wide keywords such as `initial` reset the longhand.
                if (priorities.TryGetValue(longhand.Key, out HtmlCssCascadePriority existing)
                    && (!priorities.TryGetValue(shorthand, out HtmlCssCascadePriority candidate)
                        || !candidate.OutranksOrEquals(existing))) {
                    continue;
                }

                properties[longhand.Key] = longhand.Value;
                if (priorities.TryGetValue(shorthand, out HtmlCssCascadePriority priority)) priorities[longhand.Key] = priority;
                if (inherited.Contains(shorthand)) inherited.Add(longhand.Key); else inherited.Remove(longhand.Key);
                if (specified.Contains(shorthand)) specified.Add(longhand.Key); else specified.Remove(longhand.Key);
                reset.Remove(longhand.Key);
            }
        }
    }
}
