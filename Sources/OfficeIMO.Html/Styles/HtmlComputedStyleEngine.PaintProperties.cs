namespace OfficeIMO.Html;

public static partial class HtmlComputedStyleEngine {
    private static readonly string[] TextStrokeLonghands = { "-webkit-text-stroke-width", "-webkit-text-stroke-color" };
    private static readonly string[] TextEmphasisLonghands = { "text-emphasis-style", "text-emphasis-color" };
    private static readonly string[] FontSynthesisLonghands = { "font-synthesis-weight", "font-synthesis-style" };
    internal static readonly string[] MaskLonghands = {
        "mask-image", "mask-position", "mask-size", "mask-repeat", "mask-origin", "mask-clip", "mask-composite", "mask-mode"
    };
    internal static readonly string[] CornerShapeLonghands = {
        "corner-top-left-shape", "corner-top-right-shape", "corner-bottom-right-shape", "corner-bottom-left-shape"
    };

    private static readonly HashSet<string> PaintEffectProperties = new(
        TextStrokeLonghands.Concat(TextEmphasisLonghands).Concat(MaskLonghands).Concat(CornerShapeLonghands).Concat(new[] {
            "-webkit-text-stroke", "-webkit-text-fill-color", "paint-order", "text-emphasis", "text-emphasis-position",
            "mask", "corner-shape", "mix-blend-mode", "background-blend-mode", "isolation", "filter", "initial-letter",
            "perspective", "perspective-origin", "transform-style", "backface-visibility", "rotate", "translate"
        }), StringComparer.OrdinalIgnoreCase);

    /// <summary>Whether the property changes how a box or its text is painted, beyond colours and backgrounds.</summary>
    internal static bool IsPaintEffectProperty(string name) => PaintEffectProperties.Contains(name);

    /// <summary>Gets the standard name of a property that browsers also accept under a vendor-prefixed name.</summary>
    internal static string GetCanonicalPropertyName(string name) {
        if (name.Length < 12 || name[0] != '-' || !name.StartsWith("-webkit-", StringComparison.OrdinalIgnoreCase)) return name;
        string standard = name.Substring("-webkit-".Length).ToLowerInvariant();
        return standard is "filter" or "text-emphasis" or "text-emphasis-style" or "text-emphasis-color" or "text-emphasis-position"
            or "mask" or "mask-image" or "mask-position" or "mask-size" or "mask-repeat" or "mask-origin" or "mask-clip"
            or "perspective" or "perspective-origin" or "transform-style" or "backface-visibility" or "initial-letter"
            or "clip-path" or "transform" or "transform-origin" or "opacity" or "box-shadow" or "border-radius"
            or "box-decoration-break" or "shape-outside" ? standard : name;
    }

    private static string[]? GetPaintShorthandLonghands(string propertyName) => propertyName switch {
        "-webkit-text-stroke" => TextStrokeLonghands,
        "text-emphasis" => TextEmphasisLonghands,
        "font-synthesis" => FontSynthesisLonghands,
        "mask" => MaskLonghands,
        "corner-shape" => CornerShapeLonghands,
        _ => null
    };

    /// <summary>Splits a paint shorthand into its longhands. Returns false for an invalid value.</summary>
    private static bool TryExpandPaintShorthand(string propertyName, string value,
        out IReadOnlyList<KeyValuePair<string, string>> longhands) {
        longhands = Array.Empty<KeyValuePair<string, string>>();
        string[]? names = GetPaintShorthandLonghands(propertyName);
        if (names == null) return false;
        string trimmed = value.Trim();
        string[]? values = IsCssWideKeyword(trimmed)
            ? Enumerable.Repeat(trimmed, names.Length).ToArray()
            : propertyName switch {
                "-webkit-text-stroke" => ExpandTextStroke(trimmed),
                "text-emphasis" => ExpandTextEmphasis(trimmed),
                "font-synthesis" => ExpandFontSynthesis(trimmed),
                "mask" => HtmlCssMaskParser.ExpandShorthand(trimmed),
                _ => HtmlCssCornerShapeParser.ExpandShorthand(trimmed)
            };
        if (values == null) return false;
        longhands = names.Select((name, index) => new KeyValuePair<string, string>(name, values[index])).ToArray();
        return true;
    }

    private static string[]? ExpandTextStroke(string value) {
        string? width = null, color = null;
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(value)) {
            if (width == null && IsLineWidthSyntax(token)) width = token;
            else if (color == null && IsColorSyntax(token)) color = token;
            else return null;
        }
        return width == null && color == null ? null : new[] { width ?? "0", color ?? "currentcolor" };
    }

    private static string[]? ExpandTextEmphasis(string value) {
        string? color = null;
        var style = new List<string>();
        foreach (string token in HtmlRenderCssValues.SplitWhitespace(value)) {
            if (color == null && IsColorSyntax(token)) color = token;
            else style.Add(token);
        }
        string mark = style.Count == 0 ? "none" : string.Join(" ", style);
        return style.Count == 0 && color == null || !HtmlCssTextEmphasisParser.IsSupportedStyle(mark)
            ? null : new[] { mark, color ?? "currentcolor" };
    }

    // Synthesized small capitals and superscripts are not controlled here, but their names keep the declaration valid.
    private static string[]? ExpandFontSynthesis(string value) {
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value.ToLowerInvariant());
        if (tokens.Count == 0 || tokens.Distinct(StringComparer.Ordinal).Count() != tokens.Count
            || tokens.Any(token => token is not ("weight" or "style" or "small-caps" or "position")) && !(tokens.Count == 1 && tokens[0] == "none"))
            return null;
        return new[] { tokens.Contains("weight") ? "auto" : "none", tokens.Contains("style") ? "auto" : "none" };
    }

    private static bool IsColorSyntax(string value) =>
        value.Equals("currentcolor", StringComparison.OrdinalIgnoreCase) || HtmlRenderCssValues.TryColor(value, out _);

    private static bool IsLineWidthSyntax(string value) =>
        IsKnownKeyword(value, "thin", "medium", "thick") || IsNonNegativeCssLength(value.ToLowerInvariant());

    /// <summary>Validates the paint properties of this file; null when <paramref name="propertyName"/> is another property.</summary>
    private static bool? IsSupportedPaintDeclarationValue(string propertyName, string value) {
        string normalized = value.Trim().ToLowerInvariant();
        switch (propertyName) {
            case "-webkit-text-stroke":
            case "text-emphasis":
            case "font-synthesis":
            case "mask":
            case "corner-shape":
                return TryExpandPaintShorthand(propertyName, value, out _);
            case "-webkit-text-stroke-width":
                return IsLineWidthSyntax(value.Trim());
            case "-webkit-text-stroke-color":
            case "-webkit-text-fill-color":
            case "text-emphasis-color":
                return IsColorSyntax(value.Trim());
            case "font-synthesis-weight":
            case "font-synthesis-style":
                return IsKnownKeyword(normalized, "auto", "none");
            case "paint-order":
                return normalized == "normal"
                    || HtmlRenderCssValues.SplitWhitespace(normalized) is { Count: > 0 and <= 3 } order
                        && order.All(token => token is "fill" or "stroke" or "markers")
                        && order.Distinct(StringComparer.Ordinal).Count() == order.Count;
            case "color-scheme":
                return HtmlRenderCssValues.SplitWhitespace(normalized).Count > 0;
            case "text-emphasis-style":
                return HtmlCssTextEmphasisParser.IsSupportedStyle(value.Trim());
            case "text-emphasis-position":
                return HtmlCssTextEmphasisParser.IsSupportedPosition(normalized);
            case "mask-image":
            case "mask-position":
            case "mask-size":
            case "mask-repeat":
            case "mask-origin":
            case "mask-clip":
            case "mask-composite":
            case "mask-mode":
                return HtmlCssMaskParser.IsSupportedLonghand(propertyName, value);
            case "mix-blend-mode":
                return HtmlCssBlendModeParser.TryParse(normalized, out _);
            case "background-blend-mode":
                return HtmlCssBlendModeParser.TryParseList(normalized, out _);
            case "isolation":
                return IsKnownKeyword(normalized, "auto", "isolate");
            case "filter":
                return HtmlCssFilterParser.IsSupportedSyntax(value);
            case "corner-top-left-shape":
            case "corner-top-right-shape":
            case "corner-bottom-right-shape":
            case "corner-bottom-left-shape":
                return HtmlCssCornerShapeParser.TryParse(normalized, out _);
            case "initial-letter":
                return HtmlCssInitialLetterParser.TryParse(normalized, out _);
            case "perspective":
                return normalized == "none" || IsNonNegativeCssLength(normalized);
            case "perspective-origin":
                return HtmlCssTransformParser.IsSupportedOriginSyntax(normalized);
            case "transform-style":
                return IsKnownKeyword(normalized, "flat", "preserve-3d");
            case "backface-visibility":
                return IsKnownKeyword(normalized, "visible", "hidden");
            case "rotate":
                return HtmlCssTransformParser.TryParseIndividualRotate(normalized, out _);
            case "translate":
                return HtmlCssTransformParser.TryParseIndividualTranslate(normalized, out _);
            default:
                return null;
        }
    }
}
