using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal static partial class HtmlCssBoxStrokeParser {
    private static readonly string[] SideNames = { "top", "right", "bottom", "left" };
    private static readonly string[] SideProperties = SideNames.SelectMany(side => new[] {
        "border-" + side,
        "border-" + side + "-width",
        "border-" + side + "-style",
        "border-" + side + "-color"
    }).ToArray();

    internal static bool HasBorderDeclaration(HtmlComputedStyle computed) =>
        computed.GetValue("border").Length > 0
        || computed.GetValue("border-width").Length > 0
        || computed.GetValue("border-style").Length > 0
        || computed.GetValue("border-color").Length > 0
        || SideProperties.Any(property => computed.GetValue(property).Length > 0);

    internal static bool TryParseBorder(
        HtmlComputedStyle computed,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        OfficeColor currentColor,
        out HtmlRenderBorderEdges borders,
        out string detail,
        double characterAdvance = double.NaN, bool uprightVerticalText = false) =>
        TryParseBorder(computed, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, double.NaN, double.NaN, currentColor, out borders, out detail, characterAdvance, uprightVerticalText);

    internal static bool TryParseBorder(
        HtmlComputedStyle computed,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        double containerWidth,
        double containerHeight,
        OfficeColor currentColor,
        out HtmlRenderBorderEdges borders,
        out string detail,
        double characterAdvance = double.NaN, bool uprightVerticalText = false) {
        string shorthand = computed.GetValue("border").Trim();
        string widthValue = computed.GetValue("border-width").Trim();
        string styleValue = computed.GetValue("border-style").Trim();
        string colorValue = computed.GetValue("border-color").Trim();

        borders = HtmlRenderBorderEdges.Uniform(0D, "none", currentColor);
        detail = string.Empty;
        bool declared = shorthand.Length > 0 || widthValue.Length > 0 || styleValue.Length > 0 || colorValue.Length > 0
            || SideProperties.Any(property => computed.GetValue(property).Length > 0);
        if (!declared) {
            return true;
        }
        var sides = new HtmlRenderBorderSide[4];
        for (int index = 0; index < sides.Length; index++) sides[index] = new HtmlRenderBorderSide(3D, "none", currentColor);
        var widthSources = new string[4];
        var styleSources = new string[4];
        var colorSources = new string[4];
        if (shorthand.Length > 0) {
            double width = 3D;
            string style = "none";
            OfficeColor color = currentColor;
            if (!TryParseStrokeShorthand(shorthand, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, currentColor, ref width, ref style, ref color, characterAdvance, uprightVerticalText)) {
                detail = "border=" + shorthand;
                return false;
            }
            for (int index = 0; index < sides.Length; index++) {
                sides[index] = new HtmlRenderBorderSide(width, style, color);
                widthSources[index] = "border";
                styleSources[index] = "border";
                colorSources[index] = "border";
            }
        }
        if (widthValue.Length > 0) {
            if (!TryParseWidths(widthValue, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, out double[] widths, characterAdvance, uprightVerticalText)) {
                detail = "border-width=" + widthValue;
                return false;
            }
            for (int index = 0; index < sides.Length; index++) {
                if (!CanOverride(computed, "border-width", widthSources[index])) continue;
                sides[index] = sides[index].WithWidth(widths[index]);
                widthSources[index] = "border-width";
            }
        }
        if (styleValue.Length > 0) {
            if (!TryParseStyles(styleValue, out string[] styles)) {
                detail = "border-style=" + styleValue;
                return false;
            }
            for (int index = 0; index < sides.Length; index++) {
                if (!CanOverride(computed, "border-style", styleSources[index])) continue;
                sides[index] = sides[index].WithStyle(styles[index]);
                styleSources[index] = "border-style";
            }
        }
        if (colorValue.Length > 0) {
            if (!TryParseColors(colorValue, currentColor, out OfficeColor[] colors)) {
                detail = "border-color=" + colorValue;
                return false;
            }
            for (int index = 0; index < sides.Length; index++) {
                if (!CanOverride(computed, "border-color", colorSources[index])) continue;
                sides[index] = sides[index].WithColor(colors[index]);
                colorSources[index] = "border-color";
            }
        }

        for (int index = 0; index < SideNames.Length; index++) {
            string prefix = SideProperties[index * 4];
            string sideShorthand = computed.GetValue(prefix).Trim();
            if (sideShorthand.Length > 0) {
                double width = 3D;
                string style = "none";
                OfficeColor color = currentColor;
                if (!TryParseStrokeShorthand(sideShorthand, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, currentColor, ref width, ref style, ref color, characterAdvance, uprightVerticalText)) {
                    detail = prefix + "=" + sideShorthand;
                    return false;
                }
                if (CanOverride(computed, prefix, widthSources[index])) {
                    sides[index] = sides[index].WithWidth(width);
                    widthSources[index] = prefix;
                }
                if (CanOverride(computed, prefix, styleSources[index])) {
                    sides[index] = sides[index].WithStyle(style);
                    styleSources[index] = prefix;
                }
                if (CanOverride(computed, prefix, colorSources[index])) {
                    sides[index] = sides[index].WithColor(color);
                    colorSources[index] = prefix;
                }
            }

            string sideWidth = computed.GetValue(SideProperties[index * 4 + 1]).Trim();
            if (sideWidth.Length > 0) {
                if (sideWidth.Equals("initial", StringComparison.OrdinalIgnoreCase)) sideWidth = "medium";
                if (!TryStrokeWidth(sideWidth, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, out double width, characterAdvance, uprightVerticalText)) {
                    detail = prefix + "-width=" + sideWidth;
                    return false;
                }
                string property = SideProperties[index * 4 + 1];
                if (CanOverride(computed, property, widthSources[index])) {
                    sides[index] = sides[index].WithWidth(width);
                    widthSources[index] = property;
                }
            } else if (computed.IsResetValue(SideProperties[index * 4 + 1])
                && CanOverride(computed, SideProperties[index * 4 + 1], widthSources[index])) {
                sides[index] = sides[index].WithWidth(3D);
                widthSources[index] = SideProperties[index * 4 + 1];
            }

            string sideStyle = computed.GetValue(SideProperties[index * 4 + 2]).Trim();
            if (sideStyle.Length > 0) {
                if (sideStyle.Equals("initial", StringComparison.OrdinalIgnoreCase)) sideStyle = "none";
                if (!TryStrokeStyle(sideStyle, out string parsedStyle)) {
                    detail = prefix + "-style=" + sideStyle;
                    return false;
                }
                string property = SideProperties[index * 4 + 2];
                if (CanOverride(computed, property, styleSources[index])) {
                    sides[index] = sides[index].WithStyle(parsedStyle);
                    styleSources[index] = property;
                }
            } else if (computed.IsResetValue(SideProperties[index * 4 + 2])
                && CanOverride(computed, SideProperties[index * 4 + 2], styleSources[index])) {
                sides[index] = sides[index].WithStyle("none");
                styleSources[index] = SideProperties[index * 4 + 2];
            }

            string sideColor = computed.GetValue(SideProperties[index * 4 + 3]).Trim();
            if (sideColor.Length > 0) {
                if (sideColor.Equals("initial", StringComparison.OrdinalIgnoreCase)) sideColor = "currentcolor";
                if (!TryStrokeColor(sideColor, currentColor, out OfficeColor parsedColor)) {
                    detail = prefix + "-color=" + sideColor;
                    return false;
                }
                string property = SideProperties[index * 4 + 3];
                if (CanOverride(computed, property, colorSources[index])) {
                    sides[index] = sides[index].WithColor(parsedColor);
                    colorSources[index] = property;
                }
            } else if (computed.IsResetValue(SideProperties[index * 4 + 3])
                && CanOverride(computed, SideProperties[index * 4 + 3], colorSources[index])) {
                sides[index] = sides[index].WithColor(currentColor);
                colorSources[index] = SideProperties[index * 4 + 3];
            }
        }

        borders = new HtmlRenderBorderEdges(sides[0], sides[1], sides[2], sides[3]);
        return true;
    }

    private static bool CanOverride(HtmlComputedStyle computed, string candidateProperty, string? existingProperty) =>
        string.IsNullOrEmpty(existingProperty) || computed.ShouldOverride(candidateProperty, existingProperty!);

    internal static bool TryParseOutline(
        HtmlComputedStyle computed,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        OfficeColor currentColor,
        out double width,
        out string style,
        out OfficeColor color,
        out bool invertColor,
        out double offset,
        out string detail,
        double characterAdvance = double.NaN, bool uprightVerticalText = false) {
        string shorthand = computed.GetValue("outline").Trim();
        string widthValue = computed.GetValue("outline-width").Trim();
        string styleValue = computed.GetValue("outline-style").Trim();
        string colorValue = computed.GetValue("outline-color").Trim();
        string offsetValue = computed.GetValue("outline-offset").Trim();
        width = 3D;
        style = "none";
        color = currentColor;
        invertColor = false;
        offset = 0D;
        detail = string.Empty;
        bool declared = shorthand.Length > 0 || widthValue.Length > 0 || styleValue.Length > 0 || colorValue.Length > 0 || offsetValue.Length > 0;
        if (!declared) {
            width = 0D;
            return true;
        }
        if (shorthand.Length > 0) {
            shorthand = ReplaceOutlineInvertColor(shorthand, ref invertColor);
        }
        if (shorthand.Length > 0 && !TryParseStrokeShorthand(shorthand, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, currentColor, ref width, ref style, ref color, characterAdvance, uprightVerticalText)) {
            width = 0D;
            detail = "outline=" + shorthand;
            return false;
        }
        if (widthValue.Length > 0 && !TryStrokeWidth(widthValue, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, out width, characterAdvance, uprightVerticalText)) {
            width = 0D;
            detail = "outline-width=" + widthValue;
            return false;
        }
        if (styleValue.Length > 0 && !TryStrokeStyle(styleValue, out style)) {
            width = 0D;
            detail = "outline-style=" + styleValue;
            return false;
        }
        if (string.Equals(colorValue, "invert", StringComparison.OrdinalIgnoreCase)) {
            color = currentColor;
            invertColor = true;
        } else if (colorValue.Length > 0 && !TryStrokeColor(colorValue, currentColor, out color)) {
            width = 0D;
            detail = "outline-color=" + colorValue;
            return false;
        }
        if (offsetValue.Length > 0
            && (offsetValue.EndsWith("%", StringComparison.Ordinal)
                || !HtmlRenderCssValues.TryLength(offsetValue, reference, fontSize, rootFontSize, viewportWidth, viewportHeight,
                    double.NaN, double.NaN, out offset, characterAdvance, uprightVerticalText))) {
            width = 0D;
            detail = "outline-offset=" + offsetValue;
            return false;
        }
        if (style == "none" || style == "hidden") width = 0D;
        return true;
    }

    internal static bool IsSupportedBorderSyntax(string value) =>
        TryParseBorderComponents(value, out _, out _, out _);

    internal static bool TryParseBorderComponents(string value, out string width, out string style, out string color) {
        width = "medium";
        style = "none";
        color = "currentcolor";
        bool widthSet = false;
        bool styleSet = false;
        bool colorSet = false;
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count < 1 || tokens.Count > 3) return false;
        foreach (string token in tokens) {
            if (!widthSet && IsSupportedSideWidthSyntax(token)) {
                width = token;
                widthSet = true;
            } else if (!styleSet && IsSupportedSideStyleSyntax(token)) {
                style = token;
                styleSet = true;
            } else if (!colorSet && IsSupportedBorderColorSyntax(token)) {
                color = token;
                colorSet = true;
            } else {
                return false;
            }
        }
        return true;
    }

    internal static bool IsSupportedOutlineSyntax(string value) {
        bool invert = false;
        return IsSupportedBorderSyntax(ReplaceOutlineInvertColor(value, ref invert));
    }
    internal static bool IsSupportedWidthSyntax(string value) {
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        return tokens.Count >= 1 && tokens.Count <= 4 && tokens.All(IsSupportedSideWidthSyntax);
    }
    internal static bool IsSupportedStyleSyntax(string value) => TryParseStyles(value, out _);
    internal static bool IsSupportedColorSyntax(string value) => TryParseColors(value, OfficeColor.Black, out _);
    internal static bool IsSupportedSideWidthSyntax(string value) {
        string normalized = value.Trim().ToLowerInvariant();
        if (normalized is "thin" or "medium" or "thick") return true;
        // Math is syntax-checked here; its sign depends on the actual font,
        // viewport and container context used later by the paint parser.
        return HtmlRenderCssValues.HasExplicitLengthSyntax(normalized, allowPercentage: false, allowUnitlessZero: true)
            && HtmlRenderCssValues.TryLength(normalized, 100D, 16D, 16D, 100D, 100D, out double width)
            && (normalized.IndexOf('(') >= 0 || width >= 0D);
    }
    internal static bool IsSupportedSideStyleSyntax(string value) => TryStrokeStyle(value, out _);
    internal static bool IsSupportedSideColorSyntax(string value) =>
        string.Equals(value.Trim(), "invert", StringComparison.OrdinalIgnoreCase)
        || TryStrokeColor(value, OfficeColor.Black, out _);
    internal static bool IsSupportedBorderColorSyntax(string value) => TryStrokeColor(value, OfficeColor.Black, out _);

    private static string ReplaceOutlineInvertColor(string value, ref bool invertColor) {
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (!tokens.Any(token => string.Equals(token, "invert", StringComparison.OrdinalIgnoreCase))) return value;
        invertColor = true;
        return string.Join(" ", tokens.Select(token =>
            string.Equals(token, "invert", StringComparison.OrdinalIgnoreCase) ? "currentcolor" : token));
    }

    private static bool TryParseStrokeShorthand(
        string value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        OfficeColor currentColor,
        ref double width,
        ref string style,
        ref OfficeColor color,
        double characterAdvance = double.NaN, bool uprightVerticalText = false) =>
        TryParseStrokeShorthand(value, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, double.NaN, double.NaN, currentColor, ref width, ref style, ref color, characterAdvance, uprightVerticalText);

    private static bool TryParseStrokeShorthand(
        string value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        double containerWidth,
        double containerHeight,
        OfficeColor currentColor,
        ref double width,
        ref string style,
        ref OfficeColor color,
        double characterAdvance = double.NaN, bool uprightVerticalText = false) {
        bool widthSet = false;
        bool styleSet = false;
        bool colorSet = false;
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value.Trim().ToLowerInvariant());
        if (tokens.Count < 1 || tokens.Count > 3) return false;
        foreach (string token in tokens) {
            if (!widthSet && TryStrokeWidth(token, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, out double parsedWidth, characterAdvance, uprightVerticalText)) {
                width = parsedWidth;
                widthSet = true;
            } else if (!styleSet && TryStrokeStyle(token, out string parsedStyle)) {
                style = parsedStyle;
                styleSet = true;
            } else if (!colorSet && TryStrokeColor(token, currentColor, out OfficeColor parsedColor)) {
                color = parsedColor;
                colorSet = true;
            } else {
                return false;
            }
        }
        return true;
    }

    private static bool TryParseWidths(string value, double reference, double fontSize, double rootFontSize, double viewportWidth, double viewportHeight, out double[] widths, double characterAdvance = double.NaN, bool uprightVerticalText = false) =>
        TryParseWidths(value, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, double.NaN, double.NaN, out widths, characterAdvance, uprightVerticalText);

    private static bool TryParseWidths(string value, double reference, double fontSize, double rootFontSize, double viewportWidth, double viewportHeight, double containerWidth, double containerHeight, out double[] widths, double characterAdvance = double.NaN, bool uprightVerticalText = false) {
        widths = new double[4];
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count < 1 || tokens.Count > 4) return false;
        var parsed = new double[tokens.Count];
        for (int index = 0; index < tokens.Count; index++)
            if (!TryStrokeWidth(tokens[index], reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, out parsed[index], characterAdvance, uprightVerticalText)) return false;
        ExpandFour(parsed, widths);
        return true;
    }

    private static bool TryParseStyles(string value, out string[] styles) {
        styles = new string[4];
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count < 1 || tokens.Count > 4) return false;
        var parsed = new string[tokens.Count];
        for (int index = 0; index < tokens.Count; index++)
            if (!TryStrokeStyle(tokens[index], out parsed[index])) return false;
        ExpandFour(parsed, styles);
        return true;
    }

    private static bool TryParseColors(string value, OfficeColor currentColor, out OfficeColor[] colors) {
        colors = new OfficeColor[4];
        IReadOnlyList<string> tokens = HtmlRenderCssValues.SplitWhitespace(value);
        if (tokens.Count < 1 || tokens.Count > 4) return false;
        var parsed = new OfficeColor[tokens.Count];
        for (int index = 0; index < tokens.Count; index++)
            if (!TryStrokeColor(tokens[index], currentColor, out parsed[index])) return false;
        ExpandFour(parsed, colors);
        return true;
    }

    private static void ExpandFour<T>(IReadOnlyList<T> source, T[] target) {
        target[0] = source[0];
        target[1] = source.Count > 1 ? source[1] : source[0];
        target[2] = source.Count > 2 ? source[2] : source[0];
        target[3] = source.Count > 3 ? source[3] : target[1];
    }

    private static bool TryStrokeWidth(string value, double reference, double fontSize, double rootFontSize, double viewportWidth, double viewportHeight, out double width, double characterAdvance = double.NaN, bool uprightVerticalText = false) =>
        TryStrokeWidth(value, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, double.NaN, double.NaN, out width, characterAdvance, uprightVerticalText);

    private static bool TryStrokeWidth(string value, double reference, double fontSize, double rootFontSize, double viewportWidth, double viewportHeight, double containerWidth, double containerHeight, out double width, double characterAdvance = double.NaN, bool uprightVerticalText = false) {
        width = 0D;
        switch (value.Trim().ToLowerInvariant()) {
            case "thin": width = 1D; return true;
            case "medium": width = 3D; return true;
            case "thick": width = 5D; return true;
        }
        if (value.EndsWith("%", StringComparison.Ordinal)
            || !HtmlRenderCssValues.TryLength(value, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, out width, characterAdvance, uprightVerticalText)
            || !(width >= 0D)) return false;
        width = HtmlRenderCssValues.LayoutLength(width);
        // CSS computes line widths in whole pixels: thinner lines become one pixel wide and others lose their fraction.
        width = width is > 0D and < 1D ? 1D : Math.Floor(width + 0.0001D);
        return true;
    }

    private static bool TryStrokeStyle(string value, out string style) {
        style = value.Trim().ToLowerInvariant();
        return style == "none" || style == "hidden" || style == "solid" || style == "dashed" || style == "dotted" || style == "double"
            || style == "groove" || style == "ridge" || style == "inset" || style == "outset";
    }

    private static bool TryStrokeColor(string value, OfficeColor currentColor, out OfficeColor color) {
        if (string.Equals(value.Trim(), "currentcolor", StringComparison.OrdinalIgnoreCase)) {
            color = currentColor;
            return true;
        }
        return HtmlRenderCssValues.TryColor(value, out color);
    }
}
