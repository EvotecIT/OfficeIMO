using System.Globalization;
using OfficeIMO.Drawing;
using OfficeIMO.Html.Css;

namespace OfficeIMO.Html;

internal static class HtmlRenderCssValues {
    /// <summary>
    /// Resolves the used CSS line height for horizontal inline layout. Unitless
    /// multipliers use the rounded font-size basis and truncate to a layout unit;
    /// absolute computed lengths round to the nearest layout unit instead.
    /// </summary>
    internal static double ResolveInlineAlignmentLineHeight(double lineHeight, double fontSize, double? multiplier = null) {
        const double unitsPerPixel = 64D;
        if (multiplier.HasValue) {
            double usedFontSize = Math.Round(fontSize * unitsPerPixel, MidpointRounding.AwayFromZero) / unitsPerPixel;
            return Math.Truncate(usedFontSize * multiplier.Value * unitsPerPixel) / unitsPerPixel;
        }
        return Math.Round(lineHeight * unitsPerPixel, MidpointRounding.AwayFromZero) / unitsPerPixel;
    }

    internal static bool TryResolveFontSizeKeyword(
        string? value,
        double inheritedFontSize,
        double mediumFontSize,
        out double result) {
        string normalized = (value ?? string.Empty).Trim().ToLowerInvariant();
        result = normalized switch {
            "xx-small" => mediumFontSize * 0.6D,
            "x-small" => mediumFontSize * 0.75D,
            "small" => mediumFontSize * 0.89D,
            "medium" => mediumFontSize,
            "large" => mediumFontSize * 1.2D,
            "x-large" => mediumFontSize * 1.5D,
            "xx-large" => mediumFontSize * 2D,
            "xxx-large" => mediumFontSize * 3D,
            "smaller" => inheritedFontSize / 1.2D,
            "larger" => inheritedFontSize * 1.2D,
            _ => 0D
        };
        return result > 0D;
    }

    // Far above what the output formats limit on their own, and low enough that sums of lengths stay finite.
    private const double MaximumLayoutLength = 1e12D;

    /// <summary>Limits a length that the layout adds to others.</summary>
    internal static double LayoutLength(double value) => Math.Max(-MaximumLayoutLength, Math.Min(MaximumLayoutLength, value));

    internal static bool TryLength(string? value, double reference, double fontSize, double rootFontSize, out double result, double characterAdvance = double.NaN) {
        return TryLength(value, reference, fontSize, rootFontSize, double.NaN, double.NaN, out result, characterAdvance);
    }

    internal static bool TryLength(
        string? value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        out double result, double characterAdvance = double.NaN) {
        return TryLength(value, reference, fontSize, rootFontSize, viewportWidth, viewportHeight, double.NaN, double.NaN, out result, characterAdvance);
    }

    internal static bool TryLength(
        string? value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        double containerWidth,
        double containerHeight,
        out double result,
        double characterAdvance = double.NaN, bool uprightVerticalText = false) {
        return TryLength(value, reference, fontSize, rootFontSize, viewportWidth, viewportHeight,
            containerWidth, containerHeight, out result, out _, characterAdvance, uprightVerticalText);
    }

    internal static bool TryLength(
        string? value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        double containerWidth,
        double containerHeight,
        out double result,
        out bool isCalculated,
        double characterAdvance = double.NaN, bool uprightVerticalText = false,
        HtmlRenderLengthExpressionCache? expressionCache = null) {
        result = 0D;
        isCalculated = false;
        // Common non-length defaults need no numeric resolution context. Other
        // tokens still go through the authoritative bounded CSS math parser.
        if (string.IsNullOrWhiteSpace(value)
            || string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "none", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "normal", StringComparison.OrdinalIgnoreCase)) return false;
        HtmlCssLengthResolutionContext context = expressionCache?.ResolutionContext ?? new HtmlCssLengthResolutionContext();
        context.PercentageReference = FiniteOrNull(reference);
        context.FontSize = FiniteOrNull(fontSize);
        context.RootFontSize = FiniteOrNull(rootFontSize);
        context.UprightVerticalText = uprightVerticalText;
        context.CharacterAdvance = FiniteOrNull(characterAdvance);
        context.ViewportWidth = FiniteOrNull(viewportWidth);
        context.ViewportHeight = FiniteOrNull(viewportHeight);
        context.ContainerWidth = FiniteOrNull(containerWidth);
        context.ContainerHeight = FiniteOrNull(containerHeight);
        context.ContainerInlineSize = FiniteOrNull(containerWidth);
        context.ContainerBlockSize = FiniteOrNull(containerHeight);
        return TryLength(value, context, out result, out isCalculated, out _, expressionCache);
    }

    /// <summary>Resolves through the existing numeric owner while retaining typed root metadata for font provenance.</summary>
    internal static bool TryLength(
        string? value,
        HtmlCssLengthResolutionContext context,
        out double result,
        out bool isCalculated,
        out HtmlCssMathExpression? expression,
        HtmlRenderLengthExpressionCache? expressionCache = null) {
        result = 0D;
        isCalculated = false;
        expression = null;
        if (string.IsNullOrWhiteSpace(value)) return false;
        try {
            HtmlCssMathParseResult parsed = expressionCache?.Parse(value!)
                ?? HtmlCssMathParser.ParseLengthPercentage(value!);
            if (!parsed.IsParsed) return false;
            expression = parsed.Expression!;
            isCalculated = expression.IsCalculated;
            HtmlCssLengthResolutionResult resolved = HtmlCssMathResolver.ResolveLength(expression, context);
            if (!resolved.IsResolved || !resolved.Value.HasValue) return false;
            result = resolved.Value.Value;
            return true;
        } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssMath) {
            return false;
        } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssTokens) {
            return false;
        }
    }

    private static double? FiniteOrNull(double value) => IsFinite(value) ? value : null;

    internal static bool IsTableInternalAutoMath(string value, double fontSize, double rootFontSize,
        double viewportWidth, double viewportHeight, double? containerWidth, double? containerHeight,
        double characterAdvance, bool uprightVerticalText, HtmlRenderLengthExpressionCache? expressionCache = null) {
        if (string.IsNullOrWhiteSpace(value)
            || string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "none", StringComparison.OrdinalIgnoreCase)
            || string.Equals(value, "normal", StringComparison.OrdinalIgnoreCase)) return false;
        try {
            HtmlCssMathParseResult parsed = expressionCache?.Parse(value) ?? HtmlCssMathParser.ParseLengthPercentage(value);
            if (!parsed.IsParsed || !parsed.Expression!.IsCalculated) return false;
            // Cache only the immutable syntax. Font, viewport and container units
            // must be evaluated again for this table box's own numeric context.
            return HtmlCssMathResolver.MixesPercentageAndNonZeroLength(parsed.Expression!, new HtmlCssLengthResolutionContext {
                FontSize = fontSize, RootFontSize = rootFontSize, ViewportWidth = viewportWidth, ViewportHeight = viewportHeight,
                ContainerWidth = containerWidth, ContainerHeight = containerHeight,
                ContainerInlineSize = containerWidth, ContainerBlockSize = containerHeight,
                CharacterAdvance = characterAdvance, UprightVerticalText = uprightVerticalText
            });
        } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssMath) {
            return false;
        } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssTokens) {
            return false;
        }
    }

    internal static bool HasExplicitLengthSyntax(string? value, bool allowPercentage, bool allowUnitlessZero) {
        if (string.IsNullOrWhiteSpace(value)) return false;

        string normalized = value!.Trim().ToLowerInvariant();
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, NumberStyles.Float, CultureInfo.InvariantCulture, out double number)
            && number == 0D) return allowUnitlessZero;
        if (!allowPercentage && normalized.IndexOf('%') >= 0) return false;
        if (normalized.IndexOf('(') >= 0) return true;

        int unitStart = normalized.Length;
        while (unitStart > 0 && (char.IsLetter(normalized[unitStart - 1]) || normalized[unitStart - 1] == '%')) {
            unitStart--;
        }
        return unitStart > 0 && unitStart < normalized.Length;
    }

    private static bool IsFinite(double value) => !double.IsNaN(value) && !double.IsInfinity(value);

    internal static void ApplyBoxShorthand(string? value, double reference, double fontSize, double rootFontSize, ref double top, ref double right, ref double bottom, ref double left, double characterAdvance = double.NaN) {
        ApplyBoxShorthand(value, reference, fontSize, rootFontSize, double.NaN, double.NaN, ref top, ref right, ref bottom, ref left, characterAdvance);
    }

    internal static void ApplyBoxShorthand(
        string? value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        ref double top,
        ref double right,
        ref double bottom,
        ref double left, double characterAdvance = double.NaN) {
        ApplyBoxShorthand(
            value,
            reference,
            fontSize,
            rootFontSize,
            viewportWidth,
            viewportHeight,
            double.NaN,
            double.NaN,
            ref top,
            ref right,
            ref bottom,
            ref left, characterAdvance);
    }

    internal static void ApplyBoxShorthand(
        string? value,
        double reference,
        double fontSize,
        double rootFontSize,
        double viewportWidth,
        double viewportHeight,
        double containerWidth,
        double containerHeight,
        ref double top,
        ref double right,
        ref double bottom,
        ref double left, double characterAdvance = double.NaN) {
        IReadOnlyList<string> parts = SplitWhitespace(value);
        if (parts.Count == 0 || parts.Count > 4) {
            return;
        }

        var values = new double[parts.Count];
        for (int i = 0; i < parts.Count; i++) {
            if (!TryLength(parts[i], reference, fontSize, rootFontSize, viewportWidth, viewportHeight, containerWidth, containerHeight, out values[i], characterAdvance)) {
                return;
            }
        }

        top = values[0];
        right = parts.Count > 1 ? values[1] : values[0];
        bottom = parts.Count > 2 ? values[2] : values[0];
        left = parts.Count > 3 ? values[3] : right;
    }

    internal static bool TryColor(string? value, out OfficeColor color) {
        color = default;
        if (string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        string normalized = value!.Trim();
        if (string.Equals(normalized, "transparent", StringComparison.OrdinalIgnoreCase)) {
            color = OfficeColor.Transparent;
            return true;
        }

        if (OfficeColor.TryParse(normalized, OfficeColorSyntax.Css, out color) || HtmlSystemColors.TryGet(normalized, out color)) {
            return true;
        }

        IReadOnlyList<string> parts = SplitWhitespace(normalized);
        for (int i = parts.Count - 1; i >= 0; i--) {
            if (OfficeColor.TryParse(parts[i].Trim(',', ';'), OfficeColorSyntax.Css, out color)) {
                return true;
            }
        }

        return false;
    }

    internal static string FontFamilyList(string? value, string fallback) {
        if (string.IsNullOrWhiteSpace(value)) {
            return fallback;
        }

        string normalized = value!.Trim();
        return normalized.Length == 0 ? fallback : normalized;
    }

    /// <summary>Parses a finite plain CSS number.</summary>
    internal static bool TryNumber(string value, out double number) =>
        OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out number)
        && IsFinite(number);

    internal static IReadOnlyList<string> FontFamilyNames(string? value) {
        IReadOnlyList<string> parts = SplitTopLevelCommas(value);
        if (parts.Count == 0) return Array.Empty<string>();

        var families = new List<string>(parts.Count);
        for (int index = 0; index < parts.Count; index++) {
            string family = parts[index].Trim();
            if (family.Length >= 2 &&
                (family[0] == '\'' && family[family.Length - 1] == '\'' ||
                 family[0] == '"' && family[family.Length - 1] == '"')) {
                family = family.Substring(1, family.Length - 2);
            }

            family = HtmlCssEscapeDecoder.Decode(family).Trim();
            if (family.Length > 0) families.Add(family);
        }

        return families.AsReadOnly();
    }

    internal static string? FirstFontFamily(string? value) {
        IReadOnlyList<string> families = FontFamilyNames(value);
        return families.Count == 0 ? null : families[0];
    }

    internal static IReadOnlyDictionary<string, string> ParseInlineStyleDeclarations(string? value) {
        var declarations = new Dictionary<string, string>(HtmlCssPropertyNameComparer.Instance);
        foreach (string declaration in SplitTopLevel(value, ';')) {
            int separator = declaration.IndexOf(':');
            if (separator <= 0) continue;
            string name = TrimmedSubstring(declaration, 0, separator);
            string content = TrimmedSubstring(declaration, separator + 1, declaration.Length);
            if (name.Length > 0 && content.Length > 0) declarations[name] = content;
        }
        return declarations;
    }

    internal static IReadOnlyList<string> SplitWhitespace(string? value) {
        if (string.IsNullOrWhiteSpace(value)) {
            return Array.Empty<string>();
        }

        var parts = new List<string>();
        int start = -1;
        int depth = 0;
        int bracketDepth = 0;
        char quote = '\0';
        string text = value!;
        for (int i = 0; i < text.Length; i++) {
            char current = text[i];
            if (quote != '\0') {
                if (current == quote && (i == 0 || text[i - 1] != '\\')) {
                    quote = '\0';
                }

                continue;
            }

            if (current == '\'' || current == '"') {
                quote = current;
                if (start < 0) start = i;
                continue;
            }

            if (current == '(') depth++;
            if (current == ')' && depth > 0) depth--;
            if (current == '[') bracketDepth++;
            if (current == ']' && bracketDepth > 0) bracketDepth--;
            if (char.IsWhiteSpace(current) && depth == 0 && bracketDepth == 0) {
                if (start >= 0) {
                    parts.Add(text.Substring(start, i - start));
                    start = -1;
                }

                continue;
            }

            if (start < 0) start = i;
        }

        if (start >= 0) {
            parts.Add(text.Substring(start));
        }

        return parts;
    }

    internal static string NormalizeComponentValueWhitespace(string? value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        string text = value!;
        var normalized = new System.Text.StringBuilder(text.Length);
        char quote = '\0';
        bool escaped = false;
        bool pendingWhitespace = false;
        for (int index = 0; index < text.Length; index++) {
            char current = text[index];
            if (quote != '\0') {
                normalized.Append(current);
                if (escaped) {
                    escaped = false;
                } else if (current == '\\') {
                    escaped = true;
                } else if (current == quote) {
                    quote = '\0';
                }
                continue;
            }

            if (current == '\'' || current == '"') {
                if (pendingWhitespace && normalized.Length > 0) normalized.Append(' ');
                pendingWhitespace = false;
                quote = current;
                normalized.Append(current);
                continue;
            }
            if (char.IsWhiteSpace(current)) {
                pendingWhitespace = normalized.Length > 0;
                continue;
            }
            if (pendingWhitespace) normalized.Append(' ');
            pendingWhitespace = false;
            normalized.Append(current);
        }

        return normalized.ToString();
    }

    internal static IReadOnlyList<string> SplitTopLevelCommas(string? value) => SplitTopLevel(value, ',');

    internal static int FindMatchingParenthesis(string text, int openIndex) {
        if (openIndex < 0 || openIndex >= text.Length || text[openIndex] != '(') return -1;

        int depth = 0;
        char quote = '\0';
        for (int index = openIndex; index < text.Length; index++) {
            char current = text[index];
            if (current == '\\') {
                if (HtmlCssEscapeDecoder.TryDecodeEscape(text, index, out _, out int consumedCharacters)) {
                    index += consumedCharacters - 1;
                } else if (index + 1 < text.Length) {
                    index++;
                }
                continue;
            }
            if (quote != '\0') {
                if (current == quote) quote = '\0';
                continue;
            }
            if (current == '\'' || current == '"') {
                quote = current;
            } else if (current == '(') {
                depth++;
            } else if (current == ')' && --depth == 0) {
                return index;
            }
        }

        return -1;
    }

    internal static bool TrySplitTopLevelCommas(string? value, int maximumParts, out IReadOnlyList<string> parts) {
        parts = Array.Empty<string>();
        if (maximumParts <= 0 || string.IsNullOrWhiteSpace(value)) return false;

        var resolved = new List<string>(Math.Min(maximumParts, 16));
        int start = 0;
        int depth = 0;
        char quote = '\0';
        string text = value!;
        for (int index = 0; index < text.Length; index++) {
            char current = text[index];
            if (current == '\\') {
                if (HtmlCssEscapeDecoder.TryDecodeEscape(text, index, out _, out int consumedCharacters)) {
                    index += consumedCharacters - 1;
                } else if (index + 1 < text.Length) {
                    index++;
                }
                continue;
            }
            if (quote != '\0') {
                if (current == quote) quote = '\0';
                continue;
            }

            if (current == '\'' || current == '"') quote = current;
            else if (current == '(') depth++;
            else if (current == ')' && depth > 0) depth--;
            else if (current == ',' && depth == 0) {
                if (resolved.Count >= maximumParts) return false;
                resolved.Add(text.Substring(start, index - start).Trim());
                start = index + 1;
            }
        }

        if (resolved.Count >= maximumParts) return false;
        resolved.Add(text.Substring(start).Trim());
        parts = resolved.AsReadOnly();
        return true;
    }

    internal static IReadOnlyList<string> SplitTopLevel(string? value, char separator) {
        if (string.IsNullOrWhiteSpace(value)) return Array.Empty<string>();

        var parts = new List<string>();
        int start = 0;
        int depth = 0;
        char quote = '\0';
        string text = value!;
        for (int index = 0; index < text.Length; index++) {
            char current = text[index];
            if (current == '\\') {
                if (HtmlCssEscapeDecoder.TryDecodeEscape(text, index, out _, out int consumedCharacters)) {
                    index += consumedCharacters - 1;
                } else if (index + 1 < text.Length) {
                    index++;
                }
                continue;
            }
            if (quote != '\0') {
                if (current == quote) quote = '\0';
                continue;
            }

            if (current == '\'' || current == '"') {
                quote = current;
            } else if (current == '(') {
                depth++;
            } else if (current == ')' && depth > 0) {
                depth--;
            } else if (current == separator && depth == 0) {
                parts.Add(TrimmedSubstring(text, start, index));
                start = index + 1;
            }
            // A slash is a base64 character, so a split at slashes reads the payload.
            if (current == ',' && separator != '/') index = HtmlInlinePayload.SkipFrom(text, index);
        }

        parts.Add(TrimmedSubstring(text, start, text.Length));
        return parts.AsReadOnly();
    }

    // A declaration can embed a font or an image, so its text is trimmed before it is copied.
    private static string TrimmedSubstring(string text, int start, int end) {
        while (start < end && char.IsWhiteSpace(text[start])) start++;
        while (end > start && char.IsWhiteSpace(text[end - 1])) end--;
        return text.Substring(start, end - start);
    }

    internal static OfficeColor ApplyOpacity(OfficeColor color, double opacity) {
        if (opacity >= 1D) return color;
        if (opacity <= 0D) return OfficeColor.FromRgba(color.R, color.G, color.B, 0);
        return OfficeColor.FromRgba(color.R, color.G, color.B, (byte)Math.Round(color.A * opacity));
    }

}
