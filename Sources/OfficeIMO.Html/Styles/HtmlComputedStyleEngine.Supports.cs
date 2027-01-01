namespace OfficeIMO.Html;

internal enum HtmlSupportsConditionEvaluation {
    False,
    True,
    Unknown
}

public static partial class HtmlComputedStyleEngine {
    // How deep a condition's brackets, "not" and combined parts are followed.
    private const int MaxConditionDepth = 256;

    private static bool IsSupportsRule(AngleSharp.Css.Dom.ICssRule rule) =>
        rule is AngleSharp.Css.Dom.ICssSupportsRule;

    private static string GetConditionText(AngleSharp.Css.Dom.ICssRule rule) =>
        (rule as AngleSharp.Css.Dom.ICssSupportsRule)?.ConditionText ?? string.Empty;

    /// <summary>
    /// Evaluates whether a CSS supports condition is active for the OfficeIMO CSS subset.
    /// </summary>
    public static bool IsApplicableSupports(string conditionText) {
        if (string.IsNullOrWhiteSpace(conditionText)) {
            return true;
        }

        return EvaluateSupportsCondition(conditionText.Trim());
    }

    internal static bool IsApplicableProvenanceSupports(string conditionText) {
        if (string.IsNullOrWhiteSpace(conditionText)) {
            return true;
        }

        return EvaluateSupportsCondition(conditionText.Trim(), includeProvenanceImageProperties: true);
    }

    internal static bool TryEvaluateSupports(string conditionText, out bool isApplicable) {
        HtmlSupportsConditionEvaluation evaluation = EvaluateSupportsConditionStatus(conditionText);
        isApplicable = evaluation == HtmlSupportsConditionEvaluation.True;
        return evaluation != HtmlSupportsConditionEvaluation.Unknown;
    }

    private static HtmlSupportsConditionEvaluation EvaluateSupportsConditionStatus(string conditionText, int depth = 0) {
        if (depth > MaxConditionDepth) return HtmlSupportsConditionEvaluation.Unknown;
        string normalized = conditionText.Trim();
        if (normalized.Length == 0) return HtmlSupportsConditionEvaluation.True;

        if (StartsWithLogicalNot(normalized)) {
            HtmlSupportsConditionEvaluation nested = EvaluateSupportsConditionStatus(normalized.Substring(3).TrimStart(), depth + 1);
            return nested == HtmlSupportsConditionEvaluation.True
                ? HtmlSupportsConditionEvaluation.False
                : nested == HtmlSupportsConditionEvaluation.False
                    ? HtmlSupportsConditionEvaluation.True
                    : HtmlSupportsConditionEvaluation.Unknown;
        }

        List<string> orParts = SplitTopLevelLogical(normalized, "or").ToList();
        if (orParts.Count > 1) {
            bool unknown = false;
            foreach (string part in orParts) {
                HtmlSupportsConditionEvaluation result = EvaluateSupportsConditionStatus(part, depth + 1);
                if (result == HtmlSupportsConditionEvaluation.True) return HtmlSupportsConditionEvaluation.True;
                unknown |= result == HtmlSupportsConditionEvaluation.Unknown;
            }
            return unknown ? HtmlSupportsConditionEvaluation.Unknown : HtmlSupportsConditionEvaluation.False;
        }

        List<string> andParts = SplitTopLevelLogical(normalized, "and").ToList();
        if (andParts.Count > 1) {
            bool unknown = false;
            foreach (string part in andParts) {
                HtmlSupportsConditionEvaluation result = EvaluateSupportsConditionStatus(part, depth + 1);
                if (result == HtmlSupportsConditionEvaluation.False) return HtmlSupportsConditionEvaluation.False;
                unknown |= result == HtmlSupportsConditionEvaluation.Unknown;
            }
            return unknown ? HtmlSupportsConditionEvaluation.Unknown : HtmlSupportsConditionEvaluation.True;
        }

        if (normalized[0] == '(') {
            int close = FindMatchingParenthesis(normalized, 0);
            if (close == normalized.Length - 1) {
                return EvaluateSupportsConditionStatus(normalized.Substring(1, normalized.Length - 2), depth + 1);
            }
        }

        int separator = normalized.IndexOf(':');
        if (separator <= 0) return HtmlSupportsConditionEvaluation.Unknown;

        string propertyName = normalized.Substring(0, separator).Trim();
        string value = normalized.Substring(separator + 1).Trim();
        if (IsSupportedSupportsConditionValue(propertyName, value)) return HtmlSupportsConditionEvaluation.True;
        // A value outside OfficeIMO's bounded model can still be valid in a browser.
        // Treat it as unknown so negation cannot turn an unmodeled true condition into true here.
        return HtmlSupportsConditionEvaluation.Unknown;
    }

    private static bool EvaluateSupportsCondition(string conditionText, bool includeProvenanceImageProperties = false) {
        bool tooDeep = false;
        // A condition that nests too deep does not apply, however many times its unread part would be negated.
        return EvaluateSupportsCondition(conditionText, includeProvenanceImageProperties, 0, ref tooDeep) && !tooDeep;
    }

    private static bool EvaluateSupportsCondition(string conditionText, bool includeProvenanceImageProperties, int depth, ref bool tooDeep) {
        if (tooDeep || depth > MaxConditionDepth) {
            tooDeep = true;
            return false;
        }
        string normalized = conditionText.Trim();
        if (normalized.Length == 0) {
            return true;
        }

        if (StartsWithLogicalNot(normalized)) {
            return !EvaluateSupportsCondition(normalized.Substring(3).TrimStart(), includeProvenanceImageProperties, depth + 1, ref tooDeep);
        }

        List<string> orParts = SplitTopLevelLogical(normalized, "or").ToList();
        if (orParts.Count > 1) {
            foreach (string part in orParts) {
                if (EvaluateSupportsCondition(part, includeProvenanceImageProperties, depth + 1, ref tooDeep)) return true;
            }
            return false;
        }

        List<string> andParts = SplitTopLevelLogical(normalized, "and").ToList();
        if (andParts.Count > 1) {
            foreach (string part in andParts) {
                if (!EvaluateSupportsCondition(part, includeProvenanceImageProperties, depth + 1, ref tooDeep)) return false;
            }
            return true;
        }

        if (normalized[0] == '(') {
            int close = FindMatchingParenthesis(normalized, 0);
            if (close == normalized.Length - 1) {
                return EvaluateSupportsCondition(normalized.Substring(1, normalized.Length - 2), includeProvenanceImageProperties, depth + 1, ref tooDeep);
            }
        }

        int separator = normalized.IndexOf(':');
        if (separator <= 0) {
            return false;
        }

        string propertyName = normalized.Substring(0, separator).Trim();
        string value = normalized.Substring(separator + 1).Trim();
        if (IsSupportedSupportsConditionValue(propertyName, value)) {
            return true;
        }

        return includeProvenanceImageProperties &&
            !SupportedProperties.Contains(propertyName) &&
            !string.IsNullOrWhiteSpace(value) &&
            HtmlResourcePipeline.IsSupportedCssImageUrlProperty(propertyName.ToLowerInvariant());
    }

    private static bool IsSupportedSupportsConditionValue(string propertyName, string value) {
        // Only the block-size fragmentation constraint is implemented.
        if (propertyName.Equals("contain", StringComparison.OrdinalIgnoreCase)) return false;
        if (propertyName.StartsWith("--", StringComparison.Ordinal)) {
            return !string.IsNullOrWhiteSpace(value);
        }
        propertyName = GetCanonicalPropertyName(propertyName);
        if (!SupportedProperties.Contains(propertyName) || string.IsNullOrWhiteSpace(value)) {
            return false;
        }
        if (HtmlCssValueFunctions.ContainsLightDark(value)
            && !HtmlCssValueFunctions.TryResolveLightDark(value, dark: false, out value)) return false;
        value = HtmlCssValueFunctions.FoldNumericMath(value);
        if (HtmlCssCustomPropertyResolver.HasValidVarFunctionSyntax(value)
            || IsCssWideKeyword(value.Trim().ToLowerInvariant())) {
            return true;
        }
        if (BorderDeclarationNames.Contains(propertyName.ToLowerInvariant())) {
            return IsSupportedBorderDeclarationSyntax(propertyName, value);
        }
        if (BackgroundLonghands.Contains(propertyName.ToLowerInvariant())) {
            return IsSupportedBackgroundLonghandSyntax(propertyName.ToLowerInvariant(), value);
        }

        string normalized = value.Trim().Trim('\'', '"').ToLowerInvariant();
        if (string.Equals(propertyName, "text-indent", StringComparison.OrdinalIgnoreCase)) {
            return HtmlRenderCssValues.HasExplicitLengthSyntax(normalized, allowPercentage: true, allowUnitlessZero: true)
                && TryValidateCssLength(normalized, out _);
        }
        if (string.Equals(propertyName, "float", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "none", "left", "right", "inline-start", "inline-end", "top", "bottom", "block-start", "block-end", "snap");
        }
        if (string.Equals(propertyName, "float-reference", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "inline", "page");
        }
        if (string.Equals(propertyName, "clear", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "none", "left", "right", "both", "inline-start", "inline-end");
        }
        if (string.Equals(propertyName, "caption-side", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "top", "bottom");
        }
        if (string.Equals(propertyName, "table-layout", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "auto", "fixed");
        }
        if (string.Equals(propertyName, "border-collapse", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "separate", "collapse");
        }
        if (string.Equals(propertyName, "empty-cells", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "show", "hide");
        }
        if (string.Equals(propertyName, "border-spacing", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssTableParser.TryParseBorderSpacing(normalized, 16D, 16D, 100D, 100D, out _, out _);
        }
        if (string.Equals(propertyName, "overflow", StringComparison.OrdinalIgnoreCase)) {
            string[] values = normalized.Split(new[] { ' ', '\t', '\r', '\n', '\f' }, StringSplitOptions.RemoveEmptyEntries);
            return values.Length >= 1 && values.Length <= 2
                && values.All(item => IsKnownKeyword(item, "visible", "hidden", "clip", "auto", "scroll"));
        }
        if (string.Equals(propertyName, "overflow-x", StringComparison.OrdinalIgnoreCase)
            || string.Equals(propertyName, "overflow-y", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "visible", "hidden", "clip", "auto", "scroll");
        }
        if (string.Equals(propertyName, "overflow-clip-margin", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssOverflowClipMarginParser.TryParse(normalized, 16D, 16D, 100D, 100D, out _, out _);
        }
        if (string.Equals(propertyName, "column-count", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "auto" || int.TryParse(normalized, out int count) && count > 0;
        }
        if (string.Equals(propertyName, "column-fill", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "auto", "balance");
        }
        if (string.Equals(propertyName, "column-span", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "none", "all");
        }
        if (string.Equals(propertyName, "column-width", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "auto" || IsPositiveCssLength(normalized);
        }
        if (string.Equals(propertyName, "columns", StringComparison.OrdinalIgnoreCase)) {
            IReadOnlyList<string> values = HtmlRenderCssValues.SplitWhitespace(normalized);
            if (values.Count == 0 || values.Count > 2) return false;
            bool hasCount = false;
            bool hasWidth = false;
            foreach (string item in values) {
                if (item == "auto") continue;
                if (!hasCount && int.TryParse(item, out int count) && count > 0) {
                    hasCount = true;
                    continue;
                }
                if (!hasWidth && IsPositiveCssLength(item)) {
                    hasWidth = true;
                    continue;
                }
                return false;
            }
            return true;
        }
        if (string.Equals(propertyName, "column-rule-style", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "none", "hidden", "solid", "dashed", "dotted", "double");
        }
        if (string.Equals(propertyName, "column-rule-width", StringComparison.OrdinalIgnoreCase)) {
            return IsKnownKeyword(normalized, "thin", "medium", "thick") || IsNonNegativeCssLength(normalized);
        }
        if (string.Equals(propertyName, "column-rule-color", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "currentcolor" || HtmlRenderCssValues.TryColor(normalized, out _);
        }
        if (string.Equals(propertyName, "column-rule", StringComparison.OrdinalIgnoreCase)) {
            IReadOnlyList<string> values = HtmlRenderCssValues.SplitWhitespace(normalized);
            if (values.Count == 0 || values.Count > 3) return false;
            bool hasWidth = false;
            bool hasStyle = false;
            bool hasColor = false;
            foreach (string item in values) {
                if (!hasWidth && (IsKnownKeyword(item, "thin", "medium", "thick") || IsNonNegativeCssLength(item))) {
                    hasWidth = true;
                    continue;
                }
                if (!hasStyle && IsKnownKeyword(item, "none", "hidden", "solid", "dashed", "dotted", "double")) {
                    hasStyle = true;
                    continue;
                }
                if (!hasColor && (item == "currentcolor" || HtmlRenderCssValues.TryColor(item, out _))) {
                    hasColor = true;
                    continue;
                }
                return false;
            }
            return true;
        }
        if (string.Equals(propertyName, "opacity", StringComparison.OrdinalIgnoreCase)) {
            string number = normalized.EndsWith("%", StringComparison.Ordinal)
                ? normalized.Substring(0, normalized.Length - 1)
                : normalized;
            return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(number, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double opacity)
                && !double.IsNaN(opacity)
                && !double.IsInfinity(opacity);
        }
        if (string.Equals(propertyName, "color", StringComparison.OrdinalIgnoreCase)) {
            return HtmlRenderCssValues.TryColor(value.Trim(), out _);
        }
        if (string.Equals(propertyName, "object-fit", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssReplacedElementParser.IsSupportedObjectFitSyntax(normalized);
        }
        if (string.Equals(propertyName, "image-orientation", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssReplacedElementParser.IsSupportedImageOrientationSyntax(normalized);
        }
        if (string.Equals(propertyName, "image-resolution", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssReplacedElementParser.IsSupportedImageResolutionSyntax(normalized);
        }
        if (string.Equals(propertyName, "object-position", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssReplacedElementParser.IsSupportedObjectPositionSyntax(normalized);
        }
        if (string.Equals(propertyName, "aspect-ratio", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssReplacedElementParser.IsSupportedAspectRatioSyntax(normalized);
        }
        if (string.Equals(propertyName, "transform", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssTransformParser.IsSupportedTransformSyntax(normalized);
        }
        if (string.Equals(propertyName, "scale", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssTransformParser.IsSupportedIndividualScaleSyntax(normalized);
        }
        if (string.Equals(propertyName, "transform-origin", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssTransformParser.IsSupportedOriginSyntax(normalized);
        }
        if (string.Equals(propertyName, "clip", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssLegacyClipParser.IsSupportedSyntax(normalized);
        }
        if (string.Equals(propertyName, "clip-path", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssClipPathParser.IsSupportedSyntax(normalized);
        }
        if (string.Equals(propertyName, "-officeimo-pdf-tag-type", StringComparison.OrdinalIgnoreCase)) {
            return HtmlRenderStyleResolver.IsSupportedPdfTagType(normalized);
        }
        if (string.Equals(propertyName, "bookmark-level", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "none"
                || int.TryParse(normalized, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int level)
                && level >= 1 && level <= 64;
        }
        if (string.Equals(propertyName, "bookmark-state", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "open" || normalized == "closed";
        }
        if (string.Equals(propertyName, "bookmark-label", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "content(text)" || IsQuotedCssString(value.Trim());
        }
        if (string.Equals(propertyName, "border-radius", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBorderRadiusParser.IsSupportedShorthandSyntax(normalized);
        }
        if (string.Equals(propertyName, "box-shadow", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBoxShadowParser.IsSupportedSyntax(normalized);
        }
        if (string.Equals(propertyName, "text-shadow", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssTextShadowParser.IsSupportedSyntax(normalized);
        }
        if (string.Equals(propertyName, "box-decoration-break", StringComparison.OrdinalIgnoreCase)) {
            return normalized == "slice" || normalized == "clone";
        }
        if (string.Equals(propertyName, "text-justify", StringComparison.OrdinalIgnoreCase)
            && normalized is "inter-character" or "distribute") {
            // The declaration is accepted and approximated between words, so @supports
            // does not claim inter-character justification.
            return false;
        }
        if (string.Equals(propertyName, "outline-width", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBoxStrokeParser.IsSupportedSideWidthSyntax(normalized);
        }
        if (string.Equals(propertyName, "outline-style", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBoxStrokeParser.IsSupportedSideStyleSyntax(normalized);
        }
        if (string.Equals(propertyName, "outline-color", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBoxStrokeParser.IsSupportedSideColorSyntax(normalized);
        }
        if (string.Equals(propertyName, "outline", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBoxStrokeParser.IsSupportedOutlineSyntax(normalized);
        }
        if (string.Equals(propertyName, "outline-offset", StringComparison.OrdinalIgnoreCase)) {
            return !normalized.EndsWith("%", StringComparison.Ordinal)
                && TryValidateCssLength(normalized, out _);
        }
        if (string.Equals(propertyName, "border-top-left-radius", StringComparison.OrdinalIgnoreCase)
            || string.Equals(propertyName, "border-top-right-radius", StringComparison.OrdinalIgnoreCase)
            || string.Equals(propertyName, "border-bottom-right-radius", StringComparison.OrdinalIgnoreCase)
            || string.Equals(propertyName, "border-bottom-left-radius", StringComparison.OrdinalIgnoreCase)) {
            return HtmlCssBorderRadiusParser.IsSupportedCornerSyntax(normalized);
        }
        return IsSupportedDeclarationValue(propertyName, value);
    }

    private static bool IsPositiveCssLength(string value) {
        return HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: false, allowUnitlessZero: false)
            && TryValidateCssLength(value, out double length)
            && length > 0D;
    }

    private static bool IsNonNegativeCssLength(string value) {
        return HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: false, allowUnitlessZero: true)
            && TryValidateCssLength(value, out double length)
            && length >= 0D;
    }

    private static bool IsSupportedFontLength(string value) {
        if (!HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: true, allowUnitlessZero: true)) return false;
        try {
            OfficeIMO.Html.Css.HtmlCssMathParseResult parsed = OfficeIMO.Html.Css.HtmlCssMathParser.ParseLengthPercentage(value);
            // Calculated ranges are clamped only after resolving the real font,
            // viewport and query-container context. Negative literals are invalid.
            return parsed.IsParsed && (parsed.Expression!.IsCalculated || parsed.Expression.Value >= 0D);
        } catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssMath) { return false; }
        catch (HtmlLimitExceededException exception) when (exception.Owner == HtmlLimitOwners.CssTokens) { return false; }
    }

    /// <summary>Validates the owned static property subset before a declaration enters the cascade.</summary>
    internal static bool IsSupportedDeclarationValue(string propertyName, string value) {
        if (propertyName.StartsWith("--", StringComparison.Ordinal) && !string.IsNullOrWhiteSpace(value)) {
            return true;
        }

        if (!SupportedProperties.Contains(propertyName) || string.IsNullOrWhiteSpace(value)) {
            return false;
        }

        if (string.Equals(propertyName, "all", StringComparison.OrdinalIgnoreCase)
            && HtmlCssCustomPropertyResolver.ContainsVarFunction(value)) {
            return false;
        }

        if (HtmlCssCustomPropertyResolver.ContainsVarFunction(value)) {
            return true;
        }

        string rawNormalized = value.Trim().ToLowerInvariant();
        if (IsCssWideKeyword(rawNormalized)) {
            return true;
        }
        if (BorderDeclarationNames.Contains(propertyName.ToLowerInvariant())) {
            // Authored border declarations bypass external parser expansion so
            // invalid later values must be rejected before replacing an earlier one.
            return IsSupportedBorderDeclarationSyntax(propertyName, value);
        }
        if (BackgroundLonghands.Contains(propertyName.ToLowerInvariant())) {
            return IsSupportedBackgroundLonghandSyntax(propertyName.ToLowerInvariant(), value);
        }
        OfficeIMO.Html.Css.HtmlCssPropertyParseResult owned =
            OfficeIMO.Html.Css.HtmlCssPropertyParser.Parse(propertyName, value, UnboundedPropertyTokenization);
        if (owned.Definition != null && owned.IsAccepted) return true;
        if (DimensionDeclarationNames.Contains(propertyName)) return IsIntrinsicDimensionSyntax(value);
        if (owned.Definition != null
            && (string.Equals(owned.Definition.Name, "display", StringComparison.OrdinalIgnoreCase)
                || string.Equals(owned.Definition.Name, "visibility", StringComparison.OrdinalIgnoreCase))) return false;
        string normalized = rawNormalized;
        if (IsSupportedPaintDeclarationValue(propertyName.ToLowerInvariant(), value) is bool supportedPaint) return supportedPaint;
        switch (propertyName.ToLowerInvariant()) {
            case "overflow-wrap":
            case "word-wrap":
                return IsKnownKeyword(normalized, "normal", "break-word", "anywhere");
            case "word-break":
                return IsKnownKeyword(normalized, "normal", "break-all", "keep-all", "break-word");
            case "place-items":
            case "place-self":
            case "place-content":
                return TryExpandAlignmentShorthand(propertyName.ToLowerInvariant(), value, out _);
            case "top":
            case "right":
            case "bottom":
            case "left":
                return IsInsetSideSyntax(value);
            case "grid-auto-rows":
            case "grid-auto-columns":
                return IsGridAutoTrackSyntax(value);
            case "inset":
                return IsInsetSyntax(value);
            case "gap":
            case "grid-gap":
                return TryExpandGapShorthand(value, out _);
            case "row-gap":
            case "column-gap":
            case "grid-row-gap":
            case "grid-column-gap":
                return IsGapComponentSyntax(value);
            case "grid-template":
            case "grid":
                return TryExpandGridTemplateShorthand(propertyName.ToLowerInvariant(), value, out _);
            case "grid-template-columns":
            case "grid-template-rows":
            case "grid-template-areas":
                return IsGridTemplateSyntax(propertyName.ToLowerInvariant(), value);
            case "grid-column":
            case "grid-row":
            case "grid-area":
                return TryExpandGridShorthand(propertyName.ToLowerInvariant(), value, out _);
            case "grid-column-start":
            case "grid-column-end":
            case "grid-row-start":
            case "grid-row-end":
                return IsGridLineSyntax(value);
            case "float-reference":
                return IsKnownKeyword(normalized, "inline", "column", "region", "page");
            case "scale":
                return HtmlCssTransformParser.IsSupportedIndividualScaleSyntax(normalized);
            case "font":
                return TryExpandFontShorthand(value, out _);
            case "background":
                return TryExpandBackgroundShorthand(value, out _);
            case "text-decoration":
                return TryExpandTextDecorationShorthand(value, out _);
            case "font-size":
                return IsKnownKeyword(normalized, "xx-small", "x-small", "small", "medium", "large", "x-large", "xx-large", "xxx-large", "smaller", "larger")
                    || IsSupportedFontLength(value);
            case "line-height":
                return normalized == "normal"
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(value, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double lineHeight)
                        && !double.IsInfinity(lineHeight) && !double.IsNaN(lineHeight) && lineHeight >= 0D
                    || IsSupportedFontLength(value);
            case "position":
                return IsKnownKeyword(normalized, "static", "relative", "absolute", "fixed", "sticky")
                    || HtmlCssRunningElementParser.TryParsePosition(value, out _);
            case "animation":
                return HtmlResourcePipeline.TryExpandAnimationShorthandNames(value, out _);
            case "contain":
                if (IsKnownKeyword(rawNormalized, "none", "strict", "content")) return true;
                var parts = HtmlRenderCssValues.SplitWhitespace(rawNormalized);
                return parts.Count is > 0 and <= 4 && parts.Distinct(StringComparer.Ordinal).Count() == parts.Count
                    && !(parts.Contains("size") && parts.Contains("inline-size"))
                    && parts.All(part => IsKnownKeyword(part, "size", "inline-size", "layout", "style", "paint"));
            case "container-type":
                return IsKnownKeyword(normalized, "normal", "size", "inline-size");
            case "container-name":
                return normalized == "none" || TryParseContainerNameList(normalized, out _);
            case "container":
                int slash = normalized.IndexOf('/');
                if (slash < 0) return normalized == "none" || TryParseContainerNameList(normalized, out _);
                string containerNames = normalized.Substring(0, slash).Trim();
                string containerType = normalized.Substring(slash + 1).Trim();
                return containerNames.Length > 0
                    && (containerNames == "none" || TryParseContainerNameList(containerNames, out _))
                    && IsKnownKeyword(containerType, "normal", "size", "inline-size");
            case "display":
                return IsKnownKeyword(normalized, "block", "inline", "inline-block", "none", "flex", "inline-flex", "grid", "inline-grid", "table", "inline-table", "table-caption", "table-column-group", "table-column", "table-header-group", "table-row-group", "table-footer-group", "table-row", "table-cell", "list-item", "contents", "flow-root", "-webkit-box");
            case "-webkit-box-orient":
                return IsKnownKeyword(normalized, "vertical", "horizontal");
            case "visibility":
                return IsKnownKeyword(normalized, "visible", "hidden", "collapse");
            case "pointer-events":
                return IsKnownKeyword(normalized, "auto", "none");
            case "text-transform":
                return IsKnownKeyword(normalized, "none", "math-auto") || IsTextTransformList(normalized);
            case "text-decoration-line":
                return IsTextDecorationLineSyntax(HtmlRenderCssValues.SplitWhitespace(normalized));
            case "text-decoration-color":
                return normalized == "currentcolor" || HtmlRenderCssValues.TryColor(value.Trim(), out _);
            case "text-decoration-style":
                return IsKnownKeyword(normalized, "solid", "double", "dotted", "dashed", "wavy");
            case "text-decoration-thickness":
                return IsTextDecorationThicknessSyntax(value);
            case "text-underline-offset":
                return normalized == "auto" || HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: true, allowUnitlessZero: true)
                    && HtmlRenderCssValues.TryLength(value, 100D, 16D, 16D, 100D, 100D, 100D, 100D, out _);
            case "text-decoration-skip-ink":
                return IsKnownKeyword(normalized, "auto", "none", "all");
            case "text-underline-position":
                return IsKnownKeyword(normalized, "auto", "under", "left", "right", "from-font");
            case "font-style":
                return normalized == "normal" || normalized == "italic" || normalized.StartsWith("oblique", StringComparison.Ordinal);
            case "font-stretch":
                return IsKnownKeyword(normalized, "normal", "ultra-condensed", "extra-condensed", "condensed", "semi-condensed", "semi-expanded", "expanded", "extra-expanded", "ultra-expanded", "wider", "narrower")
                    || normalized.EndsWith("%", StringComparison.Ordinal)
                    && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized.Substring(0, normalized.Length - 1), System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double stretch)
                    && stretch >= 50D
                    && stretch <= 200D;
            case "font-weight":
                return IsKnownKeyword(normalized, "normal", "bold", "bolder", "lighter")
                    || OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double weight)
                    && weight >= 1D && weight <= 1000D;
            case "text-align":
                return IsKnownKeyword(normalized, "left", "right", "center", "justify", "justify-all", "start", "end", "match-parent",
                    "-webkit-left", "-webkit-right", "-webkit-center", "-moz-left", "-moz-right", "-moz-center");
            case "text-align-last":
                return IsKnownKeyword(normalized, "auto", "left", "right", "center", "justify", "start", "end", "match-parent");
            case "text-justify":
                return IsKnownKeyword(normalized, "auto", "none", "inter-word", "inter-character", "distribute");
            case "direction":
                return IsKnownKeyword(normalized, "ltr", "rtl");
            case "unicode-bidi":
                return IsKnownKeyword(normalized, "normal", "embed", "isolate", "bidi-override", "isolate-override", "plaintext");
            case "white-space":
                return TryExpandWhiteSpace(normalized, out _, out _);
            case "white-space-collapse":
                return IsKnownKeyword(normalized, "collapse", "preserve", "preserve-breaks", "preserve-spaces", "break-spaces");
            case "text-wrap-mode":
                return IsKnownKeyword(normalized, "wrap", "nowrap");
            case "text-wrap-style":
                return IsKnownKeyword(normalized, "auto", "balance", "stable", "pretty");
            case "text-wrap":
                return TryExpandTextWrap(normalized, out _, out _);
            case "hyphens":
                return IsKnownKeyword(normalized, "none", "manual", "auto");
            case "hyphenate-character":
                return IsSupportedHyphenateCharacterSyntax(value.Trim());
            case "hyphenate-limit-chars":
                return IsSupportedHyphenateLimitCharsSyntax(normalized);
            case "hyphenate-limit-lines":
                return normalized == "no-limit"
                    || int.TryParse(normalized, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int hyphenatedLines)
                    && hyphenatedLines > 0;
            case "hyphenate-limit-last":
                return IsKnownKeyword(normalized, "none", "always");
            case "hyphenate-limit-zone":
                return IsNonNegativeCssLengthOrPercentage(normalized);
            case "empty-cells":
                return IsKnownKeyword(normalized, "show", "hide");
            case "text-overflow":
                return IsKnownKeyword(normalized, "clip", "ellipsis");
            case "line-clamp":
            case "-webkit-line-clamp":
                return normalized == "none"
                    || int.TryParse(normalized, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int clampedLines)
                    && clampedLines > 0;
            case "tab-size":
                return OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(normalized, System.Globalization.NumberStyles.Float, System.Globalization.CultureInfo.InvariantCulture, out double tabCount)
                    ? tabCount >= 0D && !double.IsNaN(tabCount) && !double.IsInfinity(tabCount)
                    : IsNonNegativeCssLength(normalized);
            case "list-style-position":
                return IsKnownKeyword(normalized, "inside", "outside");
            case "list-style-image":
                return normalized == "none"
                    || normalized.StartsWith("url(", StringComparison.OrdinalIgnoreCase)
                    && normalized.EndsWith(")", StringComparison.Ordinal)
                    && HtmlResourcePipeline.ExtractCssUrls(value).Count == 1;
            case "letter-spacing":
            case "word-spacing":
                return normalized == "normal"
                    // CSS Text 4: percentages refer to the font size.
                    || HtmlRenderCssValues.HasExplicitLengthSyntax(normalized, allowPercentage: true, allowUnitlessZero: true)
                    && TryValidateCssLength(normalized, out _);
            case "image-orientation":
                return HtmlCssReplacedElementParser.IsSupportedImageOrientationSyntax(normalized);
            case "image-resolution":
                return HtmlCssReplacedElementParser.IsSupportedImageResolutionSyntax(normalized);
            default:
                return !normalized.StartsWith("not-a-real", StringComparison.Ordinal);
        }
    }

    private static bool IsCssWideKeyword(string value) =>
        IsKnownKeyword(value, "inherit", "initial", "revert", "revert-layer", "unset");

    private static bool IsQuotedCssString(string value) =>
        value.Length >= 2 && (value[0] == '\'' || value[0] == '"') && value[value.Length - 1] == value[0];

    private static bool IsSupportedHyphenateCharacterSyntax(string value) {
        if (string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase)) return true;
        if (value.Length < 2 || value[0] != value[value.Length - 1] || value[0] != '\'' && value[0] != '"') return false;
        return HtmlCssEscapeDecoder.Decode(value.Substring(1, value.Length - 2)).Length <= 8;
    }

    private static bool IsSupportedHyphenateLimitCharsSyntax(string value) {
        IReadOnlyList<string> parts = HtmlRenderCssValues.SplitWhitespace(value);
        return parts.Count is >= 1 and <= 3
            && parts.All(part => part == "auto"
                || int.TryParse(part, System.Globalization.NumberStyles.Integer, System.Globalization.CultureInfo.InvariantCulture, out int parsed) && parsed > 0);
    }

    private static bool IsNonNegativeCssLengthOrPercentage(string value) =>
        HtmlRenderCssValues.HasExplicitLengthSyntax(value, allowPercentage: true, allowUnitlessZero: true)
        && TryValidateCssLength(value, out double length)
        && length >= 0D;

    // [ capitalize | uppercase | lowercase ] || full-width || full-size-kana
    private static bool IsTextTransformList(string value) {
        bool textCase = false, fullWidth = false, fullSizeKana = false;
        IReadOnlyList<string> keywords = HtmlRenderCssValues.SplitWhitespace(value);
        if (keywords.Count == 0) return false;
        foreach (string keyword in keywords) {
            if (keyword is "capitalize" or "uppercase" or "lowercase") {
                if (textCase) return false;
                textCase = true;
            } else if (keyword == "full-width") {
                if (fullWidth) return false;
                fullWidth = true;
            } else if (keyword == "full-size-kana") {
                if (fullSizeKana) return false;
                fullSizeKana = true;
            } else {
                return false;
            }
        }
        return true;
    }

    private static bool IsKnownKeyword(string value, params string[] keywords) {
        foreach (string keyword in keywords) {
            if (string.Equals(value, keyword, StringComparison.OrdinalIgnoreCase)) {
                return true;
            }
        }

        return false;
    }

    internal static bool IsInheritedProperty(
        string propertyName,
        IReadOnlyDictionary<string, CustomPropertyRegistration>? customPropertyRegistrations = null) {
        if (!propertyName.StartsWith("--", StringComparison.Ordinal)) return InheritedProperties.Contains(propertyName);
        return customPropertyRegistrations == null
            || !customPropertyRegistrations.TryGetValue(propertyName, out CustomPropertyRegistration? registration)
            || registration.Inherits;
    }

    private static Dictionary<string, string> ResolveComputedProperties(
        IReadOnlyDictionary<string, CascadedProperty> properties,
        IReadOnlyDictionary<string, string>? parentProperties,
        out HashSet<string> inheritedProperties,
        out HashSet<string> resetProperties,
        out HashSet<string> originRevertedProperties,
        out HashSet<string> specifiedProperties,
        out Dictionary<string, HtmlCssCascadePriority> cascadePriorities,
        out Dictionary<string, OfficeIMO.Html.Css.HtmlCssCascadeTrace>? cascadeTraces,
        out HtmlRelativeFontKeywords relativeFont,
        bool includeCascadeTraces,
        IReadOnlyDictionary<string, CustomPropertyRegistration>? customPropertyRegistrations = null,
        bool enforceResolutionLimits = true) {
        var raw = new Dictionary<string, string>(HtmlCssPropertyNameComparer.Instance);
        var deferredFonts = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
        var deferredLayout = new Dictionary<string, string>(HtmlCssPropertyNameComparer.Instance);
        var inherited = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
        var reset = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
        var originReverted = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
        var specified = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
        var priorities = new Dictionary<string, HtmlCssCascadePriority>(HtmlCssPropertyNameComparer.Instance);
        if (parentProperties != null) {
            foreach (KeyValuePair<string, string> pair in parentProperties) {
                if (!IsInheritedProperty(pair.Key, customPropertyRegistrations)) continue;
                raw[pair.Key] = pair.Value;
                inherited.Add(pair.Key);
                priorities[pair.Key] = HtmlCssCascadePriority.ImplicitInheritance;
            }
        }
        foreach (KeyValuePair<string, CascadedProperty> pair in properties) {
            CascadedProperty? effective = ResolveLayerRevert(pair.Value);
            if (effective?.HasValue == true) {
                raw[pair.Key] = effective.Value;
                if (effective.IsDeferredFontShorthand) deferredFonts.Add(pair.Key);
                if (effective.DeferredLayoutShorthand != null) deferredLayout[pair.Key] = effective.DeferredLayoutShorthand;
                priorities[pair.Key] = ToCascadePriority(effective);
                reset.Remove(pair.Key);
                if (effective.InheritsComputedValue
                    && string.Equals(pair.Value.AuthoredValue.Trim(), "revert", StringComparison.OrdinalIgnoreCase)) {
                    originReverted.Add(pair.Key);
                } else {
                    originReverted.Remove(pair.Key);
                }
                if (ReferenceEquals(effective.Specificity, Specificity.Inherited) || effective.InheritsComputedValue) {
                    inherited.Add(pair.Key);
                    specified.Remove(pair.Key);
                } else {
                    specified.Add(pair.Key);
                    inherited.Remove(pair.Key);
                }
            } else if ((effective?.RevertsLayer == true || effective == null && pair.Value.RevertsLayer)
                  && IsInheritedProperty(pair.Key, customPropertyRegistrations)
                  && parentProperties != null
                  && parentProperties.TryGetValue(pair.Key, out string? inheritedValue)) {
                raw[pair.Key] = inheritedValue;
                priorities[pair.Key] = HtmlCssCascadePriority.ImplicitInheritance;
                inherited.Add(pair.Key);
                reset.Remove(pair.Key);
                originReverted.Add(pair.Key);
                specified.Remove(pair.Key);
            } else {
                raw.Remove(pair.Key);
                priorities.Remove(pair.Key);
                inherited.Remove(pair.Key);
                specified.Remove(pair.Key);
                reset.Add(pair.Key);
                CascadedProperty resetSource = effective ?? pair.Value;
                priorities[pair.Key] = ToCascadePriority(resetSource);
                if (string.Equals(resetSource.AuthoredValue.Trim(), "revert", StringComparison.OrdinalIgnoreCase)
                    || resetSource.RevertsLayer) {
                    originReverted.Add(pair.Key);
                } else {
                    originReverted.Remove(pair.Key);
                }
            }
        }
        ApplyRegisteredCustomPropertyFallbacks(raw, parentProperties, specified, inherited, customPropertyRegistrations, enforceResolutionLimits);
        ResolveDeferredFontLonghands(raw, deferredFonts, parentProperties, inherited, reset, specified, enforceResolutionLimits);
        ResolveDeferredLayoutLonghands(raw, deferredLayout, parentProperties, inherited, reset, specified, enforceResolutionLimits);
        bool requiresCustomPropertyResolution = raw.Any(pair =>
            !pair.Key.StartsWith("--", StringComparison.Ordinal)
            && HtmlCssCustomPropertyResolver.ContainsVarFunction(pair.Value));
        var invalidAtComputedValue = new HashSet<string>(HtmlCssPropertyNameComparer.Instance);
        Dictionary<string, string> resolved = requiresCustomPropertyResolution
            ? ResolveCustomPropertyValues(raw, parentProperties, inherited, reset, specified, invalidAtComputedValue, enforceResolutionLimits)
            : raw;

        ExpandResolvedCascadeShorthands(resolved, priorities, inherited, reset, specified);
        MaterializeBackgroundResets(resolved, reset);
        NormalizeOwnedComputedValues(resolved);
        relativeFont = new HtmlRelativeFontKeywords(ResolveRelativeComputedFontWeight(resolved, parentProperties),
            ResolveRelativeComputedFontStretch(resolved, parentProperties));

        inherited.IntersectWith(resolved.Keys);
        inheritedProperties = inherited;
        reset.ExceptWith(resolved.Keys);
        resetProperties = reset;
        originReverted.IntersectWith(reset.Concat(resolved.Keys));
        originRevertedProperties = originReverted;
        specified.IntersectWith(resolved.Keys);
        specifiedProperties = specified;
        List<string>? removedPriorityNames = null;
        foreach (string name in priorities.Keys) {
            if (!resolved.ContainsKey(name) && !reset.Contains(name))
                (removedPriorityNames ??= new List<string>()).Add(name);
        }
        if (removedPriorityNames != null) {
            foreach (string name in removedPriorityNames) priorities.Remove(name);
        }
        cascadePriorities = priorities;
        cascadeTraces = includeCascadeTraces
            ? BuildCascadeTraces(properties, resolved, inherited, reset, invalidAtComputedValue)
            : null;
        return resolved;
    }

    private static void ApplyRegisteredCustomPropertyFallbacks(
        IDictionary<string, string> raw,
        IReadOnlyDictionary<string, string>? parentProperties,
        ISet<string> specifiedProperties,
        ISet<string> inheritedProperties,
        IReadOnlyDictionary<string, CustomPropertyRegistration>? customPropertyRegistrations,
        bool enforceResolutionLimits) {
        if (customPropertyRegistrations == null || customPropertyRegistrations.Count == 0) return;
        foreach (CustomPropertyRegistration registration in customPropertyRegistrations.Values) {
            bool locallySpecified = specifiedProperties.Contains(registration.Name);
            // Explicit CSS inheritance applies even when the registration disables implicit inheritance.
            if ((locallySpecified || inheritedProperties.Contains(registration.Name))
                && raw.TryGetValue(registration.Name, out string? authoredValue)) {
                bool resolved = HtmlCssCustomPropertyResolver.TryResolve(
                    authoredValue,
                    name => raw.TryGetValue(name, out string? customValue) ? customValue : null,
                    out string computedValue, enforceResolutionLimits);
                if (resolved && IsRegisteredCustomPropertyValueValid(registration.Syntax, computedValue)) {
                    raw[registration.Name] = computedValue;
                    continue;
                }
                raw.Remove(registration.Name);
                specifiedProperties.Remove(registration.Name);
            }

            if (registration.Inherits
                && parentProperties != null
                && parentProperties.TryGetValue(registration.Name, out string? inheritedValue)
                && IsRegisteredCustomPropertyValueValid(registration.Syntax, inheritedValue)) {
                raw[registration.Name] = inheritedValue;
                inheritedProperties.Add(registration.Name);
            } else if (!string.IsNullOrWhiteSpace(registration.InitialValue)) {
                raw[registration.Name] = registration.InitialValue!;
                inheritedProperties.Remove(registration.Name);
            }
        }
    }

    private static HtmlCssCascadePriority ToCascadePriority(CascadedProperty property) =>
        new HtmlCssCascadePriority(
            inherited: ReferenceEquals(property.Specificity, Specificity.Inherited) || property.InheritsComputedValue,
            important: property.IsImportant,
            inline: ReferenceEquals(property.Specificity, Specificity.Inline),
            layerOrder: property.LayerOrder,
            ids: property.Specificity.Ids,
            classes: property.Specificity.ClassesAttributesAndPseudoClasses,
            elements: property.Specificity.Elements,
            ruleOrder: property.Order,
            declarationOrder: property.DeclarationOrder);

    private static Dictionary<string, string> ResolveCustomPropertyValues(
        IReadOnlyDictionary<string, string> raw,
        IReadOnlyDictionary<string, string>? parentProperties,
        ISet<string> inheritedProperties,
        ISet<string> resetProperties,
        ISet<string> specifiedProperties,
        ISet<string> invalidAtComputedValueProperties,
        bool enforceResolutionLimits) {
        var resolved = new Dictionary<string, string>(HtmlCssPropertyNameComparer.Instance);
        foreach (KeyValuePair<string, string> pair in raw) {
            if (pair.Key.StartsWith("--", StringComparison.Ordinal)) {
                resolved[pair.Key] = pair.Value;
                continue;
            }

            bool success = HtmlCssCustomPropertyResolver.TryResolve(
                pair.Value,
                name => raw.TryGetValue(name, out string? local)
                    ? local
                    : parentProperties != null && parentProperties.TryGetValue(name, out string? inherited) ? inherited : null,
                out string value, enforceResolutionLimits);
            if (success && IsSupportedDeclarationValue(pair.Key, value)) {
                // Value keywords obtained through var() need the same parent and
                // initial-value resolution as directly authored declarations.
                if (IsKnownKeyword(value.Trim().ToLowerInvariant(), "inherit", "initial", "unset")) {
                    CssKeywordResolution keyword = ResolveCssWideKeyword(pair.Key, value, parentProperties);
                    if (keyword.HasValue) {
                        resolved[pair.Key] = keyword.Value;
                        resetProperties.Remove(pair.Key);
                        if (keyword.InheritsComputedValue) {
                            inheritedProperties.Add(pair.Key);
                            specifiedProperties.Remove(pair.Key);
                        } else {
                            inheritedProperties.Remove(pair.Key);
                            specifiedProperties.Add(pair.Key);
                        }
                    } else {
                        inheritedProperties.Remove(pair.Key);
                        specifiedProperties.Remove(pair.Key);
                        resetProperties.Add(pair.Key);
                    }
                } else {
                    resolved[pair.Key] = value;
                }
                continue;
            }
            string backgroundInitial = BackgroundInitialValue(pair.Key);
            if (backgroundInitial.Length != 0) {
                resolved[pair.Key] = backgroundInitial;
                invalidAtComputedValueProperties.Add(pair.Key);
                specifiedProperties.Remove(pair.Key);
                inheritedProperties.Remove(pair.Key);
                continue;
            }
            if (!OfficeIMO.Html.Css.HtmlCssPropertyCatalog.TryGet(pair.Key,
                    out OfficeIMO.Html.Css.HtmlCssPropertyDefinition? definition)) {
                if (InheritedProperties.Contains(pair.Key) && parentProperties != null
                    && parentProperties.TryGetValue(pair.Key, out string? above)) {
                    resolved[pair.Key] = above;
                    invalidAtComputedValueProperties.Add(pair.Key);
                    specifiedProperties.Remove(pair.Key);
                    inheritedProperties.Add(pair.Key);
                }
                continue;
            }

            invalidAtComputedValueProperties.Add(pair.Key);
            specifiedProperties.Remove(pair.Key);
            if (definition!.IsInherited
                && parentProperties != null
                && parentProperties.TryGetValue(pair.Key, out string? inheritedValue)) {
                resolved[pair.Key] = inheritedValue;
                inheritedProperties.Add(pair.Key);
            } else {
                resolved[pair.Key] = definition.InitialValue;
                inheritedProperties.Remove(pair.Key);
            }
        }

        return resolved;
    }

    private static bool TryValidateCssLength(string value, out double length) =>
        HtmlRenderCssValues.TryLength(value, 100D, 16D, 16D, 100D, 100D, out length);

    private static bool TryParseContainerNameList(string value, out IReadOnlyList<string> names) {
        var parsed = new List<string>();
        int cursor = 0;
        while (cursor < value.Length) {
            while (cursor < value.Length && char.IsWhiteSpace(value[cursor])) cursor++;
            if (cursor >= value.Length) break;
            if (!HtmlCssIdentifierParser.TryRead(value, ref cursor, out string identifier) || !IsContainerNameIdentifier(identifier)) {
                names = Array.Empty<string>();
                return false;
            }
            if (cursor < value.Length && !char.IsWhiteSpace(value[cursor])) {
                names = Array.Empty<string>();
                return false;
            }
            parsed.Add(identifier);
        }
        names = parsed.AsReadOnly();
        return parsed.Count > 0;
    }

    private static bool IsContainerNameIdentifier(string identifier) {
        return !IsKnownKeyword(identifier.ToLowerInvariant(), "none", "and", "or", "not", "default", "inherit", "initial", "revert", "revert-layer", "unset");
    }

    private static CascadedProperty? ResolveLayerRevert(CascadedProperty property) {
        if (!property.RevertsLayer) return property;

        var candidates = new List<CascadedProperty>(property.Alternatives.Count + 1) { property };
        candidates.AddRange(property.Alternatives);
        var revertedLayers = new HashSet<CascadeLayerOrder?>();
        while (true) {
            CascadedProperty? current = null;
            foreach (CascadedProperty candidate in candidates) {
                if (candidate.Specificity != Specificity.Inherited && revertedLayers.Contains(candidate.LayerOrder)) continue;
                if (current == null || ShouldReplace(current, candidate.IsImportant, candidate.Specificity, candidate.Order, candidate.LayerOrder, candidate.DeclarationOrder)) {
                    current = candidate;
                }
            }
            if (current?.RevertsLayer != true) return current;
            if (current.LayerOrder == null) return current;
            revertedLayers.Add(current.LayerOrder);
        }
    }

    private static bool StartsWithLogicalNot(string conditionText) {
        return conditionText.Length > 3
            && conditionText.StartsWith("not", StringComparison.OrdinalIgnoreCase)
            && char.IsWhiteSpace(conditionText[3]);
    }

    private static IEnumerable<string> SplitTopLevelLogical(string conditionText, string logicalOperator) {
        int depth = 0;
        char quote = '\0';
        int start = 0;
        for (int i = 0; i < conditionText.Length; i++) {
            char current = conditionText[i];
            if (quote != '\0') {
                if (current == quote && !IsEscaped(conditionText, i)) {
                    quote = '\0';
                }

                continue;
            }

            if (current == '"' || current == '\'') {
                quote = current;
                continue;
            }

            if (current == '(') {
                depth++;
                continue;
            }

            if (current == ')') {
                if (depth > 0) {
                    depth--;
                }

                continue;
            }

            if (depth == 0 && IsLogicalOperatorAt(conditionText, i, logicalOperator)) {
                yield return conditionText.Substring(start, i - start).Trim();
                i += logicalOperator.Length - 1;
                start = i + 1;
            }
        }

        yield return conditionText.Substring(start).Trim();
    }

    private static bool IsLogicalOperatorAt(string conditionText, int index, string logicalOperator) {
        if (index < 0 || index + logicalOperator.Length > conditionText.Length) {
            return false;
        }

        if (string.Compare(conditionText, index, logicalOperator, 0, logicalOperator.Length, StringComparison.OrdinalIgnoreCase) != 0) {
            return false;
        }

        bool hasLeftBoundary = index == 0 || char.IsWhiteSpace(conditionText[index - 1]);
        int after = index + logicalOperator.Length;
        bool hasRightBoundary = after >= conditionText.Length || char.IsWhiteSpace(conditionText[after]);
        return hasLeftBoundary && hasRightBoundary;
    }

}
