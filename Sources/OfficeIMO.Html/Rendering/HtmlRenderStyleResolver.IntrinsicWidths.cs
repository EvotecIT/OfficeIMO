using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    private void CaptureIntrinsicSizes(
        IElement element, HtmlComputedStyle computed, HtmlRenderBoxStyle style, HtmlRenderBoxStyle? parent,
        bool pseudoElement, double reference, double fontSize) {
        if (!pseudoElement && (element.LocalName is "html" or "math" or "ruby")
            || style.ColumnWidth.HasValue) return;
        bool verticalParent = parent != null && HtmlRenderLayoutEngine.IsVerticalWritingMode(parent.WritingMode);
        if (!verticalParent) CaptureIntrinsicWidths(computed, style, reference, fontSize);
        if (pseudoElement) return;
        // Lines of vertical text run along the height, which then depends on the text and not on its layout.
        if (verticalParent || HtmlRenderLayoutEngine.IsVerticalWritingMode(style.WritingMode)) return;
        style.IntrinsicHeight = IsIntrinsicSize(computed.GetValue("height"));
        style.IntrinsicMinHeight = IsIntrinsicSize(computed.GetValue("min-height"));
        style.IntrinsicMaxHeight = IsIntrinsicSize(computed.GetValue("max-height"));
    }

    private void CaptureIntrinsicWidths(HtmlComputedStyle computed, HtmlRenderBoxStyle style, double reference, double fontSize) {
        style.IntrinsicWidth = ReadIntrinsicWidth(computed.GetValue("width"), reference, fontSize, allowPercentage: true);
        style.IntrinsicMinWidth = ReadIntrinsicWidth(computed.GetValue("min-width"), reference, fontSize, allowPercentage: true);
        style.IntrinsicMaxWidth = ReadIntrinsicWidth(computed.GetValue("max-width"), reference, fontSize, allowPercentage: true);
    }

    /// <summary>Reads percentages of fit-content() again once the containing width is known.</summary>
    internal HtmlRenderBoxStyle ResolveIntrinsicWidthPercentages(IElement element, HtmlRenderBoxStyle style, double containingWidth) {
        if (style.IntrinsicWidth?.LimitUsesPercentage != true && style.IntrinsicMinWidth?.LimitUsesPercentage != true
            && style.IntrinsicMaxWidth?.LimitUsesPercentage != true
            || !_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) return style;
        style = style.Clone();
        double previousWidth = _activeContainerWidth, previousHeight = _activeContainerHeight, previousAdvance = _activeCharacterAdvance;
        // Relative lengths beside the percentage refer to this box and not to the one resolved last.
        _activeContainerWidth = style.ContainerUnitWidth ?? double.NaN;
        _activeContainerHeight = style.ContainerUnitHeight ?? double.NaN;
        _activeCharacterAdvance = style.CharacterAdvance;
        CaptureIntrinsicWidths(PhysicalizeLogicalProperties(computed, style.WritingMode, style.Direction), style, containingWidth, style.Font.Size);
        _activeContainerWidth = previousWidth;
        _activeContainerHeight = previousHeight;
        _activeCharacterAdvance = previousAdvance;
        return style;
    }

    /// <summary>
    /// A stretched box fills its containing block with its margins, so the keyword is a percentage less these margins,
    /// and less the padding and borders of a content box. Like a percentage it is automatic while that block has no size.
    /// The insets of a positioned box also reduce the space it fills.
    /// </summary>
    private static string ResolveStretchSize(string value, HtmlRenderBoxStyle style, bool vertical, double insets = 0D) {
        if (!IsStretchSize(value)) return value;
        if (style.Display.StartsWith("table-", StringComparison.Ordinal)) return "auto";
        double outside = insets + (vertical ? style.MarginTop + style.MarginBottom : style.MarginLeft + style.MarginRight);
        if (!style.BorderBox) outside += vertical ? style.VerticalInsets : style.HorizontalInsets;
        return "calc(100% - " + outside.ToString("0.######", CultureInfo.InvariantCulture) + "px)";
    }

    internal static bool IsStretchSize(string value) =>
        (value.IndexOf("stretch", StringComparison.OrdinalIgnoreCase) >= 0
            || value.IndexOf("fill-available", StringComparison.OrdinalIgnoreCase) >= 0)
        && NormalizeIntrinsicSize(value) is ("stretch" or "-webkit-fill-available");

    private static bool IsIntrinsicSize(string value) {
        string normalized = NormalizeIntrinsicSize(value);
        return normalized is "min-content" or "max-content" or "fit-content"
            || normalized.StartsWith("fit-content(", StringComparison.Ordinal);
    }

    private static string NormalizeIntrinsicSize(string value) {
        string normalized = OfficeIMO.Html.Css.HtmlCssTokenizer.StripComments(value).Trim().ToLowerInvariant();
        return normalized is "-webkit-min-content" or "-webkit-max-content" or "-webkit-fit-content" ? normalized.Substring(8) : normalized;
    }

    private HtmlRenderIntrinsicWidth? ReadIntrinsicWidth(string value, double reference, double fontSize, bool allowPercentage = false) {
        string normalized = NormalizeIntrinsicSize(value);
        if (normalized == "min-content") return new(HtmlRenderIntrinsicWidthKind.MinContent);
        if (normalized == "max-content") return new(HtmlRenderIntrinsicWidthKind.MaxContent);
        if (normalized == "fit-content") return new(HtmlRenderIntrinsicWidthKind.FitContent);
        if (!normalized.StartsWith("fit-content(", StringComparison.Ordinal) || !normalized.EndsWith(")", StringComparison.Ordinal)) return null;
        string argument = normalized.Substring(12, normalized.Length - 13);
        bool usesPercentage = argument.IndexOf('%') >= 0;
        if (usesPercentage && !allowPercentage) return null;
        double? limit = ReadLength(argument, null, reference, fontSize);
        return limit.HasValue ? new(HtmlRenderIntrinsicWidthKind.FitContent, limit.Value, usesPercentage) : null;
    }

    /// <summary>Removes cyclic references only for an ordinary descendant's intrinsic contribution.</summary>
    internal HtmlRenderBoxStyle ResolveIntrinsicMeasurementStyle(IElement element, HtmlRenderBoxStyle style) {
        _computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed);
        HtmlComputedStyle? physical = computed == null ? null : PhysicalizeLogicalProperties(computed, style.WritingMode, style.Direction);
        string leftPadding = physical?.GetValue("padding-left") ?? string.Empty;
        string rightPadding = physical?.GetValue("padding-right") ?? string.Empty;
        string leftMargin = physical?.GetValue("margin-left") ?? string.Empty;
        string rightMargin = physical?.GetValue("margin-right") ?? string.Empty;
        bool Cyclic(string value) => value.IndexOf('%') >= 0;
        if (!style.ExplicitWidthUsesPercentage && !style.MaxWidthUsesPercentage && !style.MinWidthWithIndefiniteReference.HasValue
            && !Cyclic(leftPadding) && !Cyclic(rightPadding) && !Cyclic(leftMargin) && !Cyclic(rightMargin)) return style;
        HtmlRenderBoxStyle resolved = style.Clone();
        // Preferred and maximum percentages use their initial values; minimum
        // percentages and box edges retain their absolute part against zero.
        if (style.ExplicitWidthUsesPercentage) {
            resolved.ExplicitWidth = null;
            resolved.ExplicitWidthUsesPercentage = false;
        }
        if (style.MaxWidthUsesPercentage) {
            resolved.MaxWidth = null;
            resolved.MaxWidthUsesPercentage = false;
        }
        if (style.MinWidthWithIndefiniteReference.HasValue) resolved.MinWidth = style.MinWidthWithIndefiniteReference;
        if (Cyclic(leftPadding)) resolved.PaddingLeft = Math.Max(0D, ReadLength(leftPadding, null, 0D, style.Font.Size) ?? 0D);
        if (Cyclic(rightPadding)) resolved.PaddingRight = Math.Max(0D, ReadLength(rightPadding, null, 0D, style.Font.Size) ?? 0D);
        if (Cyclic(leftMargin)) resolved.MarginLeft = ApplyMarginLength(leftMargin, 0D, style.Font.Size, resolved.MarginLeft);
        if (Cyclic(rightMargin)) resolved.MarginRight = ApplyMarginLength(rightMargin, 0D, style.Font.Size, resolved.MarginRight);
        return resolved;
    }
}
