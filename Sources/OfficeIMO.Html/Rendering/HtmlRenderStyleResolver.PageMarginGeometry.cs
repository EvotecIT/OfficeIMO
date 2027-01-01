using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderStyleResolver {
    /// <summary>
    /// Returns the content-based heights and resolves generated-box geometry without changing the configured-paper unit or font contexts.
    /// </summary>
    internal HtmlPageMarginIntrinsicHeights ResolvePageMarginGeometry(HtmlComputedStyle computed, HtmlRenderBoxStyle style,
        double paperWidth, double paperHeight, double stripWidth, double stripHeight, string source) {
        style.ContainerUnitWidth = paperWidth;
        style.ContainerUnitHeight = paperHeight;
        ResolvePageMarginBackground(computed, style, source);
        if (!computed.HasCascadeStateMatching(HtmlCssPageSettingsResolver.IsMarginGeometryDeclaration)) return default;
        double previousWidth = _activeContainerWidth, previousHeight = _activeContainerHeight;
        double previousViewportWidth = _viewportWidth, previousViewportHeight = _viewportHeight;
        double previousAdvance = _activeCharacterAdvance;
        bool previousUpright = _activeUprightVerticalText;
        try {
            _viewportWidth = _activeContainerWidth = paperWidth;
            _viewportHeight = _activeContainerHeight = paperHeight;
            _activeUprightVerticalText = style.TextOrientation == "upright" && style.WritingMode is "vertical-rl" or "vertical-lr";
            _activeCharacterAdvance = computed.Properties.Any(pair =>
                HtmlCssPageSettingsResolver.IsMarginGeometryDeclaration(pair.Key) && ContainsCharacterUnit(pair.Value))
                ? _measureCharacterAdvance(style) : double.NaN;
            // Corner radii are resolved when the box is painted.
            if (!double.IsNaN(_activeCharacterAdvance)) style.CharacterAdvance = _activeCharacterAdvance;
            style.BorderBox = string.Equals(computed.GetValue("box-sizing"), "border-box", StringComparison.OrdinalIgnoreCase);
            style.ExplicitWidth = ReadLength(computed.GetValue("width"), null, stripWidth, style.Font.Size);
            style.MinWidth = ReadLength(computed.GetValue("min-width"), null, stripWidth, style.Font.Size);
            style.MaxWidth = ReadLength(computed.GetValue("max-width"), null, stripWidth, style.Font.Size);
            style.IntrinsicWidth = ReadPageMarginIntrinsicWidth("width");
            style.IntrinsicMinWidth = ReadPageMarginIntrinsicWidth("min-width");
            style.IntrinsicMaxWidth = ReadPageMarginIntrinsicWidth("max-width");
            style.ExplicitHeight = ReadPageMarginHeight("height", out HtmlRenderIntrinsicWidth? intrinsicHeight);
            style.MinHeight = ReadPageMarginHeight("min-height", out HtmlRenderIntrinsicWidth? intrinsicMinHeight);
            style.MaxHeight = ReadPageMarginHeight("max-height", out HtmlRenderIntrinsicWidth? intrinsicMaxHeight);
            style.IntrinsicHeight = intrinsicHeight.HasValue;
            style.IntrinsicMinHeight = intrinsicMinHeight.HasValue;
            style.IntrinsicMaxHeight = intrinsicMaxHeight.HasValue;
            ApplyAutoMargins(computed, style);
            style.MarginLeft = ApplyMarginLength(computed.GetValue("margin-left"), stripWidth, style.Font.Size, style.MarginLeft);
            style.MarginRight = ApplyMarginLength(computed.GetValue("margin-right"), stripWidth, style.Font.Size, style.MarginRight);
            style.MarginTop = ApplyMarginLength(computed.GetValue("margin-top"), stripHeight, style.Font.Size, style.MarginTop);
            style.MarginBottom = ApplyMarginLength(computed.GetValue("margin-bottom"), stripHeight, style.Font.Size, style.MarginBottom);
            style.PaddingLeft = ApplyLength(computed.GetValue("padding-left"), stripWidth, style.Font.Size, style.PaddingLeft);
            style.PaddingRight = ApplyLength(computed.GetValue("padding-right"), stripWidth, style.Font.Size, style.PaddingRight);
            // Paged margin contexts use their containing height for vertical percentages.
            style.PaddingTop = ApplyLength(computed.GetValue("padding-top"), stripHeight, style.Font.Size, style.PaddingTop);
            style.PaddingBottom = ApplyLength(computed.GetValue("padding-bottom"), stripHeight, style.Font.Size, style.PaddingBottom);
            if (HtmlCssBoxStrokeParser.TryParseBorder(computed, stripWidth, style.Font.Size, _rootFontSize,
                    paperWidth, paperHeight, paperWidth, paperHeight, style.Color,
                    out HtmlRenderBorderEdges borders, out string detail, _activeCharacterAdvance)) {
                style.Borders = borders;
            } else style.UnsupportedBorderPaint = detail;
            ApplyBorderRadii(computed, style);
            style.ZIndex = NormalizeCssValue(computed.GetValue("z-index"), "auto");
            return new HtmlPageMarginIntrinsicHeights(intrinsicHeight, intrinsicMinHeight, intrinsicMaxHeight);
        } finally {
            _viewportWidth = previousViewportWidth;
            _viewportHeight = previousViewportHeight;
            _activeContainerWidth = previousWidth;
            _activeContainerHeight = previousHeight;
            _activeCharacterAdvance = previousAdvance;
            _activeUprightVerticalText = previousUpright;
        }

        // The margin strip is always definite, so percentages in fit-content() resolve at once.
        HtmlRenderIntrinsicWidth? ReadPageMarginIntrinsicWidth(string property) =>
            ReadIntrinsicWidth(computed.GetValue(property), stripWidth, style.Font.Size, allowPercentage: true);

        double? ReadPageMarginHeight(string property, out HtmlRenderIntrinsicWidth? intrinsic) {
            string value = computed.GetValue(property).Trim();
            intrinsic = ReadIntrinsicWidth(value, stripHeight, style.Font.Size, allowPercentage: true);
            return intrinsic.HasValue ? null : ReadVerticalLength(value, null, stripHeight, style.Font.Size);
        }
    }
}

/// <summary>Content-based heights of a page-margin box, whose lines run along the height in vertical text.</summary>
internal readonly record struct HtmlPageMarginIntrinsicHeights(
    HtmlRenderIntrinsicWidth? Height, HtmlRenderIntrinsicWidth? Minimum, HtmlRenderIntrinsicWidth? Maximum);
