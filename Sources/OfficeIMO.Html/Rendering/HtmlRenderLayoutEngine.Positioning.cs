using AngleSharp.Dom;
using System.Globalization;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock ApplyElementPositioning(
        HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        double containingWidth,
        double? containingHeight,
        IElement element) {
        HtmlRenderFlowBlock linked = AttachAnchorBoxFragment(OrderBoxFlowPaint(block), style, containingWidth, element);
        HtmlRenderFlowBlock effected = ApplyElementPaintEffects(linked, style, containingWidth, element, out bool effectStackingContext);
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        if (_usesBlendModes && !effectStackingContext && (style.Position is "fixed" or "sticky"
            || style.Position is "relative" or "absolute" && !style.ZIndex.Equals("auto", StringComparison.OrdinalIgnoreCase))) {
            IReadOnlyList<HtmlRenderVisual> isolated = IsolateBlending(effected.Visuals, source);
            if (!ReferenceEquals(isolated, effected.Visuals)) effected = effected.WithVisuals(isolated);
        }
        HtmlRenderFlowBlock positioned = ApplyPositioning(effected, style, containingWidth, containingHeight, source);
        if (style.Position == "relative" || style.Position == "sticky") {
            return positioned.WithStacking(ResolvePositionedZIndex(element, style), GetPositionedSourceOrder(element));
        }
        return effectStackingContext
            ? positioned.WithStacking(0, GetPositionedSourceOrder(element))
            : positioned;
    }

    private HtmlRenderFlowBlock AttachAnchorBoxFragment(
        HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        double containingWidth,
        IElement element) {
        if (!string.Equals(element.LocalName, "a", StringComparison.OrdinalIgnoreCase)
            || !style.PaintVisible) return block;
        string? link = ResolveSafeLink(element.GetAttribute("href"), element);
        if (link == null) return block;
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double width = ResolveBoxWidth(availableWidth, style);
        double height = block.Height - style.MarginTop - style.MarginBottom;
        if (width <= 0D || height <= 0D) return block;
        var visuals = new List<HtmlRenderVisual>(block.Visuals) {
            new HtmlRenderAnchorFragment(GetSemanticNodeId(element), link,
                ResolveAnchorLinkContents(element),
                style.MarginLeft, style.MarginTop, width, height,
                block.Visuals.Count, HtmlRenderStyleResolver.DescribeSource(element))
        };
        return block.WithVisuals(visuals);
    }

    private static string? ResolveAnchorLinkContents(IElement anchor) {
        string? text = anchor.TextContent?.Trim();
        return string.IsNullOrEmpty(text) ? null : text;
    }

    private HtmlRenderFlowBlock ApplyPositioning(
        HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        double containingWidth,
        double? containingHeight,
        string source) {
        ResolvePositionPaintOffset(style, containingWidth, containingHeight, source, out double offsetX, out double offsetY);
        return Math.Abs(offsetX) <= 0.0001D && Math.Abs(offsetY) <= 0.0001D
            ? block
            : block.TranslateRelativePaint(offsetX, offsetY);
    }

    private void ResolvePositionPaintOffset(
        HtmlRenderBoxStyle style,
        double containingWidth,
        double? containingHeight,
        string source,
        out double offsetX,
        out double offsetY) {
        offsetX = 0D;
        offsetY = 0D;
        if (style.Position == "static") return;
        if (style.Position == "sticky") {
            if (_reportedStickySources.Add(source)) {
                _diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.PositionStickyStatic,
                    "CSS sticky positioning was captured at its stable static document position.",
                    OfficeDiagnosticSeverity.Information,
                    source,
                    "position=sticky");
            }
            return;
        }
        if (style.Position != "relative") {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.PositioningModeUnsupported,
                "CSS " + style.Position + " positioning is not yet active; the element used normal flow.",
                OfficeDiagnosticSeverity.Warning,
                source,
                "position=" + style.Position);
            return;
        }

        offsetX = ResolvePositionAxis(style.Left, style.Right, containingWidth, style, source, "left", "right");
        offsetY = ResolvePositionAxis(style.Top, style.Bottom, containingHeight, style, source, "top", "bottom");
        if (Math.Abs(offsetY) > 0.0001D) _hasRelativePagedPaint = true;
    }

    private int ResolvePositionedZIndex(IElement element, HtmlRenderBoxStyle style) {
        if (string.Equals(style.ZIndex, "auto", StringComparison.OrdinalIgnoreCase)) return 0;
        if (int.TryParse(style.ZIndex, NumberStyles.Integer, CultureInfo.InvariantCulture, out int zIndex)) return zIndex;
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.PositionZIndexPending,
            "A positioned z-index was not an integer and used the auto stacking level.",
            OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(element),
            "z-index=" + style.ZIndex);
        return 0;
    }

    private int GetPositionedSourceOrder(IElement element) {
        if (_positionedSourceOrdersByElement.TryGetValue(element, out int sourceOrder)) return sourceOrder;
        sourceOrder = _positionedSourceOrder++;
        _positionedSourceOrdersByElement[element] = sourceOrder;
        return sourceOrder;
    }

    private double ResolvePositionAxis(
        string leadingValue,
        string trailingValue,
        double? reference,
        HtmlRenderBoxStyle style,
        string source,
        string leadingProperty,
        string trailingProperty) {
        if (!IsAutoInset(leadingValue)) {
            return TryResolvePositionInset(leadingValue, reference, style, source, leadingProperty, out double leading)
                ? leading
                : 0D;
        }

        if (!IsAutoInset(trailingValue)) {
            return TryResolvePositionInset(trailingValue, reference, style, source, trailingProperty, out double trailing)
                ? -trailing
                : 0D;
        }

        return 0D;
    }

    private bool TryResolvePositionInset(
        string value,
        double? reference,
        HtmlRenderBoxStyle style,
        string source,
        string property,
        out double resolved) {
        resolved = 0D;
        bool percentage = value.EndsWith("%", StringComparison.Ordinal);
        if (percentage && !reference.HasValue) {
            ReportUnsupportedPositionInset(source, property, value, "the containing block has automatic height");
            return false;
        }

        double lengthReference = reference ?? 0D;
        if (TryResolveLength(value, lengthReference, style, out resolved)) {
            return true;
        }

        ReportUnsupportedPositionInset(source, property, value, "the inset length is outside the active CSS length model");
        return false;
    }

    private void ReportUnsupportedPositionInset(string source, string property, string value, string reason) {
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.PositionInsetUnsupported,
            "A relative-position inset used zero offset because " + reason + ".",
            OfficeDiagnosticSeverity.Warning,
            source,
            property + "=" + value);
    }

    private static bool IsAutoInset(string value) =>
        string.IsNullOrWhiteSpace(value) || string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase);

    private static double? ResolveContainingBlockHeight(HtmlRenderBoxStyle style) => style.DefiniteContentHeight;
}
