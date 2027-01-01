using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Every nested limit lays out its content once more, so only this many levels are resolved.
    private const int MaximumNestedHeightLimits = 32;
    private int _heightLimitDepth;

    /// <summary>Whether a height is set, as a length or as the height of the content, and so is not stretched.</summary>
    private static bool HasAuthoredHeight(HtmlRenderBoxStyle style) => style.ExplicitHeight.HasValue || style.IntrinsicHeight;

    private static bool HasContentHeightLimits(IElement element, HtmlRenderBoxStyle style) =>
        (style.IntrinsicMinHeight || style.IntrinsicMaxHeight)
        && (style.ExplicitHeight.HasValue || style.AspectRatio.HasValue || style.IntrinsicMinHeight && style.MaxHeight.HasValue)
        && !IsReplacedImageElement(element) && (!IsFormControlElement(element.LocalName) || UsesButtonChildLayout(element))
        && style.Display is not ("table" or "inline-table") && !IsInternalTableDisplay(style.Display);

    /// <summary>Resolves content-based minimum and maximum heights by laying out the box with an automatic height.</summary>
    /// <remarks>An automatic height without a numeric maximum already is the height of the content, which these limits cannot change.</remarks>
    private HtmlRenderBoxStyle ResolveIntrinsicHeightLimits(IElement element, HtmlRenderBoxStyle style, double containingWidth,
        HtmlRenderBoxStyle parentStyle, int depth) {
        if (!HasContentHeightLimits(element, style)) return style;
        if (_heightLimitDepth > MaximumNestedHeightLimits) {
            _styleResolver.ReportUnsupportedIntrinsicDimensions(element, "nested height limits");
            return style;
        }
        HtmlRenderBoxStyle content = WithoutHeightConstraints(style);
        // A negative margin could hide a part of the measured height.
        content.MarginTop = content.MarginBottom = 0D;
        HtmlRenderFlowBlock block = MeasureFlexItem(new FlexItem(element, content, 0), containingWidth, parentStyle, depth,
            retainsPageBoundaries: false, out _);
        double height = Math.Max(0D, (block.UnfragmentedHeight ?? block.Height) - block.MeasuredMargins
            - (style.BorderBox ? 0D : style.VerticalInsets));
        style = style.Clone();
        if (style.IntrinsicMinHeight) style.MinHeight = height;
        if (style.IntrinsicMaxHeight) style.MaxHeight = height;
        style.IntrinsicMinHeight = style.IntrinsicMaxHeight = false;
        return style;
    }

    private static HtmlRenderBoxStyle WithoutHeightConstraints(HtmlRenderBoxStyle style) {
        style = style.Clone();
        style.IntrinsicHeight = style.IntrinsicMinHeight = style.IntrinsicMaxHeight = false;
        style.ExplicitHeight = style.MinHeight = style.MaxHeight = style.AspectRatio = null;
        style.AutoHeightLayoutStretch = false;
        return style;
    }

    private readonly struct HeightLimitScope : IDisposable {
        private readonly HtmlRenderLayoutEngine _engine;
        private readonly FormattingContainerScope _container;

        internal HeightLimitScope(HtmlRenderLayoutEngine engine) {
            _engine = engine;
            _container = engine.EnterFormattingContainer();
            engine._heightLimitDepth++;
        }

        public void Dispose() {
            _engine._heightLimitDepth--;
            _container.Dispose();
        }
    }
}
