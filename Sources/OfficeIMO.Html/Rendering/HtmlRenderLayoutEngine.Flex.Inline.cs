using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddInlineFlexRun(
        IElement element,
        double availableWidth,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        HtmlRenderBoxStyle inlineStyle,
        string? link,
        double inheritedPaintOffsetX,
        double inheritedPaintOffsetY,
        ICollection<HtmlInlineRun> runs) {
        using var pageBoundaries = new DescendantPageBoundaryScope(this, retainsPageBoundaries: false);
        HtmlRenderBoxStyle flexStyle = BlockifyFlexItemStyle(ResolveIntrinsicWidths(element, inlineStyle, availableWidth, depth));
        double outerWidth = ResolveInlineFlexWidth(element, availableWidth, flexStyle, depth + 1);
        if (!flexStyle.ExplicitWidth.HasValue) {
            flexStyle = flexStyle.Clone();
            double targetBoxWidth = Math.Max(0.01D, outerWidth - flexStyle.MarginLeft - flexStyle.MarginRight);
            flexStyle.ExplicitWidth = flexStyle.BorderBox
                ? targetBoxWidth
                : Math.Max(0.01D, targetBoxWidth - flexStyle.HorizontalInsets);
        }

        HtmlRenderFlowBlock atomic = LayoutElement(element, outerWidth, flexStyle, parentStyle, depth + 1);
        runs.Add(new HtmlInlineRun(
            atomic,
            inlineStyle,
            link,
            HtmlRenderStyleResolver.DescribeSource(element),
            inheritedPaintOffsetX,
            inheritedPaintOffsetY,
            element,
            atomicBaseline: ResolveInlineBoxBaseline(atomic, inlineStyle)));
    }

    private double ResolveInlineFlexWidth(IElement element, double availableWidth, HtmlRenderBoxStyle style, int depth) {
        double availableOuterWidth = Math.Max(1D, availableWidth);
        double availableBoxWidth = Math.Max(1D, availableOuterWidth - style.MarginLeft - style.MarginRight);
        if (style.ExplicitWidth.HasValue) {
            double definite = style.MarginLeft + ResolveBoxWidth(availableBoxWidth, style) + style.MarginRight;
            return style.HasIntrinsicWidths ? definite : Math.Min(availableOuterWidth, definite);
        }

        if (!TryCollectFlexItems(element, availableOuterWidth, style, depth, captureRunningElements: false,
            out List<FlexItem> items, out _, registerOutOfFlowElements: false)) return availableOuterWidth;
        List<FlexItem> ordered = items.OrderBy(item => item.Style.Order).ThenBy(item => item.SourceIndex).ToList();
        double intrinsicContentWidth;
        if (style.FlexDirection == "column" || style.FlexDirection == "column-reverse") {
            intrinsicContentWidth = ordered.Count == 0 ? 1D : ordered.Max(item => ResolveColumnFlexCrossBasis(item, availableBoxWidth));
        } else {
            intrinsicContentWidth = ordered.Sum(item => ResolveFlexIntrinsicItemWidth(item, availableBoxWidth, 0))
                + style.ColumnGap * Math.Max(0, ordered.Count - 1);
        }

        intrinsicContentWidth = IncludeLegendWidth(element, style, availableBoxWidth, depth, 0D, intrinsicContentWidth).Maximum;
        double intrinsicBoxWidth = intrinsicContentWidth + style.HorizontalInsets;
        var intrinsicStyle = style.Clone();
        intrinsicStyle.ExplicitWidth = intrinsicStyle.BorderBox ? intrinsicBoxWidth : intrinsicContentWidth;
        double resolvedBoxWidth = ResolveBoxWidth(availableBoxWidth, intrinsicStyle);
        return Math.Max(1D, Math.Min(availableOuterWidth, style.MarginLeft + resolvedBoxWidth + style.MarginRight));
    }
}
