using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddInlineBlockRun(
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
        HtmlRenderBoxStyle blockStyle = BlockifyFlexItemStyle(ResolveOrdinaryIntrinsicWidths(element, inlineStyle, availableWidth, depth));
        double outerWidth = ResolvePositionedOuterWidth(element, blockStyle, availableWidth, null, null, depth);
        if (!blockStyle.HasIntrinsicWidths) outerWidth = Math.Min(Math.Max(1D, availableWidth), outerWidth);
        if (!blockStyle.ExplicitWidth.HasValue) {
            blockStyle = blockStyle.Clone();
            SetPositionedExplicitWidth(blockStyle, outerWidth);
        }

        HtmlRenderFlowBlock atomic = LayoutVerticalAtomic(element, outerWidth, blockStyle, parentStyle, depth + 1,
            atomic: IsVerticalWritingMode(parentStyle.WritingMode));
        // The length of a vertical line limits the height of the box, not its width, so the box is turned by the width it is painted with.
        double usedWidth = blockStyle.MarginLeft + ResolveBoxWidth(outerWidth, blockStyle) + blockStyle.MarginRight;
        atomic = OrientAtomicInVerticalLine(atomic, usedWidth, parentStyle.WritingMode, HtmlRenderStyleResolver.DescribeSource(element));
        var run = new HtmlInlineRun(
            atomic,
            inlineStyle,
            link,
            HtmlRenderStyleResolver.DescribeSource(element),
            inheritedPaintOffsetX,
            inheritedPaintOffsetY,
            element,
            atomicBaseline: IsVerticalWritingMode(inlineStyle.WritingMode) && !IsVerticalWritingMode(parentStyle.WritingMode)
                ? atomic.Height : ResolveInlineBoxBaseline(atomic, inlineStyle));
        run.HasEmptyInlineBlockBaseline = atomic.KnownNoInFlowLineBoxes
            && !IsVerticalWritingMode(inlineStyle.WritingMode)
            && inlineStyle.MarginTop == 0D && inlineStyle.MarginBottom == 0D
            && inlineStyle.FloatSide == "none" && inlineStyle.Position is "static" or "relative";
        runs.Add(run);
    }
}
