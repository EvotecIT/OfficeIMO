using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock CreateGeneratedInlineBox(
        IElement element,
        HtmlRenderBoxStyle style,
        HtmlGeneratedContent content,
        string? link,
        string source,
        double containingWidth, int? semanticSourceOrder = null) {
        var runs = new List<HtmlInlineRun>();
        AddGeneratedInlineFragments(content, element, style, link, source, containingWidth, 0D, 0D, runs,
            insideGeneratedBox: true, semanticSourceOrder: semanticSourceOrder);
        return CreateInlineRunBox(element, style, runs, source, containingWidth);
    }

    /// <summary>Resolves the border-box width of a pseudo-element box, shrinking an automatic width to its content.</summary>
    private double ResolveInlineRunBoxWidth(IReadOnlyList<HtmlInlineRun> runs, HtmlRenderBoxStyle style, double containingWidth) {
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        if (style.ExplicitWidth.HasValue) return ResolveBoxWidth(availableWidth, style);
        var intrinsic = new List<IntrinsicTextRun> { IntrinsicTextRun.ParagraphStart(style) };
        foreach (HtmlInlineRun run in runs) {
            if (run.AtomicBlock != null) intrinsic.Add(IntrinsicTextRun.Replaced(run.AtomicBlock.Width, run.Style));
            else if (run.Text.Length > 0) intrinsic.Add(new IntrinsicTextRun(run.Text, run.Style));
        }
        IReadOnlyList<IntrinsicTextRun> normalized = NormalizeIntrinsicTextRuns(intrinsic);
        double contentWidth = Math.Min(MeasureMaxContentRuns(normalized),
            Math.Max(MeasureMinContentRuns(normalized), Math.Max(1D, availableWidth - style.HorizontalInsets)));
        // Reuse the normal width constraints after resolving auto to its shrink-to-fit width.
        HtmlRenderBoxStyle sized = style.Clone();
        SetPositionedExplicitWidth(sized, contentWidth + style.HorizontalInsets + style.MarginLeft + style.MarginRight);
        return ResolveBoxWidth(availableWidth, sized);
    }

    /// <summary>Lays out a pseudo-element's runs in one box with its own background, borders, spacing and overflow.</summary>
    private HtmlRenderFlowBlock CreateInlineRunBox(
        IElement element,
        HtmlRenderBoxStyle style,
        List<HtmlInlineRun> runs,
        string source,
        double containingWidth) {
        runs = ApplyScopedFontFallbacks(runs);
        double boxWidth = ResolveInlineRunBoxWidth(runs, style, containingWidth);

        HtmlInlineLayout inline = LayoutInlineRuns(runs, Math.Max(1D, boxWidth - style.HorizontalInsets), style, element);
        double boxHeight = ResolveBoxHeight(inline.Height, boxWidth, style);
        var visuals = new List<HtmlRenderVisual>();
        AddGeneratedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element, source);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        var contentVisuals = new List<HtmlRenderVisual>();
        foreach (HtmlRenderVisual visual in inline.Visuals) {
            contentVisuals.Add(visual.Translate(contentX, contentY, contentVisuals.Count));
        }
        // A pseudo box has its own overflow even when its originating element propagates overflow to the viewport.
        AppendOverflowContent(visuals, contentVisuals, style, element,
            style.MarginLeft + style.BorderLeftWidth,
            style.MarginTop + style.BorderTopWidth,
            Math.Max(0.01D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
            Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth),
            propagateViewportOverflow: false);
        AddGeneratedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element, source);
        var block = new HtmlRenderFlowBlock(
            style.MarginLeft + boxWidth + style.MarginRight,
            Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom),
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            avoidBreakInside: true,
            source: source);
        // Paint effects need the resolved pseudo width, not the originating element's available width.
        HtmlRenderBoxStyle effectStyle = style.Clone();
        SetPositionedExplicitWidth(effectStyle, block.Width);
        return ApplyPaintEffects(block, effectStyle, containingWidth, source, out _);
    }
}
