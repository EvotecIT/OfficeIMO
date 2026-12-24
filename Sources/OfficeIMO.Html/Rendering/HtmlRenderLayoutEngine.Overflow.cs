using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock ApplyOverflowToSpecializedBlock(
        HtmlRenderFlowBlock block,
        HtmlRenderBoxStyle style,
        IElement element,
        double containingWidth,
        double? usedBorderBoxWidth = null) {
        if (style.OverflowX == "visible" && style.OverflowY == "visible") return block;
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = usedBorderBoxWidth ?? ResolveBoxWidth(availableWidth, style);
        double boxHeight = Math.Max(0.01D, block.Height - style.MarginTop - style.MarginBottom);
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        return block.WithVisuals(Clip(block.Visuals), style.OverflowY == "visible" ? null : block.Height);

        List<HtmlRenderVisual> Clip(IReadOnlyList<HtmlRenderVisual> visuals) {
            var outside = new List<HtmlRenderVisual>();
            var content = new List<HtmlRenderVisual>();
            var outlines = new List<HtmlRenderVisual>();
            foreach (HtmlRenderVisual visual in visuals) {
                if (IsOwnBoxPaint(visual)) {
                    List<HtmlRenderVisual> target = visual.PaintPhase == HtmlRenderPaintPhase.Outline ? outlines : outside;
                    target.Add(visual.Translate(0D, 0D, target.Count));
                } else if (HoldsOwnBoxPaint(visual)) {
                    // The element's semantic group encloses its box paint and its content, so only the content inside is clipped.
                    outside.Add(visual.CopyStackingContextTo(visual is HtmlRenderSemanticGroup group
                        ? group.ProjectPaint(Clip(group.Visuals), 0D, 0D, outside.Count)
                        : ((HtmlRenderLayoutRegion)visual).ProjectPaint(Clip(((HtmlRenderLayoutRegion)visual).Visuals), 0D, 0D, outside.Count)));
                } else {
                    content.Add(visual.Translate(0D, 0D, content.Count));
                }
            }
            AppendOverflowContent(
                outside,
                content,
                style,
                element,
                style.MarginLeft + style.BorderLeftWidth,
                style.MarginTop + style.BorderTopWidth,
                Math.Max(0.01D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
                Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth));
            foreach (HtmlRenderVisual outline in outlines) outside.Add(outline.Translate(0D, 0D, outside.Count));
            return outside;
        }

        bool IsOwnBoxPaint(HtmlRenderVisual visual) =>
            ReferenceEquals(visual.BoxPaintOwner, element)
            // Rules draw their line without a box of their own.
            || element.LocalName == "hr" && (visual is HtmlRenderShape || visual is HtmlRenderLayoutBox)
                && string.Equals(visual.Source, source, StringComparison.Ordinal)
                && Math.Abs(visual.X - style.MarginLeft) <= 0.0001D
                && Math.Abs(visual.Y - style.MarginTop) <= 0.0001D
                && Math.Abs(visual.Width - boxWidth) <= 0.0001D
                && Math.Abs(visual.Height - boxHeight) <= 0.0001D;

        bool HoldsOwnBoxPaint(HtmlRenderVisual visual) {
            IReadOnlyList<HtmlRenderVisual>? children = (visual as HtmlRenderSemanticGroup)?.Visuals ?? (visual as HtmlRenderLayoutRegion)?.Visuals;
            return children != null && string.Equals(visual.Source, source, StringComparison.Ordinal)
                && children.Any(child => ReferenceEquals(child.BoxPaintOwner, element) || HoldsOwnBoxPaint(child));
        }
    }

    private void ReportUnsupportedOverflowValues(IElement element, HtmlRenderBoxStyle style) {
        if ((style.UnsupportedOverflowX.Length > 0 || style.UnsupportedOverflowY.Length > 0)
            && _reportedOverflowValueFallbacks.Add(element)) {
            var details = new List<string>(2);
            if (style.UnsupportedOverflowX.Length > 0) details.Add("overflow-x=" + style.UnsupportedOverflowX);
            if (style.UnsupportedOverflowY.Length > 0) details.Add("overflow-y=" + style.UnsupportedOverflowY);
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.OverflowValueUnsupported,
                "An overflow value used the visible fallback.",
                OfficeDiagnosticSeverity.Warning,
                HtmlRenderStyleResolver.DescribeSource(element),
                string.Join(";", details.Distinct(StringComparer.Ordinal)));
        }
        if (style.UnsupportedOverflowClipMargin.Length > 0
            && _reportedOverflowClipMarginFallbacks.Add(element)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.OverflowClipMarginValueUnsupported,
                "An overflow-clip-margin value used its initial padding-box zero fallback.",
                OfficeDiagnosticSeverity.Warning,
                HtmlRenderStyleResolver.DescribeSource(element),
                "overflow-clip-margin=" + style.UnsupportedOverflowClipMargin);
        }
    }

    private void AppendOverflowContent(
        ICollection<HtmlRenderVisual> target,
        IReadOnlyList<HtmlRenderVisual> content,
        HtmlRenderBoxStyle style,
        IElement element,
        double clipX,
        double clipY,
        double clipWidth,
        double clipHeight,
        bool propagateViewportOverflow = true) {
        bool clipHorizontal = style.OverflowX != "visible";
        bool clipVertical = style.OverflowY != "visible";
        // The propagated root overflow belongs to the viewport, not a second clip
        // on the body/root box. This also applies to flex, grid and column roots.
        if ((!clipHorizontal && !clipVertical)
            || propagateViewportOverflow && ReferenceEquals(element, _viewportOverflowElement)) {
            foreach (HtmlRenderVisual visual in content) target.Add(visual.Translate(0D, 0D, target.Count));
            return;
        }

        ResolveOverflowClipEdge(style, ref clipX, ref clipY, ref clipWidth, ref clipHeight);
        if (ShouldReportOverflowSnapshot(content, style, clipX, clipY, clipWidth, clipHeight)
            && _reportedOverflowScrollSnapshots.Add(element)) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.OverflowScrollSnapshot,
                "A scrollable overflow box was clipped at its initial static scroll position without interactive scrollbars.",
                OfficeDiagnosticSeverity.Information,
                HtmlRenderStyleResolver.DescribeSource(element),
                "overflow-x=" + style.OverflowX + ";overflow-y=" + style.OverflowY);
        }

        if (content.Count == 0) return;
        if (clipHorizontal && clipVertical
            && style.OverflowX != "clip" && style.OverflowY != "clip") {
            string source = HtmlRenderStyleResolver.DescribeSource(element);
            double borderBoxWidth = clipWidth + style.BorderLeftWidth + style.BorderRightWidth;
            double borderBoxHeight = clipHeight + style.BorderTopWidth + style.BorderBottomWidth;
            HtmlResolvedBorderRadii radii = ResolveBoxRadii(style, borderBoxWidth, borderBoxHeight, element, source)
                .Inset(style.BorderLeftWidth, style.BorderTopWidth, style.BorderRightWidth, style.BorderBottomWidth, clipWidth, clipHeight)
                .Normalize(clipWidth, clipHeight);
            if (!radii.IsZero) {
                target.Add(new HtmlRenderPathClipGroup(
                    clipX,
                    clipY,
                    CreateBoxClipPath(Math.Max(0.01D, clipWidth), Math.Max(0.01D, clipHeight), radii),
                    content,
                    target.Count,
                    source));
                return;
            }
        }
        target.Add(new HtmlRenderClipGroup(
            clipX,
            clipY,
            Math.Max(0.01D, clipWidth),
            Math.Max(0.01D, clipHeight),
            clipHorizontal,
            clipVertical,
            content,
            target.Count,
            HtmlRenderStyleResolver.DescribeSource(element)));
    }

    private static void ResolveOverflowClipEdge(
        HtmlRenderBoxStyle style,
        ref double clipX,
        ref double clipY,
        ref double clipWidth,
        ref double clipHeight) {
        if (style.OverflowX == "clip") {
            ResolveOverflowClipAxis(
                style.OverflowClipMarginBox,
                style.OverflowClipMargin,
                style.PaddingLeft,
                style.PaddingRight,
                style.BorderLeftWidth,
                style.BorderRightWidth,
                ref clipX,
                ref clipWidth);
        }
        if (style.OverflowY == "clip") {
            ResolveOverflowClipAxis(
                style.OverflowClipMarginBox,
                style.OverflowClipMargin,
                style.PaddingTop,
                style.PaddingBottom,
                style.BorderTopWidth,
                style.BorderBottomWidth,
                ref clipY,
                ref clipHeight);
        }
    }

    private static void ResolveOverflowClipAxis(
        string box,
        double margin,
        double paddingStart,
        double paddingEnd,
        double borderStart,
        double borderEnd,
        ref double origin,
        ref double size) {
        if (box == "content-box") {
            origin += paddingStart;
            size -= paddingStart + paddingEnd;
        } else if (box == "border-box") {
            origin -= borderStart;
            size += borderStart + borderEnd;
        }
        origin -= margin;
        size = Math.Max(0.01D, size + margin * 2D);
    }

    private static bool ShouldReportOverflowSnapshot(
        IReadOnlyList<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double clipX,
        double clipY,
        double clipWidth,
        double clipHeight) {
        bool horizontalScroll = style.OverflowX == "scroll";
        bool verticalScroll = style.OverflowY == "scroll";
        double right = clipX + clipWidth;
        double bottom = clipY + clipHeight;
        foreach (HtmlRenderVisual visual in visuals) {
            if (style.OverflowX == "auto" && (visual.X < clipX - 0.0001D || visual.X + visual.Width > right + 0.0001D)) horizontalScroll = true;
            if (style.OverflowY == "auto" && (visual.Y < clipY - 0.0001D || visual.Y + visual.Height > bottom + 0.0001D)) verticalScroll = true;
            if (horizontalScroll && verticalScroll) break;
        }
        return horizontalScroll || verticalScroll;
    }
}
