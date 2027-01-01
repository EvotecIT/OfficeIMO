using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void AddGeneratedInlineRun(
        IElement element,
        HtmlPseudoElementKind kind,
        double width,
        double? containingHeight,
        HtmlRenderBoxStyle parentStyle,
        string? link,
        double inheritedPaintOffsetX,
        double inheritedPaintOffsetY,
        ICollection<HtmlInlineRun> runs) {
        if (!_generatedContent.TryGetContent(element, kind, out HtmlGeneratedContent content)
            || !_styleResolver.TryResolvePseudo(element, kind, width, parentStyle, out HtmlRenderBoxStyle style)
            || style.Display == "none") {
            return;
        }
        if (CanPositionGeneratedContentLocally(style, parentStyle)) return;

        string source = DescribePseudoSource(element, kind);
        ReportUnsupportedGeneratedLayout(style, content, source);
        ResolvePositionPaintOffset(style, width, containingHeight, source, out double offsetX, out double offsetY);
        if (content.Fragments.Count == 1
            && content.Fragments[0].Kind == HtmlGeneratedContentFragmentKind.Text
            && content.Fragments[0].Value.Length == 0
            && style.Display is "inline-block" or "inline-flex" or "inline-grid") {
            double boxWidth = ResolveBoxWidth(Math.Max(1D, width - style.MarginLeft - style.MarginRight), style);
            double boxHeight = ResolveBoxHeight(0D, boxWidth, style);
            var visuals = new List<HtmlRenderVisual>();
            AddGeneratedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element, source);
            AddGeneratedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element, source);
            var box = new HtmlRenderFlowBlock(
                style.MarginLeft + boxWidth + style.MarginRight,
                Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom),
                visuals,
                style.BreakBefore,
                style.BreakAfter,
                style.AvoidBreakInside,
                source);
            runs.Add(new HtmlInlineRun(box, style, link, source,
                inheritedPaintOffsetX + offsetX, inheritedPaintOffsetY + offsetY, element) {
                HasEmptyInlineBlockBaseline = style.Display == "inline-block" && !IsVerticalWritingMode(style.WritingMode)
                    && style.MarginTop == 0D && style.MarginBottom == 0D
            });
            return;
        }
        if (style.Display is "inline-block" or "inline-flex" or "inline-grid") {
            HtmlRenderFlowBlock box = CreateGeneratedInlineBox(element, style, content, link, source, width, GetGeneratedSemanticSourceOrder(element, kind));
            runs.Add(new HtmlInlineRun(box, style, link, source,
                inheritedPaintOffsetX + offsetX, inheritedPaintOffsetY + offsetY, element));
            return;
        }
        HtmlInlineEdgeScope? edges = style.FloatSide == "none" && style.Position is not ("absolute" or "fixed")
            ? ResolveInlineEdgeScope(element, style, inheritedPaintOffsetX + offsetX, source) : null;
        if (edges != null) runs.Add(CreateInlineEdgeBoundary(edges, true, link, inheritedPaintOffsetX + offsetX, inheritedPaintOffsetY + offsetY));
        AddGeneratedInlineFragments(
            content,
            element,
            style,
            link,
            source,
            width,
            inheritedPaintOffsetX + offsetX,
            inheritedPaintOffsetY + offsetY,
            runs,
            retainCasingContext: true, semanticSourceOrder: GetGeneratedSemanticSourceOrder(element, kind), edgesPaintedAround: edges != null,
            lineWritingMode: parentStyle.WritingMode);
        if (edges != null) runs.Add(CreateInlineEdgeBoundary(edges, false, link, inheritedPaintOffsetX + offsetX, inheritedPaintOffsetY + offsetY));
    }

    private void AddGeneratedContentBlock(
        ICollection<HtmlRenderFlowBlock> blocks,
        IElement element,
        HtmlPseudoElementKind kind,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        InlineFloatContext floats,
        double flowY) {
        if (!_generatedContent.TryGetContent(element, kind, out HtmlGeneratedContent content)
            || !_styleResolver.TryResolvePseudo(element, kind, containingWidth, parentStyle, out HtmlRenderBoxStyle style)
            || style.Display == "none") {
            return;
        }
        if (CanPositionGeneratedContentLocally(style, parentStyle)) return;

        if (style.ClearSide != "none" && !style.Display.StartsWith("inline", StringComparison.Ordinal)) {
            // The usual clearfix: the generated box moves below the floats and takes the end of its host along.
            // Its own top margin may already reach that far.
            double floatBottom = floats.Clearance(style.ClearSide);
            double clearance = floatBottom - flowY - style.MarginTop;
            if (floatBottom > 0D && clearance > 0D) blocks.Add(CreateFloatClearanceBlock(containingWidth, clearance));
        }

        if (style.Display is "inline-block" or "inline-flex" or "inline-grid") {
            string source = DescribePseudoSource(element, kind);
            string? link = string.Equals(element.TagName, "a", StringComparison.OrdinalIgnoreCase)
                ? ResolveSafeLink(element.GetAttribute("href"), element)
                : null;
            HtmlRenderFlowBlock box = CreateGeneratedInlineBox(element, style, content, link, source, containingWidth, GetGeneratedSemanticSourceOrder(element, kind));
            ReportUnsupportedGeneratedLayout(style, content, source);
            blocks.Add(ApplyPositioning(box, style, containingWidth, ResolveContainingBlockHeight(parentStyle), source));
            return;
        }
        blocks.Add(CreateGeneratedContentBlock(element, kind, containingWidth, parentStyle, style, content));
    }

    private HtmlRenderFlowBlock CreateGeneratedContentBlock(
        IElement element,
        HtmlPseudoElementKind kind,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        HtmlRenderBoxStyle style,
        HtmlGeneratedContent content) {

        string source = DescribePseudoSource(element, kind);
        ReportUnsupportedGeneratedLayout(style, content, source);
        if (style.HasIntrinsicWidths) {
            var measured = new List<HtmlInlineRun>();
            AddGeneratedInlineFragments(content, element, style, null, source, containingWidth, 0D, 0D, measured, insideGeneratedBox: true);
            style = ResolveGeneratedIntrinsicWidths(ApplyScopedFontFallbacks(measured), style, containingWidth);
        }
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        if (style.MarginLeftAuto || style.MarginRightAuto || style.StartsAtRight) {
            style = style.Clone();
            ApplyHorizontalAutoMarginFreeSpace(style, containingWidth - style.MarginLeft - style.MarginRight - boxWidth);
        }
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        string? link = string.Equals(element.TagName, "a", StringComparison.OrdinalIgnoreCase)
            ? ResolveSafeLink(element.GetAttribute("href"), element)
            : null;
        bool paintsBlockBox = style.Display is "block" or "flow-root" or "list-item" or "flex" or "grid";
        var runs = new List<HtmlInlineRun>();
        AddGeneratedInlineFragments(content, element, style, link, source, contentWidth, 0D, 0D, runs,
            insideGeneratedBox: paintsBlockBox, semanticSourceOrder: GetGeneratedSemanticSourceOrder(element, kind),
            lineWritingMode: style.WritingMode);
        runs = ApplyScopedFontFallbacks(runs);
        bool vertical = IsVerticalWritingMode(style.WritingMode);
        bool fillsLines = IsVerticalWritingMode(parentStyle.WritingMode) && !style.ExplicitHeight.HasValue;
        double linesOffset = 0D;
        double lineLength = !vertical ? contentWidth : fillsLines
            ? ConstrainVerticalLineLength(containingWidth - style.MarginTop - style.MarginBottom - style.VerticalInsets, style)
            : ResolveVerticalInlineExtent(style, parentStyle);
        HtmlInlineLayout inline = LayoutGeneratedBoxContent(runs, lineLength, style, element, out double itemOffset);
        if (vertical) {
            if (!fillsLines && !style.ExplicitHeight.HasValue)
                lineLength = ConstrainVerticalLineLength(MaximumVerticalSourceRight(inline.Visuals), style);
            if (!style.ExplicitWidth.HasValue) boxWidth = ResolveBoxWidth(availableWidth, ApplyVerticalContentWidth(style, inline.Height), allowZeroWidth: true);
            if (StartsVerticalBlocksAtRight(style.WritingMode)) linesOffset = boxWidth - style.HorizontalInsets - inline.Height;
            inline = TransformSidewaysVerticalInlineLayout(inline, style, element, lineLength);
        }
        double boxHeight = ResolveBoxHeight(inline.Height, boxWidth, style);
        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        if (paintsBlockBox) AddGeneratedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element, source);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft + itemOffset + linesOffset;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop
            + ResolveGeneratedFlexCrossOffset(style, boxHeight - style.VerticalInsets - inline.Height);
        foreach (HtmlRenderVisual visual in inline.Visuals) {
            visuals.Add(visual.Translate(contentX, contentY, visuals.Count));
        }
        if (paintsBlockBox) AddGeneratedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element, source);

        IEnumerable<double> breakOffsets = inline.BreakOffsets
            .Select(offset => contentY + offset)
            .Concat(new[] { outerHeight });
        var block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            source,
            breakOffsets,
            inline.BreakOffsets.Select(offset => contentY + offset),
            style.Orphans,
            style.Widows,
            pageName: style.PageName ?? parentStyle.PageName);
        return ApplyPositioning(block, style, containingWidth, ResolveContainingBlockHeight(parentStyle), source);
    }

    private static bool CanPositionGeneratedContentLocally(HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle) =>
        style.Position == "absolute"
        // An absolutely positioned box is blockified, so inline display is the usual case.
        && (style.Display is "block" or "flow-root" or "list-item" or "inline" or "inline-block"
            or "flex" or "inline-flex" or "grid" or "inline-grid")
        && (parentStyle.IsPositionedLayer || parentStyle.Position is "relative" or "sticky" or "absolute" or "fixed")
        && (parentStyle.Display is "block" or "flow-root" or "list-item" or "inline-block"
            or "flex" or "inline-flex" or "grid" or "inline-grid");

    private bool TryGetLocallyPositionedGeneratedContentZIndex(
        IElement element,
        HtmlPseudoElementKind kind,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        out int zIndex) {
        zIndex = 0;
        if (!IncludeColumnGeneratedContent(element, kind)
            || !_generatedContent.TryGetContent(element, kind, out _)
            || !_styleResolver.TryResolvePseudo(element, kind, containingWidth, parentStyle, out HtmlRenderBoxStyle style)
            || !CanPositionGeneratedContentLocally(style, parentStyle)) return false;
        zIndex = ResolvePositionedZIndex(element, style);
        return true;
    }

    private void AppendLocallyPositionedGeneratedContent(
        IElement element,
        HtmlPseudoElementKind kind,
        double containingWidth,
        double containingHeight,
        double originX,
        double originY,
        HtmlRenderBoxStyle parentStyle,
        ICollection<HtmlRenderVisual> visuals) {
        if (!_generatedContent.TryGetContent(element, kind, out HtmlGeneratedContent content)
            || !_styleResolver.TryResolvePseudo(element, kind, containingWidth, parentStyle, out HtmlRenderBoxStyle style)
            || !CanPositionGeneratedContentLocally(style, parentStyle)) return;

        string source = DescribePseudoSource(element, kind);
        style = style.Clone();
        style.Display = style.Display switch {
            "inline" or "inline-block" => "block",
            "inline-flex" => "flex",
            "inline-grid" => "grid",
            string display => display
        };
        ReportUnsupportedGeneratedLayout(style, content, source);
        double? left = ResolveOutOfFlowInset(style.Left, containingWidth, style, source, "left");
        double? right = ResolveOutOfFlowInset(style.Right, containingWidth, style, source, "right");
        double? top = ResolveOutOfFlowInset(style.Top, containingHeight, style, source, "top");
        double? bottom = ResolveOutOfFlowInset(style.Bottom, containingHeight, style, source, "bottom");
        _styleResolver.ApplyPositionedPercentages(element, style, containingWidth, containingHeight,
            (left ?? 0D) + (right ?? 0D), (top ?? 0D) + (bottom ?? 0D), kind);
        // Opposite insets stretch an automatic size; one inset leaves it to shrink to its content.
        if (!style.ExplicitWidth.HasValue && left.HasValue && right.HasValue)
            SetPositionedExplicitWidth(style, containingWidth - left.Value - right.Value);
        if (!style.ExplicitHeight.HasValue && top.HasValue && bottom.HasValue)
            SetPositionedExplicitHeight(style, containingHeight - top.Value - bottom.Value);
        string? link = string.Equals(element.TagName, "a", StringComparison.OrdinalIgnoreCase)
            ? ResolveSafeLink(element.GetAttribute("href"), element)
            : null;
        HtmlRenderFlowBlock block = CreateGeneratedInlineBox(element, style, content, link, source,
            Math.Max(1D, containingWidth - (left ?? 0D) - (right ?? 0D)), GetGeneratedSemanticSourceOrder(element, kind));
        // Auto insets on both sides keep the static position: the start of the parent's content box, or where a flex or grid parent aligns it.
        bool rightToLeft = string.Equals(parentStyle.Direction, "rtl", StringComparison.OrdinalIgnoreCase);
        PositionedPoint staticPoint = parentStyle.Display switch {
            "flex" or "inline-flex" => ResolveFlexStaticPoint(style, block, containingWidth, containingHeight, parentStyle,
                HtmlRenderStyleResolver.DescribeSource(element)),
            "grid" or "inline-grid" => ResolveGridStaticPoint(style, block, containingWidth, containingHeight, parentStyle, rightToLeft: rightToLeft),
            _ => new PositionedPoint(rightToLeft ? containingWidth - parentStyle.PaddingRight - block.Width : parentStyle.PaddingLeft, parentStyle.PaddingTop)
        };
        double x = left ?? (right.HasValue ? containingWidth - right.Value - block.Width : staticPoint.X);
        double y = top ?? (bottom.HasValue ? containingHeight - bottom.Value - block.Height : staticPoint.Y);
        x += ResolvePositionedAutoMarginOffset(left, right, containingWidth, block.Width, style.MarginLeftAuto, style.MarginRightAuto);
        y += ResolvePositionedAutoMarginOffset(top, bottom, containingHeight, block.Height, style.MarginTopAuto, style.MarginBottomAuto);
        foreach (HtmlRenderVisual visual in block.Visuals) {
            visuals.Add(visual.Translate(originX + x, originY + y, visuals.Count).IdentifyOutOfFlowPaint());
        }
    }

    private void AddGeneratedInlineFragments(
        HtmlGeneratedContent content,
        IElement element,
        HtmlRenderBoxStyle style,
        string? link,
        string source,
        double containingWidth,
        double paintOffsetX,
        double paintOffsetY,
        ICollection<HtmlInlineRun> runs,
        bool insideGeneratedBox = false,
        bool edgesPaintedAround = false,
        bool retainCasingContext = false, int? semanticSourceOrder = null,
        string? lineWritingMode = null) {
        // The outer box owns the originating element's inline paint and hit area.
        // Its anonymous contents must not capture those ancestors a second time.
        IElement? runOwner = insideGeneratedBox ? null : element;
        int? sourceOrder = semanticSourceOrder ?? GetSemanticSourceOrder(element);
        for (int index = 0; index < content.Fragments.Count; index++) {
            HtmlGeneratedContentFragment fragment = content.Fragments[index];
            bool contextOnly = style.Font.Size <= 0D;
            if (contextOnly && fragment.Kind != HtmlGeneratedContentFragmentKind.Image
                && (fragment.Kind != HtmlGeneratedContentFragmentKind.Text || !retainCasingContext)) continue;
            string fragmentSource = fragment.Kind == HtmlGeneratedContentFragmentKind.Text
                ? source
                : source + ":content-" + fragment.Kind.ToString().ToLowerInvariant()
                    + "[" + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + "]";
            if (fragment.Kind == HtmlGeneratedContentFragmentKind.Text) {
                // Segment breaks become spaces before text-transform, as source text does.
                string text = ApplyTextTransform(style.CollapseSegmentBreaks ? ReplaceSegmentBreaks(fragment.Value) : fragment.Value, style);
                if (text.Length > 0) {
                    HtmlInlineRun TextRun(string value) => new(value, style, link, fragmentSource, paintOffsetX, paintOffsetY, runOwner) {
                        IsTextTransformContextOnly = contextOnly,
                        SemanticSourceOrder = sourceOrder
                    };
                    if (style.PreserveLineBreaks && !style.PreserveWhitespace && !contextOnly && text.IndexOfAny(SegmentBreakCharacters) >= 0) {
                        // Generated line feeds (content: "A\A B") break pre-line text like source line feeds.
                        AddPreservedLineBreakRuns(text, value => runs.Add(TextRun(value)), () => runs.Add(TextRun("\u2028")));
                    } else {
                        runs.Add(TextRun(text));
                    }
                }
                continue;
            }

            if (fragment.Kind == HtmlGeneratedContentFragmentKind.Leader) {
                runs.Add(new HtmlInlineRun(
                    string.Empty,
                    style,
                    link,
                    fragmentSource,
                    paintOffsetX,
                    paintOffsetY,
                    runOwner,
                    logicalText: string.Empty,
                    leaderPattern: fragment.Value) { SemanticSourceOrder = sourceOrder });
                continue;
            }

            if (fragment.Kind == HtmlGeneratedContentFragmentKind.TargetPage) {
                int pageNumber = _generatedContent.TryGetTargetPage(fragment.Value, out int resolvedPage) ? resolvedPage + _options.PageNumberOffset : 8888;
                string counterStyle = string.IsNullOrWhiteSpace(fragment.Format) ? "decimal" : fragment.Format!;
                string pageText = _counterStyles.TryFormat(pageNumber, counterStyle, out string custom, out _)
                    ? custom
                    : HtmlCounterStyleFormatter.TryFormat(pageNumber, counterStyle, out string standard, out _)
                        ? standard
                        : pageNumber.ToString(System.Globalization.CultureInfo.InvariantCulture);
                runs.Add(new HtmlInlineRun(pageText, style, link, fragmentSource, paintOffsetX, paintOffsetY, runOwner) { SemanticSourceOrder = sourceOrder });
                continue;
            }

            IDocument? owner = element.Owner;
            if (owner == null) continue;
            IElement imageElement = owner.CreateElement("img");
            if (sourceOrder.HasValue) _semanticSourceOrders[imageElement] = (sourceOrder.Value, sourceOrder.Value);
            imageElement.SetAttribute("src", fragment.Value);
            // A replaced child inherits text properties, not the pseudo box's
            // authored dimensions, margins, decoration or paint effects.
            bool ownsNoEdges = insideGeneratedBox || edgesPaintedAround;
            HtmlRenderBoxStyle imageStyle = ownsNoEdges
                ? _styleResolver.Resolve(imageElement, containingWidth, style)
                : style;
            if (ownsNoEdges) {
                // The anonymous child has no computed entry, so carry the two
                // inherited image properties without copying noninherited box values.
                imageStyle.ApplyEmbeddedImageOrientation = style.ApplyEmbeddedImageOrientation;
                imageStyle.ImageResolutionDpi = style.ImageResolutionDpi;
                if (edgesPaintedAround) imageStyle.TableVerticalAlignment = style.TableVerticalAlignment;
            }
            double imageWidth = ResolveFloatingImageOuterWidth(imageElement, imageStyle);
            HtmlRenderFlowBlock image = LayoutImage(imageElement, imageWidth, imageStyle, link);
            if (lineWritingMode != null) image = OrientAtomicInVerticalLine(image, imageWidth, lineWritingMode, fragmentSource);
            runs.Add(new HtmlInlineRun(
                image,
                imageStyle,
                link,
                fragmentSource,
                paintOffsetX,
                paintOffsetY,
                runOwner,
                isReplacedImage: true));
        }
    }

    private void AddGeneratedBoxPaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        IElement element,
        string source) {
        if (!style.PaintVisible) return;
        HtmlResolvedBorderRadii radii = ResolveBoxRadii(style, width, height, element, source);
        AddOuterBoxShadows(visuals, style, x, y, width, height, radii, element, source);
        AddBoxBackgroundCore(visuals, style, x, y, width, height, style.BorderInsets, radii, HtmlRenderStyleResolver.DescribeSource(element), source, source);
        AddInsetBoxShadows(visuals, style, x, y, width, height, style.BorderInsets, radii, element, source);
        AddBorderPaint(visuals, style, x, y, width, height, radii, element, source);
    }

    private void AddGeneratedBoxOutlinePaint(
        ICollection<HtmlRenderVisual> visuals,
        HtmlRenderBoxStyle style,
        double x,
        double y,
        double width,
        double height,
        IElement element,
        string source) {
        if (!style.PaintVisible) return;
        HtmlResolvedBorderRadii radii = ResolveBoxRadii(style, width, height, element, source);
        AddOutlinePaint(visuals, style, x, y, width, height, radii, element, source);
    }

    private static string DescribePseudoSource(IElement element, HtmlPseudoElementKind kind) =>
        HtmlRenderStyleResolver.DescribeSource(element)
        + (kind switch {
            HtmlPseudoElementKind.Before => "::before",
            HtmlPseudoElementKind.After => "::after",
            HtmlPseudoElementKind.Marker => "::marker",
            HtmlPseudoElementKind.FootnoteCall => "::footnote-call",
            HtmlPseudoElementKind.FirstLetter => "::first-letter",
            _ => "::footnote-marker"
        });

    /// <summary>
    /// Lays out the lines of a generated box. In a flex or grid box the text forms one item, which is placed as a whole
    /// and keeps the authored text alignment between its own lines.
    /// </summary>
    private HtmlInlineLayout LayoutGeneratedBoxContent(IReadOnlyList<HtmlInlineRun> runs, double contentWidth, HtmlRenderBoxStyle style,
        IElement? element, out double itemOffset) {
        itemOffset = 0D;
        bool grid = style.Display is "grid" or "inline-grid";
        if (!grid && style.Display is not ("flex" or "inline-flex")) return LayoutInlineRuns(runs, contentWidth, style, element);
        bool column = style.FlexDirection.StartsWith("column", StringComparison.Ordinal);
        string placement = grid ? style.JustifyItems is "normal" or "legacy" ? style.JustifyContent : style.JustifyItems
            : column ? style.AlignItems : style.JustifyContent;
        if ((grid || column) && placement is ("normal" or "stretch")) return LayoutInlineRuns(runs, contentWidth, style, element);
        double itemWidth = Math.Min(contentWidth, Math.Max(1D, MeasureGeneratedShrinkToFitWidth(runs, style, contentWidth)));
        bool rightToLeft = string.Equals(style.Direction, "rtl", StringComparison.OrdinalIgnoreCase);
        double share = placement is "center" or "space-around" or "space-evenly" ? 0.5D
            : placement is "left" or "right" ? placement == "right" ? 1D : 0D
            : IsPlacedAtAxisEnd(placement, !grid && style.FlexDirection == "row-reverse") != rightToLeft ? 1D : 0D;
        itemOffset = (contentWidth - itemWidth) * share;
        return LayoutInlineRuns(runs, itemWidth, style, element);
    }

    private double MeasureGeneratedShrinkToFitWidth(IEnumerable<HtmlInlineRun> runs, HtmlRenderBoxStyle style, double availableWidth) {
        (double minimum, double maximum) = MeasureGeneratedContentWidths(runs, style);
        return Math.Min(maximum, Math.Max(minimum, availableWidth));
    }

    private HtmlRenderBoxStyle ResolveGeneratedIntrinsicWidths(IEnumerable<HtmlInlineRun> runs, HtmlRenderBoxStyle style, double containingWidth) {
        (double minimum, double maximum) = MeasureGeneratedContentWidths(runs, style);
        return ApplyIntrinsicWidthValues(style, minimum, maximum, containingWidth);
    }

    private (double Minimum, double Maximum) MeasureGeneratedContentWidths(IEnumerable<HtmlInlineRun> runs, HtmlRenderBoxStyle style) {
        var intrinsic = new List<IntrinsicTextRun> { IntrinsicTextRun.ParagraphStart(style) };
        foreach (HtmlInlineRun run in runs) {
            if (run.AtomicBlock != null) intrinsic.Add(IntrinsicTextRun.Replaced(run.AtomicBlock.Width, run.Style));
            else if (run.Text.Length > 0) intrinsic.Add(new IntrinsicTextRun(run.Text, run.Style));
        }
        IReadOnlyList<IntrinsicTextRun> normalized = NormalizeIntrinsicTextRuns(intrinsic);
        return (MeasureMinContentRuns(normalized), MeasureMaxContentRuns(normalized));
    }

    // start and end follow the writing direction, while flex-start, flex-end and the default follow the flex axis.
    private static bool IsPlacedAtAxisEnd(string placement, bool reversedAxis) => placement switch {
        "start" or "left" or "right" => false,
        "end" => true,
        "flex-end" => !reversedAxis,
        _ => reversedAxis
    };

    private static double ResolveGeneratedFlexCrossOffset(HtmlRenderBoxStyle style, double freeSpace) {
        if (style.Display is not ("flex" or "inline-flex" or "grid" or "inline-grid")) return 0D;
        bool grid = style.Display is "grid" or "inline-grid";
        string block = grid ? style.AlignItems is "normal" ? style.AlignContent : style.AlignItems
            : style.FlexDirection.StartsWith("column", StringComparison.Ordinal) ? style.JustifyContent : style.AlignItems;
        return block switch {
            "center" or "space-around" or "space-evenly" => freeSpace / 2D,
            _ => IsPlacedAtAxisEnd(block, !grid && style.FlexDirection == "column-reverse") ? freeSpace : 0D
        };
    }

    private void ReportUnsupportedGeneratedLayout(HtmlRenderBoxStyle style, HtmlGeneratedContent content, string source) {
        // Text and counters share one anonymous item. An image beside them is an item of its own, and explicit grid tracks are not sized.
        string display = style.Display;
        bool mixed = content.Fragments.Count > 1 && content.Fragments.Any(fragment => fragment.Kind == HtmlGeneratedContentFragmentKind.Image);
        bool tracks = display is "grid" or "inline-grid" && (style.GridTemplateColumns != "none" || style.GridTemplateRows != "none");
        if (!mixed && !tracks) return;
        if (display == "flex" || display == "inline-flex") {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.FlexLayoutPending, "Flex layout is not yet active for generated content that mixes images and text; it uses normal flow.", OfficeDiagnosticSeverity.Warning, source);
        } else if (display == "grid" || display == "inline-grid") {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.GridLayoutPending, "Grid layout is not yet active for generated content with explicit tracks or with images beside text; its content fills the box.", OfficeDiagnosticSeverity.Warning, source);
        }
    }
}
