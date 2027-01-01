using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool TryAddFlexNode(
        INode node,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        ref int sourceIndex,
        ICollection<FlexItem> items,
        ICollection<HtmlCssRunningStringAssignment>? runningElementAssignments,
        bool registerOutOfFlowElements) {
        if (IsClosedDisclosureChild(node)) return true;
        if (node is IText text) {
            if (string.IsNullOrWhiteSpace(text.Data) || parentStyle.Font.Size <= 0D) return true;
            string source = HtmlRenderStyleResolver.DescribeSource(text.ParentElement ?? throw new InvalidOperationException("A flex text node has no parent element.")) + "::anonymous-flex-item";
            IElement owner = text.ParentElement!;
            items.Add(new FlexItem(text.Data, owner, source, ResolveAncestorLink(owner), CreateAnonymousFlexStyle(parentStyle), sourceIndex++, paintAnonymousBox: false) { SemanticSourceOrder = GetSemanticSourceOrder(text) });
            return true;
        }

        if (!(node is IElement element) || IsOutsideContentFlow(element)) return true;
        EnsureDepth(depth, element);
        HtmlRenderBoxStyle style = _styleResolver.Resolve(element, containingWidth, parentStyle);
        style = PrepareButtonChildStyle(element, style);
        if (style.Display == "none") return true;
        if (HtmlCssRunningElementParser.TryParsePosition(style.Position, out string runningElementName)) {
            if (runningElementAssignments != null) {
                foreach (HtmlCssRunningStringAssignment assignment in CaptureRunningElement(
                    element,
                    runningElementName,
                    containingWidth,
                    style,
                    parentStyle,
                    depth + 1,
                    sourceIndex)) {
                    runningElementAssignments.Add(assignment);
                }
            }
            sourceIndex++;
            return true;
        }
        if (style.Display == "contents") {
            FlattenedSemanticBoundary boundary = CreateFlattenedSemanticBoundary(element, style);
            int boundarySourceIndex = sourceIndex;
            var flattenedItems = new List<FlexItem>();
            AddGeneratedFlexItem(element, HtmlPseudoElementKind.Before, containingWidth, style, ref sourceIndex, flattenedItems);
            foreach (INode child in element.ChildNodes) {
                if (!TryAddFlexNode(child, containingWidth, style, depth + 1, ref sourceIndex, flattenedItems,
                    runningElementAssignments, registerOutOfFlowElements)) return false;
            }
            AddGeneratedFlexItem(element, HtmlPseudoElementKind.After, containingWidth, style, ref sourceIndex, flattenedItems);
            for (int index = 0; index < flattenedItems.Count; index++) {
                FlexItem flattenedItem = flattenedItems[index];
                flattenedItem.FlattenedSemanticPlacements.Add(new FlattenedSemanticPlacement(boundary, index == 0, boundarySourceIndex));
                items.Add(flattenedItem);
            }
            return true;
        }

        if (style.Position == "absolute" || style.Position == "fixed") {
            if (registerOutOfFlowElements) RegisterOutOfFlowElement(element.ParentElement ?? element, element, style, parentStyle, depth);
            return true;
        }
        if (style.Position != "static" && style.Position != "relative" && style.Position != "sticky") return false;
        items.Add(new FlexItem(element, BlockifyFlexItemStyle(style), sourceIndex++) {
            SemanticSourceOrder = GetSemanticSourceOrder(element),
            ParentStyle = parentStyle
        });
        return true;
    }

    private void AddGeneratedFlexItem(
        IElement element,
        HtmlPseudoElementKind kind,
        double containingWidth,
        HtmlRenderBoxStyle parentStyle,
        ref int sourceIndex,
        ICollection<FlexItem> items) {
        // An empty string still generates a box, such as the lines of a divider. Content without text, such as an image, has no item yet.
        if (!_generatedContent.TryGetContent(element, kind, out HtmlGeneratedContent generated)
            || generated.Text.Length == 0 && generated.Fragments.Any(fragment => fragment.Kind != HtmlGeneratedContentFragmentKind.Text)
            || !_styleResolver.TryResolvePseudo(element, kind, containingWidth, parentStyle, out HtmlRenderBoxStyle style)
            || style.Display == "none") {
            return;
        }
        // An out-of-flow box never takes space from the real items. Text without a nearby containing block stays readable in the flow.
        if (CanPositionGeneratedContentLocally(style, parentStyle)
            || style.Position is "absolute" or "fixed" && generated.Text.Length == 0) return;

        string source = DescribePseudoSource(element, kind);
        if (generated.Fragments.Any(fragment => fragment.Kind == HtmlGeneratedContentFragmentKind.Image)) {
            _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.FlexLayoutPending, "A generated flex item with an image and text keeps only its text.",
                OfficeDiagnosticSeverity.Warning, source, null, OfficeConversionLossKind.Omission);
        } else {
            ReportUnsupportedGeneratedLayout(style, generated, source);
        }
        if (style.HasIntrinsicWidths) {
            var runs = new List<HtmlInlineRun>();
            AddGeneratedInlineFragments(generated, element, style, null, source, containingWidth, 0D, 0D, runs, insideGeneratedBox: true);
            style = ResolveGeneratedIntrinsicWidths(ApplyScopedFontFallbacks(runs), style, containingWidth);
        }
        items.Add(new FlexItem(
            generated.Text,
            element,
            source,
            ResolveAncestorLink(element),
            BlockifyFlexItemStyle(style),
            sourceIndex++,
            paintAnonymousBox: true) { SemanticSourceOrder = GetGeneratedSemanticSourceOrder(element, kind) });
    }

    private HtmlRenderFlowBlock LayoutFlexItem(FlexItem item, double containingWidth, HtmlRenderBoxStyle parentStyle, int depth,
        PagedFloatBoundary? pageBoundary = null, bool retainsPageBoundaries = true) {
        using var pageBoundaries = new DescendantPageBoundaryScope(this, retainsPageBoundaries);
        if (item.Element != null && _options.Mode == HtmlRenderMode.Paged && (parentStyle.Display is "grid" or "inline-grid"
            || !parentStyle.FlexDirection.StartsWith("column", StringComparison.Ordinal))) _pagedRowItem = item.Element;
        HtmlRenderFlowBlock block = item.Element != null
            ? LayoutElement(item.Element, containingWidth, item.Style, parentStyle, depth, pageBoundary: pageBoundary)
            : LayoutAnonymousFlexItem(item, containingWidth, parentStyle);
        block = ApplyFlexItemSemantics(block, item);
        foreach (FlattenedSemanticPlacement placement in item.FlattenedSemanticPlacements) {
            block = ApplyFlattenedSemanticBoundary(block, placement.Boundary, placement.FirstFragment, placement.LogicalOrder);
        }
        return block;
    }

    /// <summary>Returns the style with the padding and borders of the item, which a form control adds to the authored ones.</summary>
    private HtmlRenderBoxStyle ResolveFlexItemInsetStyle(FlexItem item, HtmlRenderBoxStyle style) =>
        item.Element != null && IsFormControlElement(item.TagName) && !IsInputType(item.Element, "image")
            ? CreateFormControlStyle(item.Element, style)
            : style;

    private void ApplyRowFlexMainSize(FlexItem item) {
        if (item.Element == null && !item.PaintAnonymousBox) return;
        HtmlRenderBoxStyle style = item.Style.Clone();
        double targetBoxWidth = Math.Max(0.01D, item.MainSize - style.MarginLeft - style.MarginRight);
        double horizontalInsets = ResolveFlexItemInsetStyle(item, style).HorizontalInsets;
        style.ExplicitWidth = style.BorderBox
            ? targetBoxWidth
            : Math.Max(0.01D, targetBoxWidth - horizontalInsets);
        if (string.Equals(item.TagName, "table", StringComparison.OrdinalIgnoreCase)) {
            // Flex sizing has already applied these bounds to the allocated border box.
            // LayoutTable consumes that allocation in the effective box-sizing coordinates.
            style.MinWidth = null;
            style.MaxWidth = null;
        }
        style.ExplicitWidthUsesPercentage = false;
        item.Style = style;
    }

    private HtmlRenderFlowBlock LayoutAnonymousFlexItem(FlexItem item, double containingWidth, HtmlRenderBoxStyle parentStyle) {
        HtmlRenderBoxStyle style = item.Style;
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableWidth, style);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        IReadOnlyList<HtmlInlineRun> runs = style.Font.Size <= 0D
            ? Array.Empty<HtmlInlineRun>()
            : CreateAnonymousTextRuns(ApplyTextTransform(item.AnonymousText, style), style, item.Link, item.Source);
        double itemOffset = 0D;
        HtmlInlineLayout inline = item.PaintAnonymousBox
            ? LayoutGeneratedBoxContent(runs, contentWidth, style, null, out itemOffset)
            : LayoutInlineRuns(runs, contentWidth, style);
        double boxHeight = ResolveBoxHeight(inline.Height, boxWidth, style);
        double outerHeight = Math.Max(0.01D, style.MarginTop + boxHeight + style.MarginBottom);
        var visuals = new List<HtmlRenderVisual>();
        if (item.PaintAnonymousBox) AddGeneratedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, item.SourceElement, item.Source);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft + itemOffset;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop
            + (item.PaintAnonymousBox ? ResolveGeneratedFlexCrossOffset(style, boxHeight - style.VerticalInsets - inline.Height) : 0D);
        foreach (HtmlRenderVisual visual in inline.Visuals) visuals.Add(visual.Translate(contentX, contentY, visuals.Count));
        if (item.PaintAnonymousBox) AddGeneratedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, item.SourceElement, item.Source);
        IEnumerable<double> breakOffsets = inline.BreakOffsets.Select(offset => contentY + offset).Concat(new[] { outerHeight });
        var block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            item.Source,
            breakOffsets,
            inline.BreakOffsets.Select(offset => contentY + offset),
            style.Orphans,
            style.Widows,
            pageName: style.PageName ?? parentStyle.PageName);
        return ApplyPositioning(block, style, containingWidth, ResolveContainingBlockHeight(parentStyle), item.Source);
    }

    private string? ResolveAncestorLink(IElement element) {
        for (IElement? current = element; current != null; current = current.ParentElement) {
            if (string.Equals(current.TagName, "a", StringComparison.OrdinalIgnoreCase)) {
                return ResolveSafeLink(current.GetAttribute("href"), current);
            }
        }

        return null;
    }

    private static HtmlRenderBoxStyle CreateAnonymousFlexStyle(HtmlRenderBoxStyle parentStyle) =>
        CreateAnonymousBoxStyle(parentStyle, "block", parentStyle.SemanticRole == "form-control" ? "form-control" : "anonymous-flex-item");

    /// <summary>Inherits resolved text and table formatting while leaving anonymous box geometry and paint at their initial values.</summary>
    private static HtmlRenderBoxStyle CreateAnonymousBoxStyle(HtmlRenderBoxStyle parentStyle, string display, string semanticRole) => new HtmlRenderBoxStyle {
        Display = display,
        Font = parentStyle.Font,
        FontSizeContext = parentStyle.FontSizeContext,
        FontDescriptor = parentStyle.FontDescriptor,
        PaintVisible = parentStyle.PaintVisible,
        UnderlineStyle = parentStyle.UnderlineStyle,
        StrikethroughStyle = parentStyle.StrikethroughStyle,
        OverlineStyle = parentStyle.OverlineStyle,
        DecorationGeometry = parentStyle.DecorationGeometry,
        DecorationInkSkipping = parentStyle.DecorationInkSkipping,
        DecorationColor = parentStyle.DecorationColor,
        Baseline = parentStyle.Baseline,
        BaselineLevel = parentStyle.BaselineLevel,
        BaselineScale = parentStyle.BaselineScale,
        BaselineOffset = parentStyle.BaselineOffset,
        FontVariant = parentStyle.FontVariant,
        ApproximateSmallCaps = parentStyle.ApproximateSmallCaps,
        Language = parentStyle.Language,
        Color = parentStyle.Color,
        Alignment = parentStyle.Alignment,
        JustifyText = parentStyle.JustifyText,
        TextAlignJustify = parentStyle.TextAlignJustify,
        TextJustifyNone = parentStyle.TextJustifyNone,
        ComputedTextAlignLast = parentStyle.ComputedTextAlignLast,
        TextAlignLast = parentStyle.TextAlignLast,
        TextJustifyMode = parentStyle.TextJustifyMode,
        LineHeight = parentStyle.LineHeight,
        UsesNaturalLineHeight = parentStyle.UsesNaturalLineHeight,
        InlineAlignmentLineHeight = parentStyle.InlineAlignmentLineHeight,
        PreserveWhitespace = parentStyle.PreserveWhitespace,
        PreserveLineBreaks = parentStyle.PreserveLineBreaks,
        CollapseSegmentBreaks = parentStyle.CollapseSegmentBreaks,
        WhiteSpaceCollapse = parentStyle.WhiteSpaceCollapse,
        TextWrapStyle = parentStyle.TextWrapStyle,
        TextTransform = parentStyle.TextTransform,
        SemanticRole = semanticRole,
        Orphans = parentStyle.Orphans,
        Widows = parentStyle.Widows,
        PageName = parentStyle.PageName,
        CharacterAdvance = parentStyle.CharacterAdvance,
        LetterSpacing = parentStyle.LetterSpacing,
        WordSpacing = parentStyle.WordSpacing,
        TextIndent = parentStyle.TextIndent,
        BreakSpaces = parentStyle.BreakSpaces,
        PreventTextWrapping = parentStyle.PreventTextWrapping,
        TabSize = parentStyle.TabSize,
        TabSizeIsLength = parentStyle.TabSizeIsLength,
        TextFeatureSettings = parentStyle.TextFeatureSettings,
        FontPalette = parentStyle.FontPalette,
        UnsynthesizedStyles = parentStyle.UnsynthesizedStyles,
        Direction = parentStyle.Direction,
        WritingMode = parentStyle.WritingMode,
        TextOrientation = parentStyle.TextOrientation,
        RubyPosition = parentStyle.RubyPosition,
        RubyAlign = parentStyle.RubyAlign,
        OverflowWrap = parentStyle.OverflowWrap,
        WordBreak = parentStyle.WordBreak,
        Hyphens = parentStyle.Hyphens,
        HyphenateCharacter = parentStyle.HyphenateCharacter,
        HyphenateMinimumWordLength = parentStyle.HyphenateMinimumWordLength,
        HyphenateMinimumPrefixLength = parentStyle.HyphenateMinimumPrefixLength,
        HyphenateMinimumSuffixLength = parentStyle.HyphenateMinimumSuffixLength,
        HyphenateLimitLines = parentStyle.HyphenateLimitLines,
        HyphenateLimitLast = parentStyle.HyphenateLimitLast,
        HyphenateLimitZone = parentStyle.HyphenateLimitZone,
        TextShadows = parentStyle.TextShadows,
        TextPaint = parentStyle.TextPaint,
        TextShadowLayerCount = parentStyle.TextShadowLayerCount,
        UnsupportedTextShadow = parentStyle.UnsupportedTextShadow,
        BorderCollapse = parentStyle.BorderCollapse,
        BorderSpacingX = parentStyle.BorderSpacingX,
        BorderSpacingY = parentStyle.BorderSpacingY,
        CaptionSide = parentStyle.CaptionSide
    };

    private static HtmlRenderBoxStyle BlockifyFlexItemStyle(HtmlRenderBoxStyle style) {
        string display;
        switch (style.Display) {
            case "inline-flex": display = "flex"; break;
            case "inline-grid": display = "grid"; break;
            // The margins of the content stay inside a box that lays out its own flow.
            case "block":
            case "inline":
            case "inline-block": display = "flow-root"; break;
            default: return style;
        }

        HtmlRenderBoxStyle blockified = style.Clone();
        blockified.Display = display;
        return blockified;
    }
}
