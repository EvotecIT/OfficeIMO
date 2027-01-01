using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private static HtmlRenderBoxStyle SuppressContinuationStartDecorations(HtmlRenderBoxStyle style) {
        HtmlRenderBoxStyle continuation = style.Clone();
        continuation.MarginTop = 0D;
        continuation.PaddingTop = 0D;
        continuation.Legend = null;
        continuation.Borders = new HtmlRenderBorderEdges(
            continuation.Borders.Top.WithWidth(0D),
            continuation.Borders.Right,
            continuation.Borders.Bottom,
            continuation.Borders.Left);
        continuation.BreakBefore = HtmlPageBreakTarget.None;
        continuation.StringSet = string.Empty;
        return continuation;
    }

    private HtmlRenderFlowBlock AttachElementMargins(HtmlRenderFlowBlock block, HtmlRenderBoxStyle style, IElement element,
        bool collapsesThrough = false, HtmlCollapsedMargin? topGroup = null, HtmlCollapsedMargin? bottomGroup = null) {
        HtmlRenderFlowBlock attached = block.WithCollapsibleMargins(style.MarginTop, style.MarginBottom, element,
            collapsesThrough, topGroup, bottomGroup);
        attached.AvoidBreakInsideScope = style.AvoidBreakInsideScope != HtmlFragmentationScope.None
            ? style.AvoidBreakInsideScope
            : style.AvoidBreakInside ? HtmlFragmentationScope.All : HtmlFragmentationScope.None;
        IReadOnlyList<HtmlCssRunningStringAssignment> ownAssignments =
            ResolveRunningStringAssignments(element, style, 0D);
        if (style.Legend is { Block.RunningStringAssignments.Count: > 0 } legend)
            ownAssignments = ownAssignments.Concat(legend.Block.RunningStringAssignments
                .Select(assignment => assignment.Translate(style.MarginTop + legend.Y))).ToArray();
        return ownAssignments.Count == 0
            ? attached
            : attached.WithRunningStringAssignments(ownAssignments.Concat(attached.RunningStringAssignments));
    }

    private IReadOnlyList<HtmlCssRunningStringAssignment> ResolveRunningStringAssignments(
        IElement element,
        HtmlRenderBoxStyle style,
        double offset) {
        // Every table cell and block asks; without string-set there is nothing to describe, parse or translate.
        if (HtmlCssRunningStringParser.DeclaresNoAssignments(style.StringSet)) return Array.Empty<HtmlCssRunningStringAssignment>();
        string source = HtmlRenderStyleResolver.DescribeSource(element);
        IReadOnlyList<HtmlCssRunningStringAssignment> ownAssignments = HtmlCssRunningStringParser.ResolveAssignments(
            element,
            style.StringSet,
            _options.MaxRunningStringCharacters,
            count => ChargeLayoutOperations(count, source),
            (contentElement, maximumCharacters, chargeOperations) =>
                ResolveRunningStringContentText(
                    contentElement,
                    style,
                    maximumCharacters,
                    chargeOperations),
            out bool limitExceeded);
        if (limitExceeded) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.RunningStringLimitExceeded,
                "A CSS running-string value exceeded the configured character limit and was omitted.",
                OfficeDiagnosticSeverity.Warning,
                source,
                "limit=" + _options.MaxRunningStringCharacters);
        }
        int documentOrder = GetDocumentOrder(element);
        ownAssignments = ownAssignments
            .Select(assignment => assignment.InDocumentOrder(documentOrder))
            .ToList()
            .AsReadOnly();
        return Math.Abs(offset) <= 0.0001D
            ? ownAssignments
            : ownAssignments.Select(assignment => assignment.Translate(offset)).ToList().AsReadOnly();
    }

    private static bool CanCollapseParentMargin(HtmlRenderBoxStyle style, bool top) {
        if (style.Display != "block" && style.Display != "list-item") return false;
        if (style.OverflowX != "visible" || style.OverflowY != "visible") return false;
        if (top) return style.BorderTopWidth <= 0D && style.PaddingTop <= 0D;
        return style.BorderBottomWidth <= 0D
            && style.PaddingBottom <= 0D
            && !style.ExplicitHeight.HasValue
            && (!style.MinHeight.HasValue || style.MinHeight.Value <= 0D);
    }

    private bool ContainsZeroSizeText(IElement element, HtmlRenderBoxStyle style, double width) {
        foreach (INode node in element.ChildNodes) {
            if (node is IText text) {
                if (HasZeroSizeText(text.Data, style)) return true;
            } else if (node is IElement child && !IsOutsideContentFlow(child)) {
                HtmlRenderBoxStyle childStyle = _styleResolver.Resolve(child, width, style);
                if (IsInFlowInline(childStyle) && ContainsZeroSizeText(child, childStyle, width)) return true;
            }
        }
        return HasGeneratedText(HtmlPseudoElementKind.Before) || HasGeneratedText(HtmlPseudoElementKind.After);

        bool HasGeneratedText(HtmlPseudoElementKind kind) => _generatedContent.TryGet(element, kind, out string generated)
            && _styleResolver.TryResolvePseudo(element, kind, width, style, out HtmlRenderBoxStyle generatedStyle)
            && IsInFlowInline(generatedStyle) && HasZeroSizeText(generated, generatedStyle);
        // Non-breaking and preserved spaces aren't collapsed, so they make a line as well.
        static bool HasZeroSizeText(string text, HtmlRenderBoxStyle textStyle) => textStyle.Font.Size <= 0D
            && (textStyle.PreserveWhitespace ? text : text.Trim(' ', '\t', '\r', '\n', '\f')).Length > 0;
        static bool IsInFlowInline(HtmlRenderBoxStyle inline) => inline.Display == "inline" && inline.FloatSide == "none"
            && inline.Position is not ("absolute" or "fixed");
    }

    // The margins of empty blocks at the start of a box join the margin of the first block with content.
    // On return the index names that block, or the first child that keeps its place when there is none.
    private HtmlCollapsedMargin CollapseLeadingChildMargins(IList<HtmlRenderFlowBlock> children, ref int index,
        bool storesPlacement = true) {
        int start = index;
        var group = new HtmlCollapsedMargin(0D);
        double emptyAdvance = 0D;
        for (; index < children.Count && children[index].HasCollapsibleMargins
            && (index == start || !StartsPageMarginGroup(children[index - 1], children[index])); index++) {
            HtmlRenderFlowBlock child = children[index];
            group = group.Combine(child.CollapsibleMarginTopGroup);
            if (storesPlacement && child.OwnerElement != null) RemoveNormalFlowTopMargin(child.OwnerElement, atStart: index > start);
            if (!child.CollapsesThrough) {
                children[index] = child.AdjustLeadingFlowSpace(group.Value - emptyAdvance)
                    .WithCollapsibleMargins(0D, child.CollapsibleMarginBottom, child.OwnerElement!, bottomGroup: child.CollapsibleMarginBottomGroup);
                break;
            }
            group = group.Combine(child.CollapsibleMarginBottomGroup);
            emptyAdvance += child.NormalFlowAdvance;
            children[index] = WithoutMargins(child, top: 0D);
        }
        return group;
    }

    private HtmlCollapsedMargin CollapseTrailingChildMargins(IList<HtmlRenderFlowBlock> children, int start) {
        int index = children.Count - 1;
        while (index > start && children[index].CollapsesThrough && children[index - 1].HasCollapsibleMargins
            && !StartsPageMarginGroup(children[index - 1], children[index])) index--;

        var group = new HtmlCollapsedMargin(0D);
        for (; index < children.Count; index++) {
            HtmlRenderFlowBlock child = children[index];
            if (child.CollapsesThrough) {
                group = group.Combine(child.CollapsibleMarginTopGroup);
                children[index] = WithoutMargins(child, group.Value);
            } else {
                children[index] = child.AdjustTrailingFlowSpace(child.CollapsibleMarginBottom)
                    .WithCollapsibleMargins(child.CollapsibleMarginTop, 0D, child.OwnerElement!, topGroup: child.CollapsibleMarginTopGroup);
            }
            group = group.Combine(child.CollapsibleMarginBottomGroup);
        }
        return group;
    }

    // Positioned content of an empty block stays at the given distance, although the block takes no room itself.
    private static HtmlRenderFlowBlock WithoutMargins(HtmlRenderFlowBlock empty, double top) {
        HtmlRenderFlowBlock placed = empty.AdjustLeadingFlowSpace(empty.CollapsibleMarginTop - top);
        return placed.AdjustTrailingFlowSpace(placed.NormalFlowAdvance).WithCollapsibleMargins(0D, 0D, empty.OwnerElement!, collapsesThrough: true);
    }

    private static bool CanCollapseThroughEmptyBlock(
        HtmlRenderBoxStyle style,
        bool usesBlockFormatting,
        IReadOnlyList<HtmlRenderFlowBlock> children,
        IReadOnlyList<HtmlRenderVisual> contentVisuals,
        double contentHeight,
        bool hasInFlowLineBoxes) {
        if (style.Display != "block" && style.Display != "list-item" || style.OverflowX != "visible" || style.OverflowY != "visible") return false;
        if (style.BorderTopWidth > 0D || style.BorderBottomWidth > 0D || style.PaddingTop > 0D || style.PaddingBottom > 0D) return false;
        if (style.ExplicitHeight.HasValue || style.AspectRatio.HasValue || style.MinHeight.HasValue && style.MinHeight.Value > 0D) return false;
        if (usesBlockFormatting) return children.Count == 0 || children.All(child => child.CollapsesThrough);
        return !hasInFlowLineBoxes && !contentVisuals.Any(ContainsInFlowPaint) && contentHeight <= 0.0001D;
    }

    private static bool CanUseZeroHeightForMarginCollapse(HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle, double contentHeight) =>
        contentHeight <= 0.0001D
        && (style.Display == "block" || style.Display == "list-item")
        && parentStyle.Display != "flex"
        && parentStyle.Display != "inline-flex"
        && parentStyle.Display != "grid"
        && parentStyle.Display != "inline-grid"
        && style.BorderTopWidth <= 0D
        && style.BorderBottomWidth <= 0D
        && style.PaddingTop <= 0D
        && style.PaddingBottom <= 0D
        && !style.ExplicitHeight.HasValue
        && !style.AspectRatio.HasValue
        && (!style.MinHeight.HasValue || style.MinHeight.Value <= 0D);

    private double FlushInlineNodes(ICollection<HtmlRenderFlowBlock> blocks, List<INode> nodes, double width, HtmlRenderBoxStyle style, IElement sourceElement, int depth, out bool hasInFlowLineBoxes, PagedFloatBoundary? pageBoundary = null, HtmlFloatExclusionHistory? activeFloats = null, ICollection<HtmlFloatExclusion>? emittedFloats = null, double flowOffset = 0D, InlineFloatContext? floatContext = null,
        bool includeGeneratedBefore = false, bool includeGeneratedAfter = false, int skipLogicalCharacters = 0) {
        hasInFlowLineBoxes = false;
        if (nodes.Count == 0) return 0D;
        INode sourceEntry = nodes[0];
        double entryGap = TakeConstrainedScheduledEntryGap(sourceEntry);
        double physicalFlowOffset = flowOffset + entryGap;
        InlineFloatContext? physicalFloats = entryGap > 0.0001D ? floatContext?.At(width, 0D, entryGap) : floatContext;
        HtmlListMarker? marker = blocks.Count == 0 ? TakeLeadingDisclosureMarker(sourceElement, sourceEntry, style, width) : null;
        var outerInlineFlow = _inlineFlow;
        _inlineFlow = IsVerticalWritingMode(style.WritingMode) ? null : (sourceElement, physicalFlowOffset);
        HtmlInlineLayout inline = LayoutInlineNodes(nodes, width, style, depth + 1, marker,
            includeGeneratedBefore || includeGeneratedAfter ? sourceElement : null,
            skipLogicalCharacters, pageBoundary?.Shift(entryGap),
            inheritedFloats: activeFloats?.Count > 0 ? new HtmlFloatExclusionHistory(activeFloats, 0D, -physicalFlowOffset) : null,
            applyTextIndent: blocks.Count == 0 && skipLogicalCharacters == 0, floatContext: physicalFloats,
            includeGeneratedBefore: includeGeneratedBefore, includeGeneratedAfter: includeGeneratedAfter);
        _inlineFlow = outerInlineFlow;
        if (activeFloats != null) {
            foreach (HtmlFloatExclusion exclusion in inline.FloatExclusions) {
                HtmlFloatExclusion positioned = exclusion.Shift(0D, physicalFlowOffset);
                activeFloats.Add(positioned);
                emittedFloats?.Add(positioned);
            }
        }
        if (inline.Height > inline.NormalFlowHeight + 0.0001D) {
            _inlineFloatOverhangs.TryGetValue(sourceElement, out double previousOverhang);
            _inlineFloatOverhangs[sourceElement] = Math.Max(
                previousOverhang,
                inline.Height - inline.NormalFlowHeight);
        }
        hasInFlowLineBoxes = inline.HasInFlowLineBoxes == true
            || inline.InterruptedFlow?.HasZeroHeightOrdinaryContent == true;
        nodes.Clear();
        if (inline.InterruptedFlow != null) {
            inline.InterruptedFlow.SourceEntryNode = sourceEntry;
            HtmlRenderFlowBlock interrupted = ApplyConstrainedScheduledEntryGap(inline.InterruptedFlow, entryGap);
            blocks.Add(interrupted);
            return interrupted.NormalFlowAdvance;
        }
        if (inline.Visuals.Count == 0 && !hasInFlowLineBoxes) return 0D;
        if (IsVerticalWritingMode(style.WritingMode)) inline = TransformSidewaysVerticalInlineLayout(inline, style, sourceElement, width);
        // A floated sibling does not consume normal-flow height before the
        // following block. A block formatting context still contains its float.
        bool containsFloat = EstablishesFloatContainingBlock(style);
        double flowHeight = floatContext != null ? inline.NormalFlowHeight : activeFloats != null && (!containsFloat || HasMultiColumnLayout(style))
            ? inline.NormalFlowHeight : inline.Height;
        var block = new HtmlRenderFlowBlock(
            width,
            flowHeight,
            inline.Visuals,
            HtmlPageBreakTarget.None,
            HtmlPageBreakTarget.None,
            false,
            HtmlRenderStyleResolver.DescribeSource(sourceElement),
            inline.BreakOffsets,
            inline.LineBreakOffsets,
            style.Orphans,
            style.Widows,
            lineBreakGroups: inline.LineBreakGroups,
            continuationGroups: inline.ContinuationGroups,
            trailingGroups: inline.TrailingGroups,
            pageName: style.PageName,
            runningStringAssignments: inline.RunningStringAssignments,
            forcedBreaks: inline.ForcedBreaks,
            layoutViewportWidth: CssViewportWidth,
            layoutViewportHeight: CssViewportHeight,
            pagedPaintExtent: inline.PagedPaintExtent,
            avoidBreakRanges: inline.AvoidBreakRanges,
            safeBreakRanges: inline.SafeBreakRanges,
            // Lines directly in columns can go on in the columns of a page of another width.
            inlineBreakProgress: blocks.Count == 0 && HasMultiColumnLayout(style) ? inline.BreakProgress : null);
        block.HasZeroHeightOrdinaryContent = flowHeight == 0D && inline.HasInFlowLineBoxes == true;
        block.SourceEntryNode = sourceEntry;
        block = ApplyConstrainedScheduledEntryGap(block, entryGap);
        blocks.Add(block);
        return block.Height;
    }

    private static bool EstablishesFloatContainingBlock(HtmlRenderBoxStyle style) =>
        style.Display is "flow-root" or "flex" or "inline-flex" or "grid" or "inline-grid"
        || style.ColumnCount.HasValue || style.ColumnWidth.HasValue
        || style.OverflowX is "auto" or "hidden" or "scroll"
        || style.OverflowY is "auto" or "hidden" or "scroll";

    private bool HasBlockChildren(IElement element, double width, HtmlRenderBoxStyle parentStyle, int depth,
        IEnumerable<INode>? sourceNodes = null, bool includeGeneratedBefore = true, bool includeGeneratedAfter = true) {
        EnsureDepth(depth, element);
        _checkedChildStyles.Clear();
        if (includeGeneratedBefore && IncludeColumnGeneratedContent(element, HtmlPseudoElementKind.Before)
                && HasBlockGeneratedContent(element, HtmlPseudoElementKind.Before, width, parentStyle)
            || includeGeneratedAfter && IncludeColumnGeneratedContent(element, HtmlPseudoElementKind.After)
                && HasBlockGeneratedContent(element, HtmlPseudoElementKind.After, width, parentStyle)) return true;
        foreach (IElement child in (sourceNodes ?? SelectedColumnChildNodes(element)).OfType<IElement>()) {
            if (IsOutsideContentFlow(child)) continue;
            HtmlRenderBoxStyle style = _styleResolver.ResolveRepeatable(child, width, parentStyle,
                out HtmlRenderStyleResolver.WidthIndependentResolution? repeatable);
            if (repeatable != null && _checkedChildStyles.Count < MaximumCheckedChildStyles)
                _checkedChildStyles.Enqueue(new FlowEntryStyle(child, width, parentStyle, style, repeatable));
            if (style.FloatSide != "none") return true;
            if (style.Display == "contents" && HasBlockChildren(child, width, style, depth + 1)) return true;
            if (style.Display != "none" && ShouldExtractOutOfFlow(style) && !UsesInlineStaticPosition(child, style)) return true;
            if (style.Display != "none" && HtmlRenderStyleResolver.IsBlockElement(child, style)) return true;
            if (style.Display != "none" && ContainsFloatingDescendant(child, width, style, depth + 1)) return true;
        }

        return false;
    }

    // Layout resolves the children of a box in the same order right after this check, with the same parent
    // style object and usually the same width. Each style is handed over once, because layout may change it.
    private const int MaximumCheckedChildStyles = 64;
    private readonly Queue<FlowEntryStyle> _checkedChildStyles = new();

    private HtmlRenderBoxStyle ResolveCheckedChildStyle(IElement element, double width, HtmlRenderBoxStyle parentStyle,
        out HtmlRenderStyleResolver.WidthIndependentResolution? repeatable) {
        if (_checkedChildStyles.Count > 0) {
            FlowEntryStyle entry = _checkedChildStyles.Peek();
            if (entry.IsFor(element, width, parentStyle)) {
                _checkedChildStyles.Dequeue();
                if (_styleResolver.TryRestoreResolution(entry.Resolution)) {
                    repeatable = entry.Resolution;
                    return entry.Style;
                }
            }
        }
        return _styleResolver.ResolveRepeatable(element, width, parentStyle, out repeatable);
    }

    private bool HasBlockGeneratedContent(IElement element, HtmlPseudoElementKind kind, double width, HtmlRenderBoxStyle parentStyle) {
        if (!_generatedContent.TryGetContent(element, kind, out _)
            || !_styleResolver.TryResolvePseudo(element, kind, width, parentStyle, out HtmlRenderBoxStyle style)) return false;
        if (CanPositionGeneratedContentLocally(style, parentStyle)) return false;
        return style.Display is "block" or "flow-root" or "list-item" or "flex" or "grid";
    }

    private static bool UsesInlineStaticPosition(IElement element, HtmlRenderBoxStyle style) {
        if (style.Display == "inline-flex" || style.Display == "inline-grid" || style.Display == "inline-block") return true;
        if (style.Display != "inline") return false;
        return style.DisplayWasSpecified || !HtmlRenderStyleResolver.IsDefaultBlockElement(element);
    }

    /// <summary>Applies numeric width constraints with an explicit zero-area profile for generated boxes.</summary>
    private static double ResolveBoxWidth(double availableWidth, HtmlRenderBoxStyle style, bool allowZeroWidth = false) {
        double floor = allowZeroWidth ? 0D : 1D;
        double width = style.ExplicitWidth ?? (style.BorderBox ? availableWidth : Math.Max(floor, availableWidth - style.HorizontalInsets));
        if (!style.BorderBox) width += style.HorizontalInsets;
        if (style.MaxWidth.HasValue) width = Math.Min(width, style.MaxWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        if (style.MinWidth.HasValue) width = Math.Max(width, style.MinWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        return Math.Max(style.HorizontalInsets, Math.Max(floor, width));
    }

    private static double ResolveBoxHeight(double contentHeight, double boxWidth, HtmlRenderBoxStyle style, bool allowZeroHeight = false) {
        return ResolveBoxHeight(contentHeight, boxWidth, style, style.ExplicitHeight, style.MinHeight, style.MaxHeight, allowZeroHeight);
    }

    /// <summary>Applies the shared height equation to numeric or resolved intrinsic constraints.</summary>
    private static double ResolveBoxHeight(double contentHeight, double boxWidth, HtmlRenderBoxStyle style,
        double? explicitHeight, double? minHeight, double? maxHeight, bool allowZeroHeight) {
        double height;
        bool usesAspectRatio = !explicitHeight.HasValue && style.AspectRatio.HasValue;
        if (explicitHeight.HasValue) {
            height = explicitHeight.Value;
        } else if (style.AspectRatio.HasValue) {
            double ratioWidth = style.BorderBox
                ? boxWidth
                : Math.Max(0D, boxWidth - style.HorizontalInsets);
            height = ratioWidth / style.AspectRatio.Value;
            // The automatic minimum height keeps the content inside a box that does not clip or scroll it.
            if (!minHeight.HasValue && style.OverflowY == "visible")
                height = Math.Max(height, contentHeight + (style.BorderBox ? style.VerticalInsets : 0D));
        } else {
            height = contentHeight;
        }
        if (!style.BorderBox || !explicitHeight.HasValue && !usesAspectRatio) height += style.VerticalInsets;
        if (maxHeight.HasValue) height = Math.Min(height, maxHeight.Value + (style.BorderBox ? 0D : style.VerticalInsets));
        if (minHeight.HasValue) height = Math.Max(height, minHeight.Value + (style.BorderBox ? 0D : style.VerticalInsets));
        return Math.Max(style.VerticalInsets, Math.Max(allowZeroHeight ? 0D : 0.01D, height));
    }

    private void ReportUnsupportedLayout(IElement element, HtmlRenderBoxStyle style) {
        string display = style.Display;
        if (display == "flex" || display == "inline-flex") {
            AddUnsupported(HtmlRenderDiagnosticCodes.FlexLayoutPending, "This flex formatting case is not active yet; children use normal flow.", element);
        } else if (display == "grid" || display == "inline-grid") {
            AddUnsupported(HtmlRenderDiagnosticCodes.GridLayoutPending, "Grid layout is not yet active in the direct HTML renderer; children use normal flow.", element);
        }
    }

    private bool ShouldSkipElement(IElement element) {
        if (IsClosedDisclosureChild(element)) return true;
        string tag = element.TagName.ToLowerInvariant();
        if (tag == "input" && string.Equals(element.GetAttribute("type"), "hidden", StringComparison.OrdinalIgnoreCase)) return true;
        return tag == "head" || tag == "style" || tag == "script" || tag == "template" || tag == "noscript" || tag == "meta" || tag == "link" || tag == "title" || tag == "base";
    }

    private void EnsureDepth(int depth, IElement element) {
        if (depth <= _options.MaxLayoutDepth) return;
        throw HtmlDomLimit.Exceeded(
            HtmlRenderDiagnosticCodes.DepthLimitExceeded,
            "HTML layout exceeded the configured maximum depth at " + HtmlRenderStyleResolver.DescribeSource(element) + ".",
            nameof(HtmlRenderOptions.MaxLayoutDepth),
            depth,
            _options.MaxLayoutDepth);
    }

    private HtmlListMarker? ResolveListMarker(IElement element, HtmlRenderBoxStyle style, double containingWidth) {
        // A list item given another display, such as inline-block for a menu, has no marker.
        if (style.Display != "list-item") return null;
        bool hasPseudoStyle = _styleResolver.TryResolvePseudo(
            element, HtmlPseudoElementKind.Marker, containingWidth, style, out HtmlRenderBoxStyle markerStyle);
        if (_generatedContent.Suppresses(element, HtmlPseudoElementKind.Marker)) return null;

        string? markerContent = null;
        if (_generatedContent.TryGetContent(element, HtmlPseudoElementKind.Marker, out HtmlGeneratedContent generatedContent)
            && generatedContent.Fragments.Any(fragment => fragment.Kind != HtmlGeneratedContentFragmentKind.Text)
            && TryCreateGeneratedListMarker(element, markerStyle, containingWidth, generatedContent, out HtmlRenderFlowBlock generatedMarkerBlock)) {
            return new HtmlListMarker(string.Empty, markerStyle, style.ListStylePosition, generatedMarkerBlock);
        }
        if (_generatedContent.TryGet(element, HtmlPseudoElementKind.Marker, out string generatedMarker)) {
            markerContent = ApplyTextTransform(generatedMarker, markerStyle);
        }
        if (markerContent == null && TryCreateListImageMarker(element, style, hasPseudoStyle ? markerStyle : style, containingWidth, out HtmlRenderFlowBlock imageMarker)) {
            return new HtmlListMarker(string.Empty, hasPseudoStyle ? markerStyle : style, style.ListStylePosition, imageMarker);
        }
        if (markerContent == null && string.Equals(style.ListStyleType, "none", StringComparison.OrdinalIgnoreCase)) return null;
        IElement? parent = element.ParentElement;
        if (markerContent == null && parent == null) markerContent = "• ";
        bool ordered = parent != null && string.Equals(parent.TagName, "ol", StringComparison.OrdinalIgnoreCase);
        string listStyle = style.ListStyleType.Length == 0 ? HtmlListSemantics.ResolveDefaultMarkerStyle(element) : style.ListStyleType;
        int ordinal = _counterStyles.TryResolveListOrdinal(element, out int resolvedOrdinal) ? resolvedOrdinal : 1;
        if (markerContent == null) {
            markerContent = _counterStyles.FormatListMarker(ordinal, listStyle, ordered, out bool markerLimited);
            if (markerLimited) ReportCounterRepresentationLimit(element, listStyle);
        }
        if (string.IsNullOrEmpty(markerContent)) return null;
        return new HtmlListMarker(markerContent!, hasPseudoStyle ? markerStyle : style, style.ListStylePosition);
    }

    private bool TryCreateGeneratedListMarker(
        IElement element,
        HtmlRenderBoxStyle markerStyle,
        double containingWidth,
        HtmlGeneratedContent content,
        out HtmlRenderFlowBlock marker) {
        string source = DescribePseudoSource(element, HtmlPseudoElementKind.Marker);
        var runs = new List<HtmlInlineRun>();
        AddGeneratedInlineFragments(content, element, markerStyle, null, source, containingWidth, 0D, 0D, runs);
        runs = ApplyScopedFontFallbacks(runs);
        if (runs.Count == 0) {
            marker = null!;
            return false;
        }

        HtmlInlineLayout inline = LayoutInlineRuns(runs, Math.Max(1D, containingWidth * 0.5D), markerStyle, element);
        (double left, double top, double width, double height) = ResolveSemanticBounds(
            inline.Visuals,
            markerStyle.LineHeight,
            inline.Height);
        var label = new HtmlRenderSemanticGroup(
            HtmlRenderSemanticGroupRole.ListLabel,
            left,
            top,
            width,
            height,
            inline.Visuals,
            0,
            "list-marker");
        marker = new HtmlRenderFlowBlock(
            width,
            Math.Max(0.01D, inline.Height),
            new HtmlRenderVisual[] { label },
            HtmlPageBreakTarget.None,
            HtmlPageBreakTarget.None,
            true,
            source);
        return true;
    }

    private bool TryCreateListImageMarker(
        IElement element,
        HtmlRenderBoxStyle listStyle,
        HtmlRenderBoxStyle markerStyle,
        double containingWidth,
        out HtmlRenderFlowBlock marker) {
        marker = null!;
        if (string.Equals(listStyle.ListStyleImage, "none", StringComparison.OrdinalIgnoreCase)) return false;
        IReadOnlyList<string> sources = HtmlResourcePipeline.ExtractCssUrls(listStyle.ListStyleImage);
        if (sources.Count != 1) return false;
        string sourceDescription = HtmlRenderStyleResolver.DescribeSource(element) + "::marker:list-style-image";
        if (!TryResolveImageSource(sources[0], sourceDescription, out byte[]? bytes, out _, out OfficeImageInfo? imageInfo)
            || bytes == null || imageInfo == null) return false;
        IDocument? owner = element.Owner;
        if (owner == null) return false;
        IElement imageElement = owner.CreateElement("img");
        imageElement.SetAttribute("src", sources[0]);
        var imageStyle = new HtmlRenderBoxStyle {
            Display = "inline",
            PaintVisible = markerStyle.PaintVisible,
            Font = markerStyle.Font,
            Color = markerStyle.Color,
            LineHeight = markerStyle.LineHeight,
            UsesNaturalLineHeight = markerStyle.UsesNaturalLineHeight,
            InlineAlignmentLineHeight = markerStyle.InlineAlignmentLineHeight,
            SemanticRole = "list-marker",
            ApplyEmbeddedImageOrientation = listStyle.ApplyEmbeddedImageOrientation,
            ImageResolutionDpi = listStyle.ImageResolutionDpi
        };
        double imageWidth = ResolveFloatingImageOuterWidth(imageElement, imageStyle);
        HtmlRenderFlowBlock image = LayoutImage(imageElement, imageWidth, imageStyle);
        var markerVisual = new HtmlRenderSemanticGroup(
            HtmlRenderSemanticGroupRole.ListLabel,
            0D,
            0D,
            Math.Max(0.01D, image.Width),
            Math.Max(0.01D, image.Height),
            image.Visuals,
            0,
            "list-marker");
        marker = new HtmlRenderFlowBlock(
            image.Width,
            image.Height,
            new[] { markerVisual },
            HtmlPageBreakTarget.None,
            HtmlPageBreakTarget.None,
            true,
            sourceDescription);
        return true;
    }

    private void ReportCounterRepresentationLimit(IElement element, string style) {
        AddUnsupported(
            HtmlRenderDiagnosticCodes.CounterRepresentationLimitExceeded,
            "A CSS counter representation exceeded the managed rendering budget and used a decimal fallback.",
            element,
            "list-style-type=" + style,
            OfficeConversionLossKind.Approximation);
    }
}
