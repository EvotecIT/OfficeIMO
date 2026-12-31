using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private void ChargeLayoutOperation(string source) {
        ChargeLayoutOperations(1L, source);
    }

    private void ChargeLayoutOperations(long count, string source) {
        _operationBudget.ChargeLayoutOperations(count, _options.MaxLayoutOperations, source);
    }

    private HtmlRenderFlowBlock LayoutElementCore(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        IElement? continuationTarget,
        int continuationLogicalCharacters,
        PagedFloatBoundary? pageBoundary,
        IReadOnlyList<HtmlFloatExclusion>? inheritedFloats,
        ICollection<HtmlFloatExclusion>? emittedFloats, InlineFloatContext? surroundingFloats,
        out ConstrainedEntryRelayoutState? entryRelayout, out ConstrainedInteriorGap? interiorGap) {
        entryRelayout = null;
        interiorGap = null;
        IElement? root = _document.Body ?? _document.DocumentElement;
        if (depth > 0 && ReferenceEquals(element, root) && ReferenceEquals(element, _surfaceRootElement)) {
            style = RootBoxStyle(element, style);
        }
        bool tracksPageViewport = _options.Mode == HtmlRenderMode.Paged
            && depth == 1
            && ReferenceEquals(element.ParentElement, root);
        HtmlRenderFlowBlock StampViewport(HtmlRenderFlowBlock block) =>
            tracksPageViewport
                ? block.WithLayoutViewport(CssViewportWidth, CssViewportHeight)
                : block;
        EnsureDepth(depth, element);
        ChargeLayoutOperation(HtmlRenderStyleResolver.DescribeSource(element));
        if (_deferredColumnWrappers.Contains(element)) {
            // This resolved style belongs to the current element's layout pass.
            // Keep its flex/grid placement and its painted entry in agreement.
            style.MarginTop = 0D;
            style.BreakBefore = HtmlPageBreakTarget.Page;
        }
        bool continuesThisBox = continuationTarget != null
            && ContainsElementOrSelf(element, continuationTarget)
            && (!ReferenceEquals(element, continuationTarget) || continuationLogicalCharacters > 0);
        // Page and continuation reflow can enter here with a fresh style,
        // bypassing normal child placement and its auto-margin preparation.
        if (style.HasIntrinsicWidths && !style.IntrinsicWidthsResolved) {
            style = ResolveOrdinaryIntrinsicWidths(element, style, containingWidth, depth);
            style = ResolveNormalFlowHorizontalAutoMargins(element, style, containingWidth);
        }
        style = ResolveColumnFragmentStyle(element, PrepareButtonChildStyle(element, style));
        if (UsesButtonChildLayout(element) && !style.ExplicitWidth.HasValue) {
            // A native button remains intrinsically sized with display:block.
            // Its descendants still use normal layout, including styled boxes.
            SetPositionedExplicitWidth(style,
                ResolvePositionedOuterWidth(element, style, containingWidth, null, null, depth));
        }
        if (continuesThisBox) style = SuppressContinuationStartDecorations(style);
        _inlineFloatOverhangs.Remove(element);
        ReportUnsupportedFloatValues(element, style);
        ReportUnsupportedOverflowValues(element, style);
        ReportUnsupportedMultiColumnValues(element, style);
        ReportUnrenderedEmbeddedContent(element, style);
        RememberColumnSourceStyle(element, style);
        using OrdinaryPageSourceScope pageSourceScope = EnterOrdinaryPageSource(style);
        string tag = element.TagName.ToLowerInvariant();
        double? containingHeight = ResolveContainingBlockHeight(parentStyle);
        if (IsReplacedImageElementTag(tag)) return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(ApplySpecializedElementSemantics(LayoutImage(element, containingWidth, style), element, style), style, element, containingWidth), style, containingWidth, containingHeight, element), style, element));
        if (tag == "math" && TryLayoutMath(element, containingWidth, style, inheritedLink: null, shrinkToFit: false, out HtmlRenderFlowBlock mathBlock, out _)) return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(ApplySpecializedElementSemantics(mathBlock, element, style), style, element, containingWidth), style, containingWidth, containingHeight, element), style, element));
        if (IsFormControlElement(tag) && !UsesButtonChildLayout(element)) return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(ApplySpecializedElementSemantics(LayoutFormControl(element, containingWidth, style), element, style), style, element, containingWidth), style, containingWidth, containingHeight, element), style, element));
        if (style.Display is "table" or "inline-table") {
            HtmlRenderFlowBlock table = LayoutTable(element, containingWidth, style, depth, continuationTarget);
            // The table envelope owns its used border box before optional semantic
            // wrapping. Its fixed columns can enlarge the authored width.
            double tableWidth = table.Visuals.OfType<HtmlRenderSemanticGroup>().First().Width;
            return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(
                ApplySpecializedElementSemantics(table, element, style), style, element, containingWidth, tableWidth),
                style, containingWidth, containingHeight, element), style, element));
        }
        if (style.Display == "flex" && TryLayoutFlexContainer(element, containingWidth, style, depth, continuationTarget, pageBoundary, out HtmlRenderFlowBlock flexBlock)) {
            if (_rowsIgnoringBreaks.Contains(element)) {
                // The margins beside an ignored break collapse as in ordinary flow.
                using var pageBoundaries = new DescendantPageBoundaryScope(this, retainsPageBoundaries: false);
                TryLayoutFlexContainer(element, containingWidth, style, depth, continuationTarget, pageBoundary, out flexBlock);
            }
            flexBlock = ApplyElementSemantics(flexBlock, element, style);
            return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(flexBlock, style, element, containingWidth), style, containingWidth, containingHeight, element), style, element));
        }
        if (style.Display == "grid" && TryLayoutGridContainer(element, containingWidth, style, depth, pageBoundary, out HtmlRenderFlowBlock gridBlock)) {
            if (_rowsIgnoringBreaks.Contains(element)) {
                // The margins beside an ignored break collapse as in ordinary flow.
                using var pageBoundaries = new DescendantPageBoundaryScope(this, retainsPageBoundaries: false);
                TryLayoutGridContainer(element, containingWidth, style, depth, pageBoundary, out gridBlock);
            }
            gridBlock = ApplyElementSemantics(gridBlock, element, style);
            return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(gridBlock, style, element, containingWidth), style, containingWidth, containingHeight, element), style, element));
        }
        if (TryLayoutMultiColumnContainer(element, containingWidth, style, depth, out HtmlRenderFlowBlock columnsBlock)) {
            columnsBlock = ApplyElementSemantics(columnsBlock, element, style);
            return StampViewport(AttachElementMargins(ApplyElementPositioning(ApplyOverflowToSpecializedBlock(columnsBlock, style, element, containingWidth), style, containingWidth, containingHeight, element), style, element));
        }

        using ConstrainedProjectionScope projectionScope = EnterConstrainedProjection(style);
        bool vertical = IsVerticalWritingMode(style.WritingMode);
        bool verticalFlowChild = IsVerticalFlowChild(element, style, parentStyle);
        if (verticalFlowChild && !vertical && !style.ExplicitWidth.HasValue) {
            // The containing size is the length of vertical lines, which does not limit horizontal ones.
            containingWidth = Math.Max(1D, _options.Mode == HtmlRenderMode.Paged ? _activePageGeometry.ContentWidth : _options.ViewportWidth);
            style = style.Clone();
            SetPositionedExplicitWidth(style, Math.Min(containingWidth,
                ResolvePositionedOuterWidth(element, style, containingWidth, null, null, depth)));
        }
        double availableWidth = Math.Max(1D, containingWidth - style.MarginLeft - style.MarginRight);
        // Keep the line layout floor separate from the painted border box.
        double boxWidth = ResolveBoxWidth(availableWidth, style,
            allowZeroWidth: style.ExplicitWidth == 0D || style.MaxWidth == 0D);
        double contentWidth = Math.Max(1D, boxWidth - style.HorizontalInsets);
        bool ownsFloatContext = surroundingFloats == null || EstablishesIndependentFloatContext(style);
        double lineLength = vertical
            ? ResolveVerticalLineLength(element, style, parentStyle, containingWidth, contentWidth, verticalFlowChild, depth) : contentWidth;
        double marginOverlap = 0D;
        if (!ownsFloatContext && _marginOverlaps.TryGetValue(element, out marginOverlap) && inheritedFloats != null)
            inheritedFloats = inheritedFloats.Select(item => item.Shift(0D, marginOverlap)).ToArray();
        int firstLocalFloat = surroundingFloats?.CapturePlacementState().Placements ?? 0;
        InlineFloatContext ContentFloatsBelowMargins(double overlap) => surroundingFloats!.At(contentWidth,
            style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft, style.MarginTop + style.BorderTopWidth + style.PaddingTop - overlap);
        InlineFloatContext contentFloats = ownsFloatContext
            ? new InlineFloatContext(vertical ? lineLength : contentWidth,
                count => ChargeLayoutOperations(count, "inline float placement scans"), inheritedFloats)
            : ContentFloatsBelowMargins(marginOverlap);
        double positionedContainingWidth = Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth);
        bool hasLocallyPositionedPseudo =
            TryGetLocallyPositionedGeneratedContentZIndex(element, HtmlPseudoElementKind.Before, positionedContainingWidth, style, out _)
            || TryGetLocallyPositionedGeneratedContentZIndex(element, HtmlPseudoElementKind.After, positionedContainingWidth, style, out _);
        var contentVisuals = new List<HtmlRenderVisual>();
        var childPaintLayers = new List<FlowPaintLayer>();
        var contentBreakOffsets = new List<double>();
        var contentSafeBreakRanges = new List<HtmlRenderBreakRange>();
        var contentAvoidBreakRanges = new List<HtmlRenderAvoidBreakRange>();
        var forcedBreaks = new List<HtmlRenderForcedBreak>();
        var lineBreakOffsets = new List<double>();
        var lineBreakGroups = new List<HtmlRenderLineBreakGroup>();
        var continuationGroups = new List<HtmlRenderContinuationGroup>();
        var trailingGroups = new List<HtmlRenderTrailingGroup>();
        var runningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        var continuationBreakProgress = new List<HtmlInlineBreakProgress>();
        HtmlInlineLayout? inlineLayout = null;
        double contentHeight = 0D;
        bool usesBlockFormatting = HasBlockChildren(element, contentWidth, style, depth);
        entryRelayout = CaptureConstrainedEntryRelayout(
            element, style, projectionScope, pageBoundary, usesBlockFormatting);
        IElement? descendantContinuationTarget = continuationTarget != null && !ReferenceEquals(element, continuationTarget)
            ? continuationTarget
            : null;
        bool usesVerticalBlockFormatting = usesBlockFormatting && vertical;
        double childContainingWidth = lineLength;
        List<HtmlFloatExclusion>? childContentFloats = emittedFloats != null ? new List<HtmlFloatExclusion>() : null;
        List<HtmlRenderFlowBlock> children = usesBlockFormatting
            ? BuildChildBlocks(
                element,
                childContainingWidth,
                style,
                depth,
                descendantContinuationTarget,
                descendantContinuationTarget == null ? 0 : continuationLogicalCharacters,
                pageBoundary?.Shift(style.MarginTop + style.BorderTopWidth + style.PaddingTop),
                inheritedFloats,
                EstablishesFloatContainingBlock(style) ? null : childContentFloats, contentFloats).ToList()
            : new List<HtmlRenderFlowBlock>();
        if (tag == "summary" && !_leadingDisclosureMarkers.Remove(element) && children.Count > 0
            && descendantContinuationTarget == null && IsFirstColumnSourceFragment(element)
            && CreateDisclosureMarkerLine(element, style, childContainingWidth) is { } markerLine)
            children.Insert(0, markerLine);
        if (usesBlockFormatting && _inlineFloatOverhangs.ContainsKey(element)
            && (children.Count != 1 || children[0].OwnerElement != null)) {
            // An earlier inline run does not establish a float overhang for the
            // element when subsequent block content follows it.
            _inlineFloatOverhangs.Remove(element);
        }

        if (!usesBlockFormatting || !usesVerticalBlockFormatting && children.Count == 0) {
            HtmlListMarker? marker = tag == "li" && IsFirstColumnSourceFragment(element) ? ResolveListMarker(element, style, contentWidth)
                : tag == "summary" && IsFirstColumnSourceFragment(element) ? ResolveDisclosureMarker(element, style, contentWidth) : null;
            int skipped = ReferenceEquals(element, continuationTarget) ? continuationLogicalCharacters : 0;
            inlineLayout = LayoutInlineNodes(SelectedColumnChildNodes(element), lineLength, style, depth, marker, element, skipped, pageBoundary?.Shift(style.MarginTop + style.BorderTopWidth + style.PaddingTop), inheritedFloats, floatContext: contentFloats);
            if (inlineLayout.InterruptedFlow != null) {
                children = new List<HtmlRenderFlowBlock> { inlineLayout.InterruptedFlow };
                inlineLayout = null;
                usesBlockFormatting = true;
                usesVerticalBlockFormatting = vertical;
            }
        }

        double collapsedChildTopMargin = 0D;
        double childMarginOverlap = 0D;
        HtmlCollapsedMargin collapsedTopGroup = new HtmlCollapsedMargin(style.MarginTop);
        HtmlCollapsedMargin collapsedBottomGroup = new HtmlCollapsedMargin(style.MarginBottom);
        // Floats at the start of a box take no room, so the margin of the first paragraph after them still leaves the box.
        int firstFlowChild = 0;
        while (firstFlowChild < children.Count && IsFloatOnlyBlock(children[firstFlowChild])) firstFlowChild++;
        if (!usesVerticalBlockFormatting && firstFlowChild < children.Count && CanCollapseParentMargin(style, top: true)
            && children[firstFlowChild].HasCollapsibleMargins) {
            HtmlCollapsedMargin childGroup = CollapseLeadingChildMargins(children, ref firstFlowChild);
            double childMargin = childGroup.Value;
            collapsedChildTopMargin = childMargin;
            style = style.Clone();
            collapsedTopGroup = collapsedTopGroup.Combine(childGroup);
            childMarginOverlap = style.MarginTop + childMargin - collapsedTopGroup.Value;
            style.MarginTop = collapsedTopGroup.Value;
        }
        if (!ownsFloatContext && Math.Abs(childMarginOverlap - marginOverlap) > 0.0001D) {
            _marginOverlaps[element] = childMarginOverlap;
            surroundingFloats!.ShiftPlacements(firstLocalFloat, marginOverlap - childMarginOverlap);
            contentFloats = contentFloats.At(contentWidth, 0D, marginOverlap - childMarginOverlap);
        }
        if (emittedFloats != null && childContentFloats != null) {
            foreach (HtmlFloatExclusion exclusion in childContentFloats) {
                emittedFloats.Add(exclusion.Shift(0D, -childMarginOverlap));
            }
        }
        if (!usesVerticalBlockFormatting && children.Count > firstFlowChild && CanCollapseParentMargin(style, top: false) && children[children.Count - 1].HasCollapsibleMargins) {
            style = style.Clone();
            collapsedBottomGroup = collapsedBottomGroup.Combine(CollapseTrailingChildMargins(children, firstFlowChild));
            style.MarginBottom = collapsedBottomGroup.Value;
        }
        if (!usesVerticalBlockFormatting && children.Count > 0
            && (style.Display == "flow-root" || style.OverflowX is "auto" or "hidden" or "scroll"
                || style.OverflowY is "auto" or "hidden" or "scroll")) {
            int lastIndex = children.Count - 1;
            HtmlRenderFlowBlock last = children[lastIndex];
            if (last.OwnerElement != null
                && _inlineFloatOverhangs.TryGetValue(last.OwnerElement, out double floatOverhang)
                && _layoutStyles.TryGetValue(last.OwnerElement, out HtmlRenderBoxStyle? lastStyle)) {
                // The BFC contains the float, so its overhang can consume the final
                // block margin instead of extending the container below the float.
                children[lastIndex] = last.AdjustTrailingFlowSpace(Math.Min(Math.Max(0D, lastStyle.MarginBottom), floatOverhang));
            }
        }
        RememberColumnSourceStyle(element, style);

        double[] verticalPositions = Array.Empty<double>();
        if (vertical) {
            double linesWidth = inlineLayout?.Height ?? 0D;
            if (usesVerticalBlockFormatting) verticalPositions = PlaceVerticalBlocks(children, style, out linesWidth);
            _verticalContentWidths[element] = linesWidth;
            // Flexboxes and grids stretch or place their items themselves, and the page fills its sheet.
            if (!style.ExplicitWidth.HasValue && !IsDocumentRootBox(element)
                && (verticalFlowChild || !IsFlexOrGridDisplay(parentStyle.Display) || ReferenceEquals(element, _verticalAtomicElement))) {
                style = ApplyVerticalContentWidth(style, linesWidth);
                boxWidth = ResolveBoxWidth(availableWidth, style, allowZeroWidth: true);
                contentWidth = Math.Max(0D, boxWidth - style.HorizontalInsets);
                // Automatic margins were resolved before the lines decided how much space is left beside the box.
                if (!verticalFlowChild && style.FloatSide == "none" && style.Position is not ("absolute" or "fixed")
                    && !IsFlexOrGridDisplay(parentStyle.Display) && !ReferenceEquals(element, _verticalAtomicElement))
                    style = ResolveNormalFlowHorizontalAutoMargins(element, style, containingWidth);
            }
        }
        if (verticalFlowChild) _verticalFlowWidths[element] = Math.Max(0D, style.MarginLeft + boxWidth + style.MarginRight);
        else _verticalFlowWidths.Remove(element);

        if (usesVerticalBlockFormatting) {
            ArrangeVerticalBlockChildren(
                children,
                style,
                contentWidth,
                lineLength,
                verticalPositions,
                childPaintLayers,
                contentBreakOffsets,
                forcedBreaks,
                lineBreakGroups,
                continuationGroups,
                trailingGroups,
                runningStringAssignments,
                continuationBreakProgress,
                out contentHeight);
            AppendFlowPaintLayers(contentVisuals, hasLocallyPositionedPseudo
                ? childPaintLayers.Where(layer => !layer.Block.StackingZIndex.HasValue)
                : childPaintLayers);
        } else if (usesBlockFormatting) {
            string? childPageName = children.Count > 0 ? children[0].PageName : null;
            object[] childBoundaries = CreateFlowBoundaries(children);
            for (int childIndex = 0; childIndex < children.Count; childIndex++) {
                HtmlRenderFlowBlock child = children[childIndex];
                double childStart = contentHeight;
                if (childIndex > 0 && !string.Equals(childPageName, child.PageName, StringComparison.Ordinal)) {
                    forcedBreaks.Add(new HtmlRenderForcedBreak(childStart, HtmlPageBreakTarget.Page, child.PageName,
                        changesPageName: true, boundary: childBoundaries[childIndex]));
                }
                childPageName = child.PageName;
                AppendChildForcedBreaks(children, childIndex, childStart, forcedBreaks, childBoundaries);
                if (child.HasCollapsibleMargins && child.CollapsibleMarginBottom > 0.0001D
                    && child.Height > child.CollapsibleMarginBottom + 0.0001D && child.OwnerElement != null) {
                    // A break after the child's last painted line may leave only
                    // its trailing margin to carry onto the next page.
                    continuationBreakProgress.Add(new HtmlInlineBreakProgress(
                        childStart + child.Height - child.CollapsibleMarginBottom,
                        0,
                        child.OwnerElement,
                        pageStartDiscardableMargin: child.CollapsibleMarginBottom,
                        isBlockExit: true));
                }
                if (childIndex > 0 && child.OwnerElement != null) {
                    continuationBreakProgress.Add(new HtmlInlineBreakProgress(
                        childStart,
                        0,
                        child.OwnerElement,
                        isBlockEntry: true,
                        pageStartDiscardableMargin: child.HasCollapsibleMargins
                            ? Math.Max(0D, child.CollapsibleMarginTop - child.LeadingFlowAdjustment)
                            : 0D));
                }
                childPaintLayers.Add(new FlowPaintLayer(child, 0D, childStart, childPaintLayers.Count));
                AppendKeepWithNextRange(children, childIndex, childStart, contentAvoidBreakRanges);

                contentHeight += child.NormalFlowAdvance;
                if (child.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                    contentAvoidBreakRanges.Add(new HtmlRenderAvoidBreakRange(
                        childStart + child.PagedSourceEntryGap, contentHeight, Scope: child.AvoidBreakInsideScope));
                contentAvoidBreakRanges.AddRange(child.AvoidBreakRanges.Project(range => range.Translate(childStart)));
                contentSafeBreakRanges.AddRange(child.SafeBreakRanges.Project(range => range.Translate(childStart)));
                foreach (double offset in child.BreakOffsets) {
                    // A child's zero offset is its entry, not a break inside it. The
                    // preceding sibling already contributes that boundary; forwarding
                    // zero through a bordered parent can strand its top edge on the
                    // previous page before any child content fits.
                    // An anonymous float chunk can have a painted tail beyond its
                    // normal-flow height. Keep its internal opportunities, while
                    // the float context owns its final boundary and deferral.
                    bool isAnonymousFloatTail = child.OwnerElement == null
                        && child.PagedPaintExtent > child.Height + 0.0001D
                        && offset >= child.PagedPaintExtent - 0.0001D;
                    if (offset > 0.0001D && !isAnonymousFloatTail) contentBreakOffsets.Add(childStart + offset);
                }

                foreach (HtmlRenderLineBreakGroup group in child.LineBreakGroups) {
                    lineBreakGroups.Add(group.Translate(childStart));
                }

                foreach (HtmlRenderContinuationGroup group in child.ContinuationGroups) {
                    continuationGroups.Add(group.Translate(0D, childStart));
                }

                foreach (HtmlRenderTrailingGroup group in child.TrailingGroups) {
                    trailingGroups.Add(group.Translate(0D, childStart));
                }
                foreach (HtmlCssRunningStringAssignment assignment in child.RunningStringAssignments) {
                    runningStringAssignments.Add(assignment.Translate(childStart));
                }
                foreach (HtmlInlineBreakProgress progress in child.InlineBreakProgress) {
                    continuationBreakProgress.Add(new HtmlInlineBreakProgress(
                        childStart + progress.Offset,
                        progress.LogicalCharacters,
                        progress.OwnerElement,
                        progress.IsBlockEntry,
                        progress.PageStartDiscardableMargin,
                        progress.IsBlockExit, progress.IsFlexGap));
                }

                contentBreakOffsets.Add(contentHeight);
            }
            AppendFlowPaintLayers(contentVisuals, hasLocallyPositionedPseudo
                ? childPaintLayers.Where(layer => !layer.Block.StackingZIndex.HasValue)
                : childPaintLayers);
            if (tag == "li" && children.Count > 0 && IsFirstColumnSourceFragment(element)) {
                HtmlListMarker? marker = ResolveListMarker(element, style, contentWidth);
                if (marker?.IsOutside == true) {
                    AddOutsideMarkerForBlockChildren(contentVisuals, marker, contentWidth, style, element);
                }
            }
        } else {
            HtmlInlineLayout inline = inlineLayout!;
            double inlineX = vertical && StartsVerticalBlocksAtRight(style.WritingMode) ? contentWidth - inline.Height : 0D;
            if (vertical) inline = TransformSidewaysVerticalInlineLayout(inline, style, element, lineLength);
            inlineLayout = inline;
            if (emittedFloats != null && !EstablishesFloatContainingBlock(style)) {
                foreach (HtmlFloatExclusion exclusion in inline.FloatExclusions) emittedFloats.Add(exclusion);
            }
            if (inline.Height > inline.NormalFlowHeight + 0.0001D) {
                _inlineFloatOverhangs[element] = inline.Height - inline.NormalFlowHeight;
            }
            if (Math.Abs(inlineX) <= 0.0001D) contentVisuals.AddRange(inline.Visuals);
            else foreach (HtmlRenderVisual visual in inline.Visuals) contentVisuals.Add(visual.Translate(inlineX, 0D, contentVisuals.Count));
            contentHeight = inline.Height;
            contentBreakOffsets.AddRange(inline.BreakOffsets);
            contentSafeBreakRanges.AddRange(inline.SafeBreakRanges);
            lineBreakOffsets.AddRange(inline.LineBreakOffsets);
            runningStringAssignments.AddRange(inline.RunningStringAssignments);
            forcedBreaks.AddRange(inline.ForcedBreaks);
            lineBreakGroups.AddRange(inline.LineBreakGroups);
            contentAvoidBreakRanges.AddRange(inline.AvoidBreakRanges);
            continuationGroups.AddRange(inline.ContinuationGroups);
            trailingGroups.AddRange(inline.TrailingGroups);
        }

        // The floats were placed before a collapsed child margin moved out of this box.
        double floatsBottom = contentFloats.Bottom > 0D ? contentFloats.Bottom - collapsedChildTopMargin : 0D;
        if (vertical) {
            if (!IsDocumentRootBox(element) && (verticalFlowChild || contentVisuals.Count > 0)) contentHeight = Math.Max(contentHeight, lineLength);
        } else if (ownsFloatContext) contentHeight = Math.Max(contentHeight, floatsBottom);

        HtmlRenderFlowBlock? projectedContent = null;
        double pagedEntryGap = 0D;
        double forcedFollowingMinimum = 0D;
        if (projectionScope.CanProject && pageBoundary.HasValue) {
            // A first child's synthetic entry is before this owner's content,
            // rather than an interval consumed by its authored height. Rebuild
            // the whole owner there so later descendants discard stale gaps.
            if (entryRelayout != null && _constrainedOverflowElements.Contains(element)
                && childPaintLayers.Count > 0 && childPaintLayers[0].Block.PagedSourceEntryGap > 0.0001D
                && TryRelayoutConstrainedEntry(element, containingWidth, parentStyle, depth,
                    continuationTarget, continuationLogicalCharacters, pageBoundary.Value,
                    inheritedFloats, emittedFloats, surroundingFloats, childPaintLayers[0].Block.PagedSourceEntryGap,
                    entryRelayout, out HtmlRenderFlowBlock firstEntryReflowed)) return firstEntryReflowed;
            double sourceExtent = Math.Max(contentHeight, inlineLayout?.PagedPaintExtent ?? 0D);
            foreach (FlowPaintLayer child in childPaintLayers) {
                CheckCancellation();
                ChargeLayoutOperation("ordinary source projection extent");
                sourceExtent = Math.Max(sourceExtent, child.Y + ResolveNormalFlowPaintExtent(child.Block));
            }
            ChargeLayoutOperations(1L + contentVisuals.Count + contentBreakOffsets.Count + lineBreakOffsets.Count
                + lineBreakGroups.Count + continuationGroups.Count + trailingGroups.Count
                + runningStringAssignments.Count + continuationBreakProgress.Count + forcedBreaks.Count
                + contentAvoidBreakRanges.Count + contentSafeBreakRanges.Count,
                "ordinary source projection metadata");
            var source = new HtmlRenderFlowBlock(contentWidth, Math.Max(0D, contentHeight), contentVisuals,
                HtmlPageBreakTarget.None, HtmlPageBreakTarget.None, style.AvoidBreakInside,
                HtmlRenderStyleResolver.DescribeSource(element), contentBreakOffsets, lineBreakOffsets,
                style.Orphans, style.Widows, lineBreakGroups, continuationGroups, trailingGroups,
                unclampedHeight: contentHeight, runningStringAssignments: runningStringAssignments,
                inlineBreakProgress: inlineLayout?.BreakProgress ?? continuationBreakProgress,
                forcedBreaks: forcedBreaks, avoidBreakRanges: contentAvoidBreakRanges,
                pagedPaintExtent: sourceExtent, safeBreakRanges: contentSafeBreakRanges);
            projectedContent = ProjectOrdinaryContent(source,
                pageBoundary.Value.Shift(style.MarginTop + style.BorderTopWidth + style.PaddingTop),
                entryRelayout != null ? childPaintLayers : null, entryRelayout?.AllowsInteriorRelayout == true,
                out pagedEntryGap, out interiorGap, out forcedFollowingMinimum);
            if (interiorGap != null) return source;
            if (pagedEntryGap > 0.0001D && entryRelayout != null
                && TryRelayoutConstrainedEntry(element, containingWidth, parentStyle, depth,
                    continuationTarget, continuationLogicalCharacters, pageBoundary.Value,
                    inheritedFloats, emittedFloats, surroundingFloats, pagedEntryGap, entryRelayout,
                    out HtmlRenderFlowBlock entryReflowed)) return entryReflowed;
            contentVisuals.Clear(); contentVisuals.AddRange(projectedContent.Visuals);
            contentHeight = projectedContent.NormalFlowAdvance;
            contentBreakOffsets.Clear(); contentBreakOffsets.AddRange(projectedContent.BreakOffsets);
            contentSafeBreakRanges.Clear(); contentSafeBreakRanges.AddRange(projectedContent.SafeBreakRanges);
            contentAvoidBreakRanges.Clear(); contentAvoidBreakRanges.AddRange(projectedContent.AvoidBreakRanges);
            lineBreakOffsets.Clear();
            lineBreakGroups.Clear(); lineBreakGroups.AddRange(projectedContent.LineBreakGroups);
            continuationGroups.Clear(); continuationGroups.AddRange(projectedContent.ContinuationGroups);
            trailingGroups.Clear(); trailingGroups.AddRange(projectedContent.TrailingGroups);
            runningStringAssignments.Clear(); runningStringAssignments.AddRange(projectedContent.RunningStringAssignments);
            continuationBreakProgress.Clear(); continuationBreakProgress.AddRange(projectedContent.InlineBreakProgress);
            forcedBreaks.Clear(); forcedBreaks.AddRange(projectedContent.ForcedBreaks);
        }

        // Text of size zero isn't laid out, but its line still has a height. A block without a line has none.
        if (contentHeight <= 0D && inlineLayout != null && ContainsZeroSizeText(element, style, contentWidth)) contentHeight = style.LineHeight;

        bool hasZeroHeightOrdinaryContent = contentHeight == 0D
            && (inlineLayout != null && inlineLayout.Height == 0D && inlineLayout.HasInFlowLineBoxes == true
                || children.Count > 0 && children.All(child => child.Height == 0D)
                    && children.Any(child => child.HasZeroHeightOrdinaryContent));
        bool zeroHeightCollapsible = CanUseZeroHeightForMarginCollapse(style, parentStyle, contentHeight);
        double boxHeight = zeroHeightCollapsible ? 0D : ResolveBoxHeight(contentHeight, boxWidth, style,
            allowZeroHeight: style.ExplicitHeight == 0D || style.MaxHeight == 0D
                || contentHeight <= 0D && (style.Display == "block"
                || style.Display == "flow-root" && hasZeroHeightOrdinaryContent));
        bool hasOrdinaryFragmentSource = contentVisuals.Any(HasOrdinaryFragmentSource);
        bool retainsConstrainedPaint = pageSourceScope.RetainsConstrainedPaint && _columnContentDepth == 0
            && !IsAtomicPaginationOwner(style) && HasEffectiveConstrainedBlockHeight(style, boxHeight, contentHeight);
        bool ownsConstrainedSource = pageSourceScope.IsOrdinary && retainsConstrainedPaint;
        if (_inlineFloatOverhangs.TryGetValue(element, out double inlineOverhang)) {
            double normalFlowBoxHeight = ResolveBoxHeight(Math.Max(0D, contentHeight - inlineOverhang), boxWidth, style);
            double floatBottom = style.BorderTopWidth + style.PaddingTop + contentHeight;
            double boxOverhang = Math.Max(0D, floatBottom - normalFlowBoxHeight);
            bool containsOwnFloats = style.Display == "flow-root"
                || style.OverflowX is "auto" or "hidden" or "scroll"
                || style.OverflowY is "auto" or "hidden" or "scroll";
            if (boxOverhang > 0.0001D && !containsOwnFloats) _inlineFloatOverhangs[element] = boxOverhang;
            else _inlineFloatOverhangs.Remove(element);
        }
        double unclampedOuterHeight = style.MarginTop + boxHeight + style.MarginBottom;
        // Margins change normal progression, not the nonnegative allocation
        // used by the fragment planner. Keep existing paint/float carriers while
        // retaining the signed normal advance independently.
        bool hasContentCarrier = contentVisuals.Any(ContainsInFlowPaint) || inlineLayout?.HasInFlowLineBoxes == true
            || inlineLayout?.FloatExclusions.Count > 0 || hasLocallyPositionedPseudo;
        double outerHeight = Math.Max(0D, unclampedOuterHeight);
        // A float-only zero-height box retains its existing pagination carrier.
        // A real box cancelled by negative margins has no such allocation.
        bool retainsZeroHeightFlowCarrier = unclampedOuterHeight == 0D && boxHeight == 0D
            && hasContentCarrier && !hasZeroHeightOrdinaryContent;
        if (retainsZeroHeightFlowCarrier) outerHeight = HtmlRenderFlowBlock.ZeroHeightFlowCarrierAdvance;
        var visuals = new List<HtmlRenderVisual>();
        var overflowContent = new List<HtmlRenderVisual>();
        var positionedRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
        AddDividedBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        if (HtmlRenderSourceIdentity.TryGet(element, out string interactionSource)) {
            OfficeShape geometry = OfficeShape.Rectangle(Math.Max(0.01D, boxWidth), Math.Max(0.01D, boxHeight));
            geometry.FillColor = null;
            geometry.StrokeWidth = 0D;
            visuals.Add(new HtmlRenderShape(geometry, style.MarginLeft, style.MarginTop, visuals.Count, source: interactionSource));
        }
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop
            + ResolveButtonChildContentOffset(element, style, boxHeight, contentHeight);
        double positionedHeight = Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth);
        // Restore the consumed part of an auto-height containing block before
        // resolving bottom and percentage insets in document coordinates.
        if (IsAbsoluteDocumentRoot(element)) {
            if (!continuesThisBox) _absoluteRootPositionedHeight = positionedHeight;
            else if (style.ExplicitHeight.HasValue) positionedHeight = _absoluteRootPositionedHeight;
            else positionedHeight += _absoluteRootConsumedHeight;
        }
        AppendBlockPositionedVisuals(
            element,
            Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
            positionedHeight,
            style.MarginLeft + style.BorderLeftWidth,
            style.MarginTop + style.BorderTopWidth,
            PositionedPaintBand.Negative,
            style,
            hasLocallyPositionedPseudo ? childPaintLayers : null,
            contentX,
            contentY,
            overflowContent,
            positionedRunningStringAssignments);
        foreach (HtmlRenderVisual visual in contentVisuals) {
            overflowContent.Add(visual.Translate(contentX, contentY, overflowContent.Count));
        }
        if (style.Position != "static" || hasLocallyPositionedPseudo || _localPositionedElements.ContainsKey(element)) {
            AppendBlockPositionedVisuals(
                element,
                Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
                positionedHeight,
                style.MarginLeft + style.BorderLeftWidth,
                style.MarginTop + style.BorderTopWidth,
                PositionedPaintBand.NonNegative,
                style,
                hasLocallyPositionedPseudo ? childPaintLayers : null,
                contentX,
                contentY,
                overflowContent,
                positionedRunningStringAssignments);
        }
        AppendOverflowContent(
            visuals,
            overflowContent,
            style,
            element,
            style.MarginLeft + style.BorderLeftWidth,
            style.MarginTop + style.BorderTopWidth,
            Math.Max(0.01D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
            Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth));
        AddDividedBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);

        ReportUnsupportedLayout(element, style);
        double contentYForBreaks = contentY;
        // Auto-height wrappers import explicit overhang. An authored height
        // constraint also retains its in-flow content beyond the used box.
        double pagedPaintExtent = _options.Mode == HtmlRenderMode.Paged && style.OverflowY == "visible"
            && childPaintLayers.Any(layer => layer.Block.PagedPaintExtent > layer.Block.Height + 0.0001D)
            ? childPaintLayers.Aggregate(outerHeight, (extent, layer) =>
                Math.Max(extent, contentYForBreaks + layer.Y + layer.Block.PagedPaintExtent))
            : outerHeight;
        if (style.MarginBottom < 0D)
            pagedPaintExtent = Math.Max(pagedPaintExtent, style.MarginTop + boxHeight);
        if (_options.Mode == HtmlRenderMode.Paged && style.OverflowY == "visible" && inlineLayout != null
            && inlineLayout.PagedPaintExtent > inlineLayout.Height + 0.0001D) {
            pagedPaintExtent = Math.Max(pagedPaintExtent, contentYForBreaks + inlineLayout.PagedPaintExtent);
        }
        if (!usesVerticalBlockFormatting) {
            pagedPaintExtent = ResolveConstrainedBlockPaintExtent(style, retainsConstrainedPaint, pagedPaintExtent,
                contentYForBreaks, contentHeight, inlineLayout, childPaintLayers);
            if (projectedContent != null)
                pagedPaintExtent = Math.Max(pagedPaintExtent, contentYForBreaks + projectedContent.PagedPaintExtent);
            AppendConstrainedBlockAllocationTail(style, ownsConstrainedSource && hasOrdinaryFragmentSource
                && !contentFloats.HasFloats && !visuals.Any(ContainsPositionedFlowPaint), boxHeight, contentYForBreaks,
                contentHeight, childPaintLayers, contentSafeBreakRanges,
                pageBoundary?.PageHeight ?? _activePageGeometry.ContentHeight);
        }
        double columnOverflowExtent = outerHeight;
        if (_columnContentDepth > 0 && style.OverflowY == "visible" && !usesVerticalBlockFormatting) {
            // Positioned descendants leave the flow empty in a fixed-height
            // column. A spanner projection balances its own shorter set.
            if (boxHeight > _emptyColumnBreakThreshold && style.Display == "block" && style.ExplicitHeight.HasValue && !IsAtomicPaginationOwner(style)
                && children.Count == 0 && contentVisuals.Count == 0 && !hasLocallyPositionedPseudo
                && (!element.HasChildNodes || _columnSourceSelection == null && visuals.Any(visual => visual.FollowsColumnStaticPosition))
                && boxHeight > style.VerticalInsets
                && !style.AvoidBreakInside && !HasBlockSizeContainment(element)) {
                contentSafeBreakRanges.Add(new HtmlRenderBreakRange(0D, boxHeight - style.VerticalInsets));
            }
            // Fragment positioned paint beyond the normal-flow box without
            // allocating that overflow to the following sibling.
            double positionedEnd = ResolveColumnStaticPositionPaintExtent(visuals);
            if (_emptyColumnBreakThreshold.HasValue && positionedEnd > outerHeight && !style.AvoidBreakInside)
                contentSafeBreakRanges.Add(new HtmlRenderBreakRange(outerHeight - contentYForBreaks, positionedEnd - contentYForBreaks));
            columnOverflowExtent = Math.Max(columnOverflowExtent, positionedEnd);
            if (style.ExplicitHeight.HasValue || style.MaxHeight.HasValue || style.AspectRatio.HasValue)
                columnOverflowExtent = Math.Max(columnOverflowExtent, contentYForBreaks + contentHeight);
            columnOverflowExtent = AppendColumnChildOverflowFacts(childPaintLayers, contentYForBreaks,
                columnOverflowExtent, contentBreakOffsets, contentSafeBreakRanges,
                contentAvoidBreakRanges, forcedBreaks);
        }
        double? sourceContentHeight = !usesVerticalBlockFormatting && children.Any(child => child.UnfragmentedHeight.HasValue)
            ? children.Sum(child => child.UnfragmentedHeight ?? child.Height) : null;
        if (sourceContentHeight.HasValue && ownsFloatContext)
            sourceContentHeight = Math.Max(sourceContentHeight.Value, floatsBottom);
        // A projected column set can leave a retained source-allocation tail.
        // Its last painted line need not travel with the wrapper's bottom edge.
        HtmlRenderAvoidBreakRange? trailingBoxKeep = ResolveTrailingBoxKeepRange(style,
            Math.Max(contentHeight, sourceContentHeight ?? 0D),
            outerHeight, contentYForBreaks, contentBreakOffsets, continuationBreakProgress);
        if (trailingBoxKeep.HasValue) contentAvoidBreakRanges.Add(trailingBoxKeep.Value);
        // The positioned body paints from the root padding edge. Convert its
        // breaks to content coordinates before the root adds its own offset.
        if (IsAbsoluteDocumentRoot(element) && style.OverflowY == "visible" && _positionedBodyLayer is { } bodyLayer) {
            HtmlRenderFlowBlock body = bodyLayer.Block;
            double dy = bodyLayer.Y - contentYForBreaks;
            double dx = bodyLayer.X - contentX;
            contentBreakOffsets.AddRange(body.BreakOffsets.Where(offset => offset > 0D).Select(offset => offset + dy));
            forcedBreaks.AddRange(body.ForcedBreaks.Select(item => item.Translate(dy)));
            lineBreakGroups.AddRange(body.LineBreakGroups.Select(group => group.Translate(dy)));
            contentSafeBreakRanges.AddRange(body.SafeBreakRanges.Select(range => range.Translate(dy)));
            contentAvoidBreakRanges.AddRange(body.AvoidBreakRanges.Select(range => range.Translate(dy)));
            if (body.AvoidBreakInsideScope != HtmlFragmentationScope.None)
                contentAvoidBreakRanges.Add(new HtmlRenderAvoidBreakRange(dy + body.PagedSourceEntryGap,
                    dy + body.Height, Scope: body.AvoidBreakInsideScope));
            continuationGroups.AddRange(body.ContinuationGroups.Select(group => group.Translate(dx, dy)));
            trailingGroups.AddRange(body.TrailingGroups.Select(group => group.Translate(dx, dy)));
            // Keep the remaining page available beyond the root box. Atomic
            // paint is excluded from these opportunities below.
            double bottom = bodyLayer.Y + body.PagedPaintExtent;
            if (bottom > pagedPaintExtent + 0.0001D) {
                contentSafeBreakRanges.Add(new HtmlRenderBreakRange(pagedPaintExtent - contentYForBreaks, bottom - contentYForBreaks));
                pagedPaintExtent = bottom;
            }
        }
        IEnumerable<double> breakOffsets = contentBreakOffsets.Select(offset => contentYForBreaks + offset)
            .Concat(new[] { outerHeight });
        IEnumerable<HtmlRenderBreakRange> safeBreakRanges = contentSafeBreakRanges.Project(range => range.Translate(contentYForBreaks));
        bool hasPagedFloats = _options.Mode == HtmlRenderMode.Paged && contentFloats.HasFloats;
        if (pagedPaintExtent > outerHeight + 0.0001D || hasPagedFloats) {
            IReadOnlyList<(double Top, double Bottom)> atomicRanges = CollectAtomicParallelVisualRanges(visuals);
            IReadOnlyList<InlineFloatPlacement> fragmentPlacements = hasPagedFloats
                ? contentFloats.GetFragmentPlacements(contentYForBreaks - collapsedChildTopMargin) : Array.Empty<InlineFloatPlacement>();
            breakOffsets = hasPagedFloats
                ? CollectSafeFloatBreaks(breakOffsets, fragmentPlacements, atomicRanges,
                    pageBoundary?.PageHeight ?? _activePageGeometry.ContentHeight)
                : breakOffsets.Where(offset => !CrossesAtomicParallelVisual(atomicRanges, offset));
            safeBreakRanges = hasPagedFloats
                ? CollectSafeFloatBreakRanges(safeBreakRanges, fragmentPlacements, atomicRanges,
                    pageBoundary?.PageHeight ?? _activePageGeometry.ContentHeight)
                : HtmlRenderBreakRange.Exclude(safeBreakRanges,
                    atomicRanges.Select(range => new HtmlRenderBreakRange(range.Top, range.Bottom)));
        }
        if (contentSafeBreakRanges.Count > 0) {
            // A short fixed-height child can paint over later normal-flow
            // siblings without extending this wrapper's final flow height.
            // Its blank source interval cannot cut those sibling carriers.
            safeBreakRanges = ConstrainParallelPaintBreakRanges(
                HtmlRenderBreakRange.Normalize(safeBreakRanges, Math.Max(pagedPaintExtent, columnOverflowExtent)), visuals);
        }
        if (children.Count == 0 && contentVisuals.Count == 0) {
            breakOffsets = breakOffsets.Concat(CollectPositionedContainerBreakOffsets(
                element,
                Math.Max(1D, boxWidth - style.BorderLeftWidth - style.BorderRightWidth),
                Math.Max(0.01D, boxHeight - style.BorderTopWidth - style.BorderBottomWidth),
                style.MarginTop + style.BorderTopWidth,
                outerHeight));
        }
        IEnumerable<double> adjustedLineBreakOffsets = lineBreakOffsets.Project(offset => contentYForBreaks + offset);
        IEnumerable<HtmlRenderLineBreakGroup> adjustedLineBreakGroups = lineBreakGroups.Project(group => group.Translate(contentYForBreaks));
        IEnumerable<HtmlRenderContinuationGroup> adjustedContinuationGroups = continuationGroups.Project(group => group.Translate(contentX, contentYForBreaks));
        IEnumerable<HtmlRenderTrailingGroup> adjustedTrailingGroups = trailingGroups.Project(group =>
            group.Translate(
                contentX,
                contentYForBreaks,
                // A terminal footer inherits the box tail only when that cannot
                // move its source end before the body. A float may extend past
                // normal flow; clamping it there would rewind pagination.
                group.SourceEndsAt >= contentHeight - 0.0001D
                    && outerHeight >= contentYForBreaks + group.ContentEndsAt - 0.0001D
                    ? outerHeight : (double?)null));
        string? pageName = style.PageName;
        if (pageName == null && children.Count > 0) {
            pageName = children[0].PageName;
        }

        if (columnOverflowExtent > outerHeight + 0.0001D)
            RegisterColumnOverflowOpacity(element, style, depth);
        var block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            HtmlRenderStyleResolver.DescribeSource(element),
            breakOffsets,
            adjustedLineBreakOffsets,
            style.Orphans,
            style.Widows,
            adjustedLineBreakGroups,
            adjustedContinuationGroups,
            adjustedTrailingGroups,
            pageName: pageName,
            unclampedHeight: unclampedOuterHeight,
            runningStringAssignments: runningStringAssignments.Count + positionedRunningStringAssignments.Count == 0
                ? null
                : runningStringAssignments
                .Select(assignment => assignment.Translate(contentYForBreaks))
                .Concat(positionedRunningStringAssignments)
                .OrderBy(assignment => assignment.OrderOffset),
            inlineBreakProgress: (projectedContent?.InlineBreakProgress ?? inlineLayout?.BreakProgress ?? continuationBreakProgress).Project(progress =>
                new HtmlInlineBreakProgress(contentYForBreaks + progress.Offset, progress.LogicalCharacters, progress.OwnerElement, progress.IsBlockEntry, progress.PageStartDiscardableMargin, progress.IsBlockExit, progress.IsFlexGap)),
            inlineContinuationStart: ReferenceEquals(element, continuationTarget) ? continuationLogicalCharacters : 0,
            supportsInlineContinuationReflow: inlineLayout?.SupportsContinuationReflow == true
                || continuationBreakProgress.Any(progress => !progress.IsBlockExit && progress.OwnerElement != null),
            forcedBreaks: forcedBreaks.Project(item => item.Translate(contentYForBreaks)),
            avoidBreakRanges: contentAvoidBreakRanges.Project(range => range.Translate(contentYForBreaks)),
            pagedPaintExtent: Math.Max(pagedPaintExtent, columnOverflowExtent),
            safeBreakRanges: safeBreakRanges);
        block.RetainsZeroHeightFlowCarrier = retainsZeroHeightFlowCarrier;
        if (sourceContentHeight.HasValue) {
            block.UnfragmentedHeight = Math.Max(0D, style.MarginTop + style.MarginBottom
                + ResolveBoxHeight(sourceContentHeight.Value, boxWidth, style));
        }
        if (ownsFloatContext) block = OrderBoxFlowPaint(block);
        block = ApplyElementSemantics(block, element, style);
        if (ownsFloatContext) CloseBoxFlowPaint(block);
        bool collapsesThrough = CanCollapseThroughEmptyBlock(style, usesBlockFormatting, children,
            contentVisuals, contentHeight, inlineLayout?.HasInFlowLineBoxes == true);
        HtmlRenderFlowBlock completed = StampViewport(AttachElementMargins(ApplyElementPositioning(block, style, containingWidth, containingHeight, element),
            style, element, collapsesThrough, collapsedTopGroup, collapsedBottomGroup));
        if (forcedFollowingMinimum > 0.0001D) {
            // Authored after controls carry following flow to their realized
            // page boundary even when the CSS box has a constrained height.
            // Before controls leave that independent authored advance intact.
            double minimumAdvance = contentYForBreaks + forcedFollowingMinimum
                + style.PaddingBottom + style.BorderBottomWidth + style.MarginBottom;
            if (minimumAdvance > completed.NormalFlowAdvance + 0.0001D)
                completed = completed.AdjustTrailingFlowSpace(completed.NormalFlowAdvance - minimumAdvance);
        }
        if (pagedEntryGap > 0.0001D) {
            completed = completed.AdjustLeadingFlowSpace(-pagedEntryGap);
            completed.PagedSourceEntryGap = pagedEntryGap;
        }
        if (projectionScope.CanProjectAtomic && pageBoundary.HasValue)
            completed = ProjectAtomicOrdinaryBlock(completed, pageBoundary.Value,
                style.MarginTop, style.MarginTop + boxHeight);
        RememberConstrainedOverflow(element, ownsConstrainedSource && hasOrdinaryFragmentSource, completed);
        if (columnOverflowExtent > completed.Height + 0.0001D) {
            HtmlRenderFlowBlock overflow = completed.ForPagination();
            completed = completed.WithVisuals(completed.Visuals, pagedPaintExtent: pagedPaintExtent);
            completed.ColumnOverflowContent = overflow;
        }
        completed.KnownNoInFlowLineBoxes = !usesBlockFormatting && inlineLayout?.HasInFlowLineBoxes == false;
        completed.HasZeroHeightOrdinaryContent = hasZeroHeightOrdinaryContent;
        RecordColumnSourceFragmentSize(element, completed, style);
        return completed;
    }

}
