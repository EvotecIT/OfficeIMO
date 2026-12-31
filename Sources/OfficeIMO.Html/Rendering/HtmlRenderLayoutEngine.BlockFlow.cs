using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private IReadOnlyList<HtmlRenderFlowBlock> BuildChildBlocks(
        IElement container,
        double width,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        IElement? continuationTarget = null,
        int continuationLogicalCharacters = 0,
        PagedFloatBoundary? pageBoundary = null,
        HtmlFloatExclusionHistory? inheritedFloats = null,
        ICollection<HtmlFloatExclusion>? emittedFloats = null, InlineFloatContext? floatContext = null,
        OrdinaryChildPager? pager = null) =>
        BuildChildBlocks(
            container,
            SelectedColumnChildNodes(container),
            width,
            parentStyle,
            depth,
            includeGeneratedBefore: true,
            includeGeneratedAfter: true,
            continuationTarget,
            continuationLogicalCharacters,
            pageBoundary,
            inheritedFloats,
            emittedFloats, floatContext, pager: pager);

    private IReadOnlyList<HtmlRenderFlowBlock> BuildChildBlocks(
        IElement container,
        IEnumerable<INode> nodes,
        double width,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        bool includeGeneratedBefore,
        bool includeGeneratedAfter,
        IElement? continuationTarget = null,
        int continuationLogicalCharacters = 0,
        PagedFloatBoundary? pageBoundary = null,
        HtmlFloatExclusionHistory? inheritedFloats = null,
        ICollection<HtmlFloatExclusion>? emittedFloats = null, InlineFloatContext? floatContext = null,
        double? placedLeadingFloatMargin = null, OrdinaryChildPager? pager = null) {
        EnsureDepth(depth, container);
        includeGeneratedBefore &= IncludeColumnGeneratedContent(container, HtmlPseudoElementKind.Before);
        includeGeneratedAfter &= IncludeColumnGeneratedContent(container, HtmlPseudoElementKind.After);
        bool ownsFloatContext = floatContext == null;
        floatContext ??= new InlineFloatContext(width,
            count => ChargeLayoutOperations(count, "inline float placement scans"), inheritedFloats);
        if (container.TagName.Equals("details", StringComparison.OrdinalIgnoreCase) && !container.HasAttribute("open")) {
            IElement? summary = container.Children.FirstOrDefault(child =>
                child.TagName.Equals("summary", StringComparison.OrdinalIgnoreCase));
            nodes = nodes.Where(node => ReferenceEquals(node, summary));
        }
        var initialFloatState = floatContext.CapturePlacementState();
        int firstLocalFloat = initialFloatState.Placements;
        var blocks = new List<HtmlRenderFlowBlock>();
        IElement? continuationChild = FindDirectChildContaining(container, continuationTarget);
        bool seekingContinuation = continuationChild != null;
        includeGeneratedBefore &= !seekingContinuation;
        // Inline generated content stands on the line of the text beside it.
        bool joinsBefore = includeGeneratedBefore && JoinsInlineContent(container, HtmlPseudoElementKind.Before, nodes, width, parentStyle);
        bool joinsAfter = includeGeneratedAfter && JoinsInlineContent(container, HtmlPseudoElementKind.After, nodes, width, parentStyle);
        if (includeGeneratedBefore && !joinsBefore) AddGeneratedContentBlock(blocks, container, HtmlPseudoElementKind.Before, width, parentStyle, floatContext, 0D);
        double flowHeight = blocks.Sum(block => block.NormalFlowAdvance);
        var adjoiningMargins = new AdjoiningMarginState();
        var inlineNodes = new List<INode>();
        double? leadingFloatMargin = placedLeadingFloatMargin;
        if (leadingFloatMargin == null && continuationChild == null
            && _leadingFloatMargins.TryGetValue(container, out var known) && known.Width == width && nodes.Contains(known.Child))
            leadingFloatMargin = known.Margin;
        double leadingFloatShift = leadingFloatMargin ?? 0D;
        double leadingExclusionShift = 0D;
        HtmlFloatExclusionHistory? activeFloats = pageBoundary.HasValue || emittedFloats != null
            ? new HtmlFloatExclusionHistory(inheritedFloats) : null;
        // The floats before the first paragraph stand at the edge of this box, which the paragraph's margin moves down.
        void ShiftLeadingFloats(double margin) {
            floatContext.ShiftPlacements(firstLocalFloat, margin - leadingFloatShift);
            leadingFloatShift = margin;
            double offset = margin - leadingExclusionShift;
            if (Math.Abs(offset) <= 0.0001D) return;
            leadingExclusionShift = margin;
            activeFloats?.MoveOwn(offset);
            if (emittedFloats is not List<HtmlFloatExclusion> emitted) return;
            for (int index = 0; index < emitted.Count; index++) emitted[index] = emitted[index].Shift(0D, offset);
        }
        // Beside earlier floats, moving down can also change the horizontal place, so the floats are placed again.
        bool MustPlaceLeadingFloatsAgain(double margin) => placedLeadingFloatMargin == null
            && Math.Abs(margin - leadingFloatShift) > 0.0001D && floatContext.HasFloatsBelow(Math.Min(0D, margin), firstLocalFloat);
        IReadOnlyList<HtmlRenderFlowBlock> PlaceLeadingFloatsAgain(double margin) {
            floatContext.RestorePlacementState(initialFloatState);
            emittedFloats?.Clear();
            return BuildChildBlocks(container, nodes, width, parentStyle, depth, includeGeneratedBefore, includeGeneratedAfter,
                continuationTarget, continuationLogicalCharacters, pageBoundary, inheritedFloats, emittedFloats, floatContext, margin);
        }
        using IEnumerator<TableFlowEntry> entries = EnumerateTableFlowEntries(container, nodes, width, parentStyle).GetEnumerator();
        // The entries read so far, for a pager that returns to an earlier one.
        List<TableFlowEntry>? readEntries = pager == null ? null : new List<TableFlowEntry>();
        double trailingInlineHeight = 0D;
        bool hasTrailingLineBoxes = false;
        for (int entryIndex = 0; ; entryIndex++) {
            if (pager != null && (activeFloats?.Count > 0 || floatContext.HasFloats)) pager = null;
            if (pager != null) {
                if (pager.TryRestart(blocks, complete: false, out ChildFlowRestart restart)) entryIndex = ReturnTo(restart);
                if (inlineNodes.Count == 0) pager.Remember(entryIndex, blocks.Count, flowHeight, adjoiningMargins);
            }
            TableFlowEntry entry;
            if (entryIndex < readEntries?.Count) {
                entry = readEntries[entryIndex];
            } else if (entries.MoveNext()) {
                entry = entries.Current;
                readEntries?.Add(entry);
            } else {
                trailingInlineHeight = FlushInline(out hasTrailingLineBoxes, last: true);
                flowHeight += trailingInlineHeight;
                if (pager == null || !pager.TryRestart(blocks, complete: true, out ChildFlowRestart restart)) break;
                // The loop moves on to the entry that starts the next page.
                entryIndex = ReturnTo(restart) - 1;
                continue;
            }
            if (entry.TableNodes != null) {
                if (seekingContinuation && !entry.TableNodes.OfType<IElement>().Any(element => ReferenceEquals(element, continuationChild))) continue;
                seekingContinuation = false;
                double inlineHeight = FlushInline(out _);
                flowHeight += inlineHeight;
                HtmlRenderBoxStyle tableStyle = CreateAnonymousBoxStyle(parentStyle, "table", "anonymous-table");
                double tableY = flowHeight;
                tableStyle = PlaceIndependentBlockBesideFloats(tableStyle, width, floatContext, ref tableY);
                if (tableY > flowHeight) {
                    blocks.Add(CreateFloatClearanceBlock(width, tableY - flowHeight));
                    flowHeight = tableY;
                }
                TableFormattingStructure formatting = BuildTableFormattingStructure(container, width, tableStyle, depth, entry.TableNodes);
                HtmlRenderFlowBlock tableBlock = LayoutTable(container, width, tableStyle, depth, continuationTarget, formatting);
                blocks.Add(tableBlock);
                flowHeight += tableBlock.NormalFlowAdvance;
                if (continuationTarget != null && formatting.Rows.Any(row => row.Contains(continuationTarget))) {
                    continuationTarget = null;
                    continuationLogicalCharacters = 0;
                }
                adjoiningMargins.Clear();
                continue;
            }
            INode node = entry.Node!;
            CheckCancellation();
            // Later negative margins can return normal flow to an earlier float
            // band. Keep the exclusions; their consumers filter intersections at
            // the current position rather than assuming this cursor is monotone.
            if (IsClosedDisclosureChild(node)) continue;
            if (seekingContinuation) {
                if (node is not IElement candidate || !ReferenceEquals(candidate, continuationChild)) continue;
                seekingContinuation = false;
            }
            if (node is IElement element) {
                if (ShouldSkipElement(element)) {
                    continue;
                }

                HtmlRenderBoxStyle childStyle = ResolveFlowChildStyle(element, width, parentStyle);
                childStyle = ResolveColumnFragmentStyle(element,
                    ForwardContainingHeightBasis(element, childStyle, parentStyle));
                if (childStyle.Display == "none") {
                    continue;
                }
                if (HtmlCssRunningElementParser.TryParsePosition(childStyle.Position, out string runningElementName)) {
                    double inlineHeight = FlushInline(out bool hasInlineLineBoxes);
                    flowHeight += inlineHeight;
                    if (inlineHeight > 0D || hasInlineLineBoxes) adjoiningMargins.Clear();
                    IReadOnlyList<HtmlCssRunningStringAssignment> assignments = CaptureRunningElement(
                        element,
                        runningElementName,
                        width,
                        childStyle,
                        parentStyle,
                        depth + 1);
                    blocks.Add(new HtmlRenderFlowBlock(
                        width,
                        0D,
                        Array.Empty<HtmlRenderVisual>(),
                        HtmlPageBreakTarget.None,
                        HtmlPageBreakTarget.None,
                        false,
                        HtmlRenderStyleResolver.DescribeSource(element),
                        runningStringAssignments: assignments,
                        layoutViewportWidth: CssViewportWidth,
                        layoutViewportHeight: CssViewportHeight));
                    adjoiningMargins.Clear();
                    continue;
                }
                FlattenedSemanticBoundary? flattenedSemanticBoundary = childStyle.Display == "contents"
                    ? CreateFlattenedSemanticBoundary(element, childStyle)
                    : null;
                if (childStyle.Display == "contents" && HasBlockChildren(element, width, childStyle, depth + 1)) {
                    double inlineHeight = FlushInline(out _);
                    flowHeight += inlineHeight;
                    bool carriesContinuation = ContainsElementOrSelf(element, continuationTarget);
                    List<HtmlFloatExclusion>? flattenedFloats = activeFloats != null
                        ? new List<HtmlFloatExclusion>()
                        : null;
                    IReadOnlyList<HtmlRenderFlowBlock> flattenedBlocks = BuildChildBlocks(
                        element,
                        width,
                        childStyle,
                        depth + 1,
                        carriesContinuation ? continuationTarget : null,
                        carriesContinuation ? continuationLogicalCharacters : 0,
                        pageBoundary?.Shift(flowHeight),
                        activeFloats?.Count > 0 ? new HtmlFloatExclusionHistory(activeFloats, 0D, -flowHeight) : null,
                        flattenedFloats, floatContext.At(width, 0D, flowHeight));
                    if (flattenedFloats != null) {
                        foreach (HtmlFloatExclusion exclusion in flattenedFloats) {
                            HtmlFloatExclusion positioned = exclusion.Shift(0D, flowHeight);
                            activeFloats?.Add(positioned);
                            emittedFloats?.Add(positioned);
                        }
                    }
                    foreach (HtmlRenderFlowBlock flattenedBlock in ApplyFlattenedElementSemantics(flattenedBlocks, flattenedSemanticBoundary!)) {
                        blocks.Add(flattenedBlock);
                        flowHeight += flattenedBlock.NormalFlowAdvance;
                    }
                    if (carriesContinuation) {
                        continuationTarget = null;
                        continuationLogicalCharacters = 0;
                    }

                    adjoiningMargins.Clear();
                    continue;
                }
                if (ShouldExtractOutOfFlow(childStyle)) {
                    if (UsesInlineStaticPosition(element, childStyle)) {
                        inlineNodes.Add(node);
                        continue;
                    }
                    double inlineHeight = FlushInline(out bool hasInlineLineBoxes);
                    flowHeight += inlineHeight;
                    if (inlineHeight > 0D || hasInlineLineBoxes) {
                        adjoiningMargins.Clear();
                    }
                    PositionedStaticAnchor? staticAnchor = HtmlRenderStyleResolver.IsBlockElement(element, childStyle)
                        ? new PositionedStaticAnchor(container, 0D, flowHeight)
                        : null;
                    RegisterOutOfFlowElement(container, element, childStyle, parentStyle, depth + 1, staticAnchor);
                    continue;
                }

                if (childStyle.FloatSide != "none" || TryGetPageFloatSide(element, childStyle, out _)
                    || TryGetColumnEdgeFloatSide(element, childStyle, out _, out _)) {
                    inlineNodes.Add(node);
                    continue;
                }

                if (HtmlRenderStyleResolver.IsBlockElement(element, childStyle)) {
                    double leadingY = blocks.Count == 0 ? leadingFloatMargin ?? 0D : flowHeight;
                    double inlineHeight = FlushInline(out bool hasInlineLineBoxes, leadingY);
                    flowHeight += inlineHeight;
                    if (inlineHeight > 0D || hasInlineLineBoxes) {
                        adjoiningMargins.Clear();
                    }
                    // Absolute fixed tracks can enlarge a table beyond its
                    // authored width. Float fitting must use that same minimum.
                    double? tableMinimumOuterWidth = childStyle.Display == "table"
                        && childStyle.TableLayout == "fixed" && childStyle.ExplicitWidth.HasValue
                        && (floatContext.HasFloats || activeFloats?.Count > 0)
                            ? ResolveFixedTableIntrinsicOuterWidth(element, childStyle, width, depth + 1)
                            : null;
                    // Margins between blocks that stand beside each other are collapsed when they are placed.
                    if (IsVerticalFlowChild(element, childStyle, parentStyle)) adjoiningMargins.Clear();
                    double borderOffset = 0D;
                    double? clearanceBottom = null;
                    bool insertedClearance = false;
                    double marginStart = flowHeight - adjoiningMargins.Allocated;
                    var precedingMargins = adjoiningMargins;
                    if (childStyle.ClearSide != "none" && floatContext.HasFloats) {
                        double bottom = floatContext.Clearance(childStyle.ClearSide, firstLocalFloat, out double localBottom);
                        if (bottom > flowHeight) clearanceBottom = bottom;
                        var margins = adjoiningMargins;
                        margins.Add(new HtmlCollapsedMargin(childStyle.MarginTop));
                        double borderTop = flowHeight - adjoiningMargins.Allocated + margins.Collapsed;
                        // A collapsing top margin would move an adjoining float along
                        // with the parent. It cannot provide separation in that case.
                        bool movesFloat = bottom > flowHeight && CanCollapseParentMargin(parentStyle, top: true)
                            && localBottom > flowHeight
                            && blocks.All(block => block.RetainsZeroHeightFlowCarrier || block.CollapsesThrough);
                        if (bottom > flowHeight && (movesFloat || borderTop < bottom)) {
                            blocks.Add(CreateFloatClearanceBlock(width, bottom - flowHeight));
                            flowHeight = bottom;
                            insertedClearance = true;
                            adjoiningMargins.Clear();
                            childStyle = childStyle.Clone();
                            childStyle.MarginTop = 0D;
                        } else {
                            borderOffset = borderTop - flowHeight;
                        }
                    }
                    bool followsLeadingFloats = blocks.Count > 0 && flowHeight <= 0.0001D && childStyle.ClearSide == "none"
                        && CanCollapseParentMargin(parentStyle, top: true) && blocks.All(IsFloatOnlyBlock);
                    if (followsLeadingFloats) {
                        double margin = leadingFloatMargin ?? childStyle.MarginTop;
                        if (MustPlaceLeadingFloatsAgain(margin)) return PlaceLeadingFloatsAgain(margin);
                        ShiftLeadingFloats(margin);
                    }
                    if (activeFloats == null) {
                        double blockY = flowHeight + borderOffset;
                        childStyle = PlaceIndependentBlockBesideFloats(childStyle, width, floatContext, ref blockY, tableMinimumOuterWidth);
                        blockY -= borderOffset;
                        if (blockY > flowHeight + 0.0001D) {
                            blocks.Add(CreateFloatClearanceBlock(width, blockY - flowHeight));
                            flowHeight = blockY;
                            adjoiningMargins.Clear();
                        }
                    }
                    var anticipatedMargins = adjoiningMargins;
                    anticipatedMargins.Add(new HtmlCollapsedMargin(childStyle.MarginTop));
                    double anticipatedMarginAdjustment = adjoiningMargins.Count > 0
                        ? anticipatedMargins.Allocated - anticipatedMargins.Collapsed : 0D;
                    if (adjoiningMargins.Count > 0 && _nestedMarginAdjustments.TryGetValue(element, out double knownAdjustment))
                        anticipatedMarginAdjustment = knownAdjustment;
                    HtmlRenderBoxStyle unavoidedStyle = childStyle.Clone();
                    childStyle = AvoidActiveFloatsForFormattingContext(
                        unavoidedStyle, width, flowHeight, activeFloats, minimumOuterWidth: tableMinimumOuterWidth);
                    childStyle = ResolveOrdinaryIntrinsicWidths(element, childStyle, width, depth + 1);
                    childStyle = ResolveNormalFlowHorizontalAutoMargins(element, childStyle, width);
                    bool carriesContinuation = ContainsElementOrSelf(element, continuationTarget);
                    List<HtmlFloatExclusion>? childFloats = activeFloats != null
                        && ContainsFloats(element, width, childStyle, depth + 1)
                            ? new List<HtmlFloatExclusion>()
                            : null;
                    var floatPlacementState = floatContext.CapturePlacementState();
                    HtmlRenderFlowBlock LayoutPlacedChild() {
                        floatContext.RestorePlacementState(floatPlacementState);
                        return floatContext.HasFloats || activeFloats?.Count > 0 || continuationTarget != null
                            ? LayoutChild() : LayoutColumnSibling(element, width, childStyle, parentStyle, depth + 1, LayoutChild);
                        HtmlRenderFlowBlock LayoutChild() => LayoutElement(
                            element,
                            width,
                            childStyle,
                            parentStyle,
                            depth + 1,
                            carriesContinuation ? continuationTarget : null,
                            carriesContinuation ? continuationLogicalCharacters : 0,
                            pageBoundary?.Shift(flowHeight - anticipatedMarginAdjustment),
                            activeFloats?.Count > 0 && !EstablishesFloatContainingBlock(childStyle) ? new HtmlFloatExclusionHistory(activeFloats,
                                -childStyle.MarginLeft - childStyle.BorderLeftWidth - childStyle.PaddingLeft,
                                -flowHeight + anticipatedMarginAdjustment - childStyle.MarginTop - childStyle.BorderTopWidth - childStyle.PaddingTop) : null,
                            childFloats, floatContext.At(width, 0D, flowHeight - anticipatedMarginAdjustment));
                    }
                    _marginOverlaps.TryGetValue(element, out double expectedOverlap);
                    HtmlRenderFlowBlock childBlock = LayoutPlacedChild();
                    // The lines were fitted beside the earlier floats at another height, so they are laid out once more.
                    if (_marginOverlaps.TryGetValue(element, out double overlap) && Math.Abs(overlap - expectedOverlap) > 0.0001D
                        && floatContext.HasFloatsBelow(flowHeight - anticipatedMarginAdjustment, floatPlacementState.Placements)) {
                        childFloats?.Clear();
                        childBlock = LayoutPlacedChild();
                    }
                    if (activeFloats?.Count > 0 && AvoidsActiveFloatsAsBlock(unavoidedStyle)
                        && (!unavoidedStyle.ExplicitHeight.HasValue || unavoidedStyle.Display == "table")) {
                        // Auto height and a table's height beyond its authored
                        // minimum are only known after layout. Recheck the
                        // float bands with that height so a short box can stay
                        // beside a float without a taller box crossing a later one.
                        for (int attempt = 0; attempt <= activeFloats.Count; attempt++) {
                            double measuredHeight = Math.Max(0.01D,
                                childBlock.Height - childStyle.MarginTop - childStyle.MarginBottom);
                            HtmlRenderBoxStyle measuredStyle = AvoidActiveFloatsForFormattingContext(
                                unavoidedStyle, width, flowHeight, activeFloats, measuredHeight, tableMinimumOuterWidth);
                            measuredStyle = ResolveOrdinaryIntrinsicWidths(element, measuredStyle, width, depth + 1);
                            measuredStyle = ResolveNormalFlowHorizontalAutoMargins(element, measuredStyle, width);
                            if (Math.Abs(measuredStyle.MarginTop - childStyle.MarginTop) <= 0.0001D
                                && Math.Abs(measuredStyle.MarginLeft - childStyle.MarginLeft) <= 0.0001D
                                && Math.Abs(measuredStyle.MarginRight - childStyle.MarginRight) <= 0.0001D) break;
                            childStyle = measuredStyle;
                            childFloats?.Clear();
                            childBlock = LayoutPlacedChild();
                        }
                    }
                    if (followsLeadingFloats) {
                        double margin = childBlock.HasCollapsibleMargins ? childBlock.CollapsibleMarginTop : 0D;
                        _leadingFloatMargins[container] = (element, width, margin);
                        if (MustPlaceLeadingFloatsAgain(margin)) return PlaceLeadingFloatsAgain(margin);
                        if (Math.Abs(margin - leadingFloatShift) > 0.0001D) {
                            floatContext.RestorePlacementState(floatPlacementState);
                            ShiftLeadingFloats(margin);
                            childFloats?.Clear();
                            childBlock = LayoutPlacedChild();
                        }
                    }
                    // Descendant controls and inherited page names are only known
                    // after layout. Keep the sibling group intact until that point.
                    if (StartsPageMarginGroup(blocks.Count > 0 ? blocks[blocks.Count - 1] : null, childBlock)) {
                        adjoiningMargins.Clear();
                        if (Math.Abs(anticipatedMarginAdjustment) > 0.0001D) {
                            anticipatedMarginAdjustment = 0D;
                            childFloats?.Clear();
                            childBlock = LayoutPlacedChild();
                        }
                    }
                    double marginAdjustment = 0D;
                    if (childBlock.HasCollapsibleMargins && adjoiningMargins.Count > 0) {
                        adjoiningMargins.Add(childBlock.CollapsibleMarginTopGroup);
                        if (!childBlock.CollapsesThrough) {
                            marginAdjustment = adjoiningMargins.Allocated - adjoiningMargins.Collapsed;
                        }
                    }
                    // The first descendant may have collapsed its margin into the cleared
                    // block after the initial placement. A negative one can't lift the block
                    // above the float, and a positive one counts from where the block would
                    // stand without the clear, so it isn't added below the float again.
                    if (clearanceBottom.HasValue && childBlock.HasCollapsibleMargins) {
                        double borderTop = flowHeight - marginAdjustment + childBlock.CollapsibleMarginTop;
                        double clearedTop = Math.Max(borderTop, clearanceBottom.Value);
                        if (insertedClearance && !childBlock.CollapsesThrough) {
                            precedingMargins.Add(childBlock.CollapsibleMarginTopGroup);
                            clearedTop = Math.Max(marginStart + precedingMargins.Collapsed, clearanceBottom.Value);
                        }
                        if (Math.Abs(clearedTop - borderTop) > 0.0001D) {
                            marginAdjustment -= clearedTop - borderTop;
                            adjoiningMargins.Clear();
                            // Recompute line widths at the cleared origin as well
                            // as moving the finished border and its descendants.
                            anticipatedMarginAdjustment = marginAdjustment;
                            childFloats?.Clear();
                            childBlock = LayoutPlacedChild();
                        }
                    }
                    if (carriesContinuation) {
                        continuationTarget = null;
                        continuationLogicalCharacters = 0;
                    }
                    // A margin of a nested block is only known now. Beside earlier floats the content may fit differently there.
                    if (Math.Abs(marginAdjustment - anticipatedMarginAdjustment) > 0.0001D
                        && floatContext.HasFloatsBelow(flowHeight - Math.Max(marginAdjustment, anticipatedMarginAdjustment), floatPlacementState.Placements)) {
                        _nestedMarginAdjustments[element] = anticipatedMarginAdjustment = marginAdjustment;
                        childFloats?.Clear();
                        childBlock = LayoutPlacedChild();
                    }
                    childBlock = childBlock.AdjustLeadingFlowSpace(marginAdjustment);
                    if (Math.Abs(marginAdjustment - anticipatedMarginAdjustment) > 0.0001D)
                        floatContext.ShiftPlacements(floatPlacementState.Placements, anticipatedMarginAdjustment - marginAdjustment);
                    if (childFloats != null) {
                        foreach (HtmlFloatExclusion exclusion in childFloats) {
                            HtmlFloatExclusion positioned = exclusion.Shift(
                                childStyle.MarginLeft + childStyle.BorderLeftWidth + childStyle.PaddingLeft,
                                flowHeight - marginAdjustment + childStyle.MarginTop + childStyle.BorderTopWidth + childStyle.PaddingTop);
                            activeFloats?.Add(positioned);
                            emittedFloats?.Add(positioned);
                        }
                    }
                    if (RecordsNormalFlowPlacement(element)) {
                        HtmlRenderBoxStyle placementStyle = childStyle.Clone();
                        ApplyVerticalAutoMargins(element, placementStyle, parentStyle, width);
                        if (childBlock.HasCollapsibleMargins) {
                            placementStyle.MarginTop = childBlock.CollapsibleMarginTop;
                            placementStyle.MarginBottom = childBlock.CollapsibleMarginBottom;
                        }
                        StoreNormalFlowPlacement(element, container, 0D, flowHeight - marginAdjustment, placementStyle);
                    }
                    blocks.Add(childBlock);
                    flowHeight += childBlock.NormalFlowAdvance;
                    if (!childBlock.HasCollapsibleMargins) {
                        adjoiningMargins.Clear();
                    } else if (childBlock.CollapsesThrough) {
                        if (adjoiningMargins.Count == 0) {
                            adjoiningMargins.Reset(childBlock.CollapsibleMarginTopGroup);
                        }
                        adjoiningMargins.Add(childBlock.CollapsibleMarginBottomGroup);
                        double collapsed = adjoiningMargins.Collapsed;
                        double trailingAdjustment = adjoiningMargins.Allocated - collapsed;
                        if (Math.Abs(trailingAdjustment) > 0.0001D) {
                            HtmlRenderFlowBlock adjusted = childBlock.AdjustTrailingFlowSpace(trailingAdjustment);
                            blocks[blocks.Count - 1] = adjusted;
                            flowHeight += adjusted.NormalFlowAdvance - childBlock.NormalFlowAdvance;
                            childBlock = adjusted;
                        }
                        adjoiningMargins.SetAllocated(collapsed);
                    } else {
                        adjoiningMargins.Reset(childBlock.CollapsibleMarginBottomGroup);
                    }
                    continue;
                }
            }

            inlineNodes.Add(node);
        }

        if (ownsFloatContext && floatContext.Bottom > flowHeight) {
            blocks.Add(CreateFloatClearanceBlock(width, floatContext.Bottom - flowHeight));
            flowHeight = floatContext.Bottom;
        }
        if (trailingInlineHeight > 0D || hasTrailingLineBoxes) adjoiningMargins.Clear();
        if (includeGeneratedAfter && !joinsAfter) AddGeneratedContentBlock(blocks, container, HtmlPseudoElementKind.After, width, parentStyle, floatContext, flowHeight);
        return blocks;

        double FlushInline(out bool hasLineBoxes, double? top = null, bool last = false) {
            double y = top ?? flowHeight;
            return FlushInlineNodes(blocks, inlineNodes, width, parentStyle, container, depth, out hasLineBoxes, pageBoundary?.Shift(y),
                activeFloats, emittedFloats, flowHeight, floatContext.At(width, 0D, y), joinsBefore && blocks.Count == 0, joinsAfter && last);
        }

        int ReturnTo(ChildFlowRestart restart) {
            blocks.RemoveRange(restart.Blocks, blocks.Count - restart.Blocks);
            inlineNodes.Clear();
            flowHeight = restart.FlowHeight;
            adjoiningMargins = restart.Margins;
            return restart.Entry;
        }
    }

    /// <summary>Whether inline generated content has text or an inline element next to it, which then share a line.</summary>
    private bool JoinsInlineContent(IElement container, HtmlPseudoElementKind kind, IEnumerable<INode> nodes, double width, HtmlRenderBoxStyle parentStyle) {
        if (!_generatedContent.TryGetContent(container, kind, out _)
            || !_styleResolver.TryResolvePseudo(container, kind, width, parentStyle, out HtmlRenderBoxStyle style)
            || !style.Display.StartsWith("inline", StringComparison.Ordinal) || style.FloatSide != "none"
            || style.Position is "absolute" or "fixed") return false;
        foreach (INode node in kind == HtmlPseudoElementKind.Before ? nodes : nodes.Reverse()) {
            if (node is IText text) {
                if (text.Data.All(IsCollapsibleCssWhitespace)) continue;
                return true;
            }
            if (node is not IElement element || ShouldSkipElement(element)) continue;
            HtmlRenderBoxStyle child = _styleResolver.Resolve(element, width, parentStyle);
            if (child.Display == "none") continue;
            return child.Display.StartsWith("inline", StringComparison.Ordinal) && child.FloatSide == "none"
                && child.Position is "static" or "relative" or "sticky" && !ContainsFloatingDescendant(element, width, child, 1);
        }
        return false;
    }

    private static IElement? FindDirectChildContaining(IElement container, IElement? target) {
        if (target == null || ReferenceEquals(container, target)) return null;
        IElement? current = target;
        while (current?.ParentElement != null && !ReferenceEquals(current.ParentElement, container)) {
            current = current.ParentElement;
        }
        return current?.ParentElement != null && ReferenceEquals(current.ParentElement, container) ? current : null;
    }

    /// <summary>Lets a set of elements also tell which elements contain one of them.</summary>
    private static void AddElementAndAncestors(HashSet<IElement> elements, IElement element) {
        for (IElement? current = element; current != null && elements.Add(current); current = current.ParentElement) { }
    }

    private static bool ContainsElementOrSelf(IElement candidate, IElement? target) {
        for (IElement? current = target; current != null; current = current.ParentElement) {
            if (ReferenceEquals(candidate, current)) return true;
        }
        return false;
    }

    private struct AdjoiningMarginState {
        private double _positive;
        private double _negative;

        internal int Count { get; private set; }
        internal double Allocated { get; private set; }
        internal double Collapsed => _positive + _negative;

        internal void Add(HtmlCollapsedMargin margin) {
            Count++;
            Allocated += margin.Value;
            _positive = Math.Max(_positive, margin.Positive);
            _negative = Math.Min(_negative, margin.Negative);
        }

        internal void Clear() {
            this = default;
        }

        internal void Reset(HtmlCollapsedMargin margin) {
            this = default;
            Add(margin);
        }

        internal void SetAllocated(double value) {
            Allocated = value;
        }
    }

}
