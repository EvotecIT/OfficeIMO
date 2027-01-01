using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock ApplyElementSemantics(HtmlRenderFlowBlock block, IElement element, HtmlRenderBoxStyle style) {
        RegisterBookmark(element, style);
        ReportUnsupportedSemanticTag(element, style);
        if (IsFirstColumnSourceFragment(element))
            block = AddTargetPageAnchor(block, element, Math.Max(0D, style.MarginTop));
        int nodeId = GetSemanticNodeId(element);
        string structureElementKey = "html-element:" + nodeId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (IsFirstColumnSourceFragment(element) && ShouldAssignNavigationNode(style) && !style.BookmarkSuppressed) {
            string anchorText = ResolveBookmarkAnchorText(element, style);
            if (anchorText.Length > 0 && !ContainsBookmarkAnchor(block.Visuals, nodeId)) {
                block = block.WithVisuals(block.Visuals.Concat(new HtmlRenderVisual[] {
                    new HtmlRenderBookmarkAnchor(
                        nodeId,
                        anchorText,
                        style.MarginLeft,
                        style.MarginTop,
                        0.01D,
                        0.01D,
                        block.Visuals.Count,
                        HtmlRenderStyleResolver.DescribeSource(element))
                }));
            }
        }
        HtmlRenderFlowBlock listBlock = style.SemanticArtifact || style.SemanticGroupRoleOverride.HasValue
            ? block
            : ApplyListSemantics(block, element, structureElementKey,
                logicalOrder: GetSemanticSourceOrder(element), listStyleType: style.ListStyleType);
        HtmlRenderSemanticGroupRole role;
        if (style.SemanticArtifact) role = HtmlRenderSemanticGroupRole.Artifact;
        else if (style.SemanticGroupRoleOverride.HasValue) role = style.SemanticGroupRoleOverride.Value;
        else if (!TryResolveSemanticGroupRole(element.TagName, out role)) {
            // Each flex container supplies the parent scope for item source indices.
            // Independent untagged rows must not interleave their logical children.
            if (style.Display == "flex" || style.Display == "inline-flex") role = HtmlRenderSemanticGroupRole.Division;
            else if (TryGetColumnSourceFragment(element, out _)
                || _columnSourceFlowContext?.OpacityOwners.ContainsKey(element) == true)
                role = HtmlRenderSemanticGroupRole.Division;
            else return WrapEditableLayoutRegion(listBlock, element, style);
        }
        HtmlRenderFlowBlock semanticBlock = WrapSemanticBlock(listBlock, role,
            HtmlRenderStyleResolver.DescribeSource(element), structureElementKey,
            logicalOrder: GetSemanticSourceOrder(element), listStyleType: style.ListStyleType);
        return WrapEditableLayoutRegion(semanticBlock, element, style);
    }

    private HtmlRenderFlowBlock AddTargetPageAnchor(HtmlRenderFlowBlock block, IElement element, double top = 0D) {
        var destinations = new List<HtmlRenderVisual>();
        AddElementNamedDestination(destinations, element, 0D, top, block.Visuals.Count);
        return destinations.Count == 0 ? block : block.WithVisuals(block.Visuals.Concat(destinations));
    }

    private void AddElementNamedDestination(
        ICollection<HtmlRenderVisual> destinations,
        IElement element,
        double x,
        double y,
        int paintOrder) {
        string source = HtmlRenderStyleResolver.DescribeSource(element) + ":target-page-anchor";
        foreach (string name in GetNamedDestinations(element)) {
            destinations.Add(new HtmlRenderNamedDestination(QualifyDestination(name), x, y, paintOrder++, source));
        }
    }

    private void AddInlineNamedDestinationRun(
        IElement element,
        HtmlRenderBoxStyle style,
        double paintOffsetX,
        double paintOffsetY,
        ICollection<HtmlInlineRun> runs) {
        if (style.FloatSide == "footnote") return;
        string source = HtmlRenderStyleResolver.DescribeSource(element) + ":target-page-anchor";
        foreach (string name in GetNamedDestinations(element)) {
            var destination = new HtmlRenderNamedDestination(QualifyDestination(name), 0D, 0D, 0, source);
            var markerBlock = new HtmlRenderFlowBlock(
                0D,
                0.01D,
                new HtmlRenderVisual[] { destination },
                HtmlPageBreakTarget.None,
                HtmlPageBreakTarget.None,
                false,
                source);
            runs.Add(new HtmlInlineRun(
                markerBlock,
                style,
                null,
                source,
                paintOffsetX,
                paintOffsetY,
                element,
                isFlowMarker: true));
        }
    }

    private IEnumerable<string> GetNamedDestinations(IElement element) {
        string? id = element.Id;
        if (IsNamedDestinationTarget(id, element)) yield return id!;
        string? name = element.GetAttribute("name");
        if (!string.Equals(name, id, StringComparison.Ordinal) && IsNamedDestinationTarget(name, element)) yield return name!;
    }

    private bool IsNamedDestinationTarget(string? name, IElement element) {
        if (name == null || name.Length == 0 || name == "top" && !_options.IsPublicationSection) return false;
        return _namedDestinationIds.Contains(name)
            && _namedDestinationTargets.TryGetValue(name, out IElement? target)
            && ReferenceEquals(target, element);
    }

    private HtmlRenderFlowBlock ApplySpecializedElementSemantics(HtmlRenderFlowBlock block, IElement element, HtmlRenderBoxStyle style) {
        RegisterBookmark(element, style);
        ReportUnsupportedSemanticTag(element, style);
        block = AddTargetPageAnchor(block, element, Math.Max(0D, style.MarginTop));
        int nodeId = GetSemanticNodeId(element);
        string structureElementKey = "html-element:" + nodeId.ToString(System.Globalization.CultureInfo.InvariantCulture);
        if (ShouldAssignNavigationNode(style) && !style.BookmarkSuppressed) {
            string anchorText = ResolveBookmarkAnchorText(element, style);
            if (anchorText.Length > 0) {
                block = block.WithVisuals(block.Visuals.Concat(new HtmlRenderVisual[] {
                    new HtmlRenderBookmarkAnchor(
                        nodeId,
                        anchorText,
                        0D,
                        0D,
                        0.01D,
                        0.01D,
                        block.Visuals.Count,
                        HtmlRenderStyleResolver.DescribeSource(element))
                }));
            }
        }
        if (!style.SemanticArtifact && !style.SemanticGroupRoleOverride.HasValue) return WrapEditableLayoutRegion(block, element, style);
        HtmlRenderSemanticGroupRole role = style.SemanticArtifact
            ? HtmlRenderSemanticGroupRole.Artifact
            : style.SemanticGroupRoleOverride!.Value;
        HtmlRenderFlowBlock semanticBlock = WrapSemanticBlock(block, role,
            HtmlRenderStyleResolver.DescribeSource(element), structureElementKey,
            logicalOrder: GetSemanticSourceOrder(element), listStyleType: style.ListStyleType);
        return WrapEditableLayoutRegion(semanticBlock, element, style);
    }

    private HtmlRenderFlowBlock WrapEditableLayoutRegion(
        HtmlRenderFlowBlock block,
        IElement element,
        HtmlRenderBoxStyle style,
        HtmlRenderLayoutRegionKind? forcedKind = null) {
        if (!_options.EnableEditableLayoutRegions) return block;
        string? sourceKey = _suppressedEditableLayoutRegionMarkers.Contains(element)
            ? null
            : HtmlEditableLayoutProjector.GetRegionSourceKey(element);
        if (string.IsNullOrWhiteSpace(sourceKey)) return block;
        if (!style.PaintVisible) return block;
        if (!forcedKind.HasValue
            && style.Position != "absolute" && style.Position != "fixed"
            && style.FloatSide != "left" && style.FloatSide != "right"
            && style.Display != "flex" && style.Display != "inline-flex"
            && style.Display != "grid" && style.Display != "inline-grid") return block;
        HtmlRenderLayoutRegionKind kind = forcedKind ?? ResolveEditableLayoutRegionKind(style);
        int zIndex = int.TryParse(style.ZIndex, System.Globalization.NumberStyles.Integer,
            System.Globalization.CultureInfo.InvariantCulture, out int parsedZIndex) ? parsedZIndex : 0;
        double availableBoxWidth = Math.Max(1D, block.Width - style.MarginLeft - style.MarginRight);
        double boxWidth = ResolveBoxWidth(availableBoxWidth, style);
        double boxHeight = style.ExplicitHeight.HasValue || style.AspectRatio.HasValue
            ? ResolveBoxHeight(Math.Max(0.01D, block.Height - style.MarginTop - style.MarginBottom), boxWidth, style)
            : Math.Max(0.01D, block.Height - style.MarginTop - style.MarginBottom);
        return block.WithVisuals(new[] {
            new HtmlRenderLayoutRegion(
                sourceKey!,
                kind,
                CollapseFlexText(ResolveLogicalText(block.Visuals, string.Empty)),
                style.Position,
                style.FloatSide,
                zIndex,
                style.BackgroundImageLayerCount,
                style.BoxShadowLayerCount,
                style.BackgroundColor,
                style.MarginLeft,
                style.MarginTop,
                boxWidth,
                boxHeight,
                block.Visuals,
                0,
                HtmlRenderStyleResolver.DescribeSource(element))
        });
    }

    private static HtmlRenderLayoutRegionKind ResolveEditableLayoutRegionKind(HtmlRenderBoxStyle style) {
        if (style.Position == "absolute" || style.Position == "fixed") return HtmlRenderLayoutRegionKind.Positioned;
        if (style.FloatSide == "left" || style.FloatSide == "right") return HtmlRenderLayoutRegionKind.Floating;
        return style.Display == "grid" || style.Display == "inline-grid"
            ? HtmlRenderLayoutRegionKind.Grid
            : HtmlRenderLayoutRegionKind.Flex;
    }

    private HtmlRenderFlowBlock LayoutElementWithoutEditableRegionMarker(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle parentStyle,
        int depth, IElement? continuationTarget = null, int continuationCharacters = 0, PagedFloatBoundary? pageBoundary = null) {
        string? sourceKey = HtmlEditableLayoutProjector.GetRegionSourceKey(element);
        if (sourceKey == null) return LayoutElement(element, containingWidth, style, parentStyle, depth, continuationTarget, continuationCharacters, pageBoundary);
        _suppressedEditableLayoutRegionMarkers.Add(element);
        try {
            return LayoutElement(element, containingWidth, style, parentStyle, depth, continuationTarget, continuationCharacters, pageBoundary);
        } finally {
            _suppressedEditableLayoutRegionMarkers.Remove(element);
        }
    }

    private IReadOnlyList<HtmlRenderFlowBlock> ApplyFlattenedElementSemantics(
        IReadOnlyList<HtmlRenderFlowBlock> blocks,
        FlattenedSemanticBoundary boundary) {
        if (blocks.Count == 0) return blocks;
        var result = new List<HtmlRenderFlowBlock>(blocks.Count);
        for (int index = 0; index < blocks.Count; index++) {
            result.Add(ApplyFlattenedSemanticBoundary(blocks[index], boundary, index == 0));
        }
        return result;
    }

    private FlattenedSemanticBoundary CreateFlattenedSemanticBoundary(IElement element, HtmlRenderBoxStyle style) {
        if (_flattenedSemanticBoundaries.TryGetValue(element, out FlattenedSemanticBoundary? existing)) return existing;
        RegisterBookmark(element, style);
        ReportUnsupportedSemanticTag(element, style);
        int nodeId = GetSemanticNodeId(element);
        bool hasNavigation = ShouldAssignNavigationNode(style) && !style.BookmarkSuppressed;
        HtmlRenderSemanticGroupRole? role = style.SemanticArtifact
            ? HtmlRenderSemanticGroupRole.Artifact
            : style.SemanticGroupRoleOverride;
        if (!role.HasValue && TryResolveSemanticGroupRole(element.TagName, out HtmlRenderSemanticGroupRole naturalRole)) {
            role = naturalRole;
        }
        var boundary = new FlattenedSemanticBoundary(
            element,
            style,
            role,
            nodeId,
            hasNavigation ? ResolveBookmarkAnchorText(element, style) : string.Empty,
            "html-display-contents:" + nodeId.ToString(System.Globalization.CultureInfo.InvariantCulture));
        _flattenedSemanticBoundaries[element] = boundary;
        return boundary;
    }

    private HtmlRenderFlowBlock ApplyFlattenedSemanticBoundary(
        HtmlRenderFlowBlock block,
        FlattenedSemanticBoundary boundary,
        bool firstFragment, int? logicalOrder = null) {
        logicalOrder = GetSemanticSourceOrder(boundary.Element) ?? logicalOrder;
        double anchorTop = Math.Max(0D, block.CollapsibleMarginTop);
        firstFragment &= IsFirstColumnSourceFragment(boundary.Element);
        if (firstFragment) block = AddTargetPageAnchor(block, boundary.Element, anchorTop);
        string anchorText = boundary.AnchorText.Length > 0
            ? boundary.AnchorText
            : ResolveVisibleBookmarkText(boundary.Element);
        if (firstFragment
            && anchorText.Length > 0
            && !ContainsBookmarkAnchor(block.Visuals, boundary.NodeId)) {
            block = block.WithVisuals(block.Visuals.Concat(new HtmlRenderVisual[] {
                new HtmlRenderBookmarkAnchor(
                    boundary.NodeId,
                    anchorText,
                    0D,
                    anchorTop,
                    0.01D,
                    0.01D,
                    block.Visuals.Count,
                    boundary.Source)
            }));
        }

        HtmlRenderFlowBlock semanticBlock = boundary.Style.SemanticArtifact || boundary.Style.SemanticGroupRoleOverride.HasValue
            ? block
            : ApplyListSemantics(block, boundary.Element, boundary.StructureElementKey, logicalOrder, boundary.Style.ListStyleType);
        if (!boundary.Role.HasValue) return semanticBlock;
        return WrapSemanticBlock(semanticBlock, boundary.Role.Value, boundary.Source, boundary.StructureElementKey, logicalOrder, boundary.Style.ListStyleType);
    }

    /// <summary>Preserves a semantic ancestor on ordinary, repeated-header and repeated-footer fragments.</summary>
    private static HtmlRenderFlowBlock WrapSemanticBlock(HtmlRenderFlowBlock block,
        HtmlRenderSemanticGroupRole role, string? source, string? structureElementKey, int? logicalOrder = null, string? listStyleType = null) {
        IReadOnlyList<HtmlRenderVisual> Wrap(IReadOnlyList<HtmlRenderVisual> visuals, double height) =>
            new[] {
                new HtmlRenderSemanticGroup(role, 0D, 0D,
                    Math.Max(0.01D, block.Width), Math.Max(0.01D, height), visuals,
                    0, source, structureElementKey: structureElementKey, logicalOrder: logicalOrder, listStyleType: listStyleType)
            };
        return WrapSemanticFragments(block, Wrap);
    }

    private static HtmlRenderFlowBlock WrapSemanticFragments(HtmlRenderFlowBlock block,
        Func<IReadOnlyList<HtmlRenderVisual>, double, IReadOnlyList<HtmlRenderVisual>> wrap) =>
        block.WithVisuals(wrap(block.Visuals, block.Height),
            continuationGroups: block.ContinuationGroups.Select(group => new HtmlRenderContinuationGroup(
                group.StartsAfter, group.EndsAt, group.Height, wrap(group.Visuals, group.Height))),
            trailingGroups: block.TrailingGroups.Select(group => new HtmlRenderTrailingGroup(
                group.StartsAt, group.ContentEndsAt, group.SourceEndsAt, group.Height, wrap(group.Visuals, group.Height), group.Tail)));

    private sealed class FlattenedSemanticBoundary {
        internal FlattenedSemanticBoundary(
            IElement element,
            HtmlRenderBoxStyle style,
            HtmlRenderSemanticGroupRole? role,
            int nodeId,
            string anchorText,
            string structureElementKey) {
            Element = element;
            Style = style;
            Role = role;
            NodeId = nodeId;
            AnchorText = anchorText;
            StructureElementKey = structureElementKey;
            Source = HtmlRenderStyleResolver.DescribeSource(element);
        }

        internal IElement Element { get; }
        internal HtmlRenderBoxStyle Style { get; }
        internal HtmlRenderSemanticGroupRole? Role { get; }
        internal int NodeId { get; }
        internal string AnchorText { get; }
        internal string StructureElementKey { get; }
        internal string Source { get; }
    }

    private sealed class FlattenedSemanticPlacement {
        internal FlattenedSemanticPlacement(FlattenedSemanticBoundary boundary, bool firstFragment, int logicalOrder) {
            Boundary = boundary;
            FirstFragment = firstFragment;
            LogicalOrder = logicalOrder;
        }

        internal FlattenedSemanticBoundary Boundary { get; }
        internal bool FirstFragment { get; }
        internal int LogicalOrder { get; }
    }

    private string ResolveBookmarkAnchorText(IElement element, HtmlRenderBoxStyle style) {
        if (!string.IsNullOrWhiteSpace(style.BookmarkLabel)) return style.BookmarkLabel!.Trim();
        string renderedText = ResolveVisibleBookmarkText(element, out bool rootVisible);
        if (renderedText.Length > 0) return renderedText;
        if (!rootVisible) return string.Empty;
        return CollapseFlexText(element.GetAttribute("aria-label")
            ?? element.GetAttribute("alt")
            ?? element.GetAttribute("title")
            ?? string.Empty);
    }

    private string ResolveVisibleBookmarkText(IElement element) => ResolveVisibleBookmarkText(element, out _);

    private string ResolveVisibleBookmarkText(IElement element, out bool rootVisible) {
        if (IsInsideClosedDisclosure(element) || ShouldSkipElement(element)
            || !TryResolveBookmarkTextState(element, inheritedVisibility: true, out bool visible, out bool prunesSubtree)
            || prunesSubtree) {
            rootVisible = false;
            return string.Empty;
        }
        rootVisible = visible;
        return CollapseFlexText(string.Concat(EnumerateVisibleBookmarkText(element.ChildNodes, visible)));
    }

    private IEnumerable<string> EnumerateVisibleBookmarkText(IEnumerable<INode> nodes, bool inheritedVisibility) {
        foreach (INode node in nodes) {
            if (IsClosedDisclosureChild(node)) continue;
            if (node is IText text) {
                if (inheritedVisibility) yield return text.Data;
                continue;
            }
            if (node is not IElement element
                || ShouldSkipElement(element)
                || !TryResolveBookmarkTextState(element, inheritedVisibility, out bool visible, out bool prunesSubtree)
                || prunesSubtree) {
                continue;
            }
            foreach (string childText in EnumerateVisibleBookmarkText(element.ChildNodes, visible)) yield return childText;
        }
    }

    private bool TryResolveBookmarkTextState(IElement element, bool inheritedVisibility, out bool visible, out bool prunesSubtree) {
        if (_layoutStyles.TryGetValue(element, out HtmlRenderBoxStyle? layoutStyle)) {
            visible = layoutStyle.PaintVisible;
            prunesSubtree = layoutStyle.Display == "none" || layoutStyle.SemanticArtifact;
            return true;
        }
        if (!_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computedStyle)) {
            visible = inheritedVisibility;
            prunesSubtree = HtmlRenderStyleResolver.ResolveDisplay(element, string.Empty) == "none";
            return true;
        }

        string visibility = computedStyle.GetValue("visibility").Trim().ToLowerInvariant();
        visible = visibility == "visible"
            ? true
            : visibility == "hidden" || visibility == "collapse"
                ? false
                : inheritedVisibility;
        prunesSubtree = HtmlRenderStyleResolver.ResolveDisplay(element, computedStyle.GetValue("display")) == "none"
            || string.Equals(computedStyle.GetValue("-officeimo-pdf-tag-type"), "artifact", StringComparison.OrdinalIgnoreCase)
            || string.Equals(computedStyle.GetValue("-officeimo-pdf-tag-type"), "none", StringComparison.OrdinalIgnoreCase);
        return true;
    }

    private HtmlRenderVisual ApplyInlineElementSemantics(HtmlRenderVisual visual, HtmlInlineRun run) {
        if (!run.InlineSemanticGroupRole.HasValue) return visual;
        HtmlRenderSemanticGroupRole role = run.InlineSemanticGroupRole.Value;
        if (visual is HtmlRenderSemanticGroup existing && existing.Role == role) return visual;
        return new HtmlRenderSemanticGroup(
            role,
            visual.X,
            visual.Y,
            Math.Max(0.01D, visual.Width),
            Math.Max(0.01D, visual.Height),
            new[] { visual },
            visual.PaintOrder,
            run.Source,
            layoutY: visual.LayoutY,
            structureElementKey: run.InlineSemanticGroupKey,
            layoutHeight: visual.LayoutHeight);
    }

    private static bool ContainsBookmarkAnchor(IEnumerable<HtmlRenderVisual> visuals, int semanticNodeId) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderBookmarkAnchor anchor && anchor.SemanticNodeId == semanticNodeId) return true;
            IEnumerable<HtmlRenderVisual>? children = visual is HtmlRenderSemanticGroup semantic ? semantic.Visuals
                : visual is HtmlRenderLogicalTextGroup logical ? logical.Visuals
                : visual is HtmlRenderClipGroup clip ? clip.Visuals
                : visual is HtmlRenderPathClipGroup pathClip ? pathClip.Visuals
                : visual is HtmlRenderEffectGroup effect ? effect.Visuals
                : visual is HtmlRenderFormField form ? form.Visuals
                : null;
            if (children != null && ContainsBookmarkAnchor(children, semanticNodeId)) return true;
        }
        return false;
    }

    private void RegisterInlineSemanticControls(IElement element, HtmlRenderBoxStyle style) {
        RegisterBookmark(element, style);
        ReportUnsupportedSemanticTag(element, style);
    }

    private void ReportUnsupportedSemanticTag(IElement element, HtmlRenderBoxStyle style) {
        if (style.UnsupportedSemanticTag.Length == 0) return;
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.PdfSemanticTagUnsupported,
            "A PDF semantic tag override was invalid and automatic HTML semantics were used.",
            OfficeDiagnosticSeverity.Warning,
            HtmlRenderStyleResolver.DescribeSource(element),
            "-officeimo-pdf-tag-type=" + style.UnsupportedSemanticTag,
            OfficeConversionLossKind.Approximation);
    }

    private void RegisterBookmark(IElement element, HtmlRenderBoxStyle style) {
        if (style.UnsupportedBookmark.Length > 0) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.BookmarkValueUnsupported,
                "A CSS bookmark value used automatic heading navigation.",
                OfficeDiagnosticSeverity.Warning,
                HtmlRenderStyleResolver.DescribeSource(element),
                style.UnsupportedBookmark,
                OfficeConversionLossKind.Approximation);
        }
        if (style.SemanticArtifact) return;
        bool automaticHeading = HtmlRenderHeading.TryGetLevel(style.SemanticRole, out int headingLevel);
        if (!automaticHeading && !style.BookmarkLevel.HasValue) return;
        int nodeId = GetSemanticNodeId(element);
        int level = style.BookmarkLevel ?? headingLevel;
        _bookmarkDefinitions[nodeId] = new HtmlRenderBookmarkDefinition(level, style.BookmarkLabel, style.BookmarkState, style.BookmarkSuppressed, GetSemanticSourceOrder(element) ?? int.MaxValue);
    }

    private static bool TryResolveSemanticGroupRole(string tagName, out HtmlRenderSemanticGroupRole role) {
        string tag = tagName.ToLowerInvariant();
        if (tag == "p") {
            role = HtmlRenderSemanticGroupRole.Paragraph;
            return true;
        }
        if (tag == "h1") {
            role = HtmlRenderSemanticGroupRole.Heading1;
            return true;
        }
        if (tag == "h2") {
            role = HtmlRenderSemanticGroupRole.Heading2;
            return true;
        }
        if (tag == "h3") {
            role = HtmlRenderSemanticGroupRole.Heading3;
            return true;
        }
        if (tag == "h4") {
            role = HtmlRenderSemanticGroupRole.Heading4;
            return true;
        }
        if (tag == "h5") {
            role = HtmlRenderSemanticGroupRole.Heading5;
            return true;
        }
        if (tag == "h6") {
            role = HtmlRenderSemanticGroupRole.Heading6;
            return true;
        }
        if (tag == "main" || tag == "section" || tag == "article" || tag == "nav" || tag == "aside") {
            role = HtmlRenderSemanticGroupRole.Section;
            return true;
        }
        if (tag == "header" || tag == "footer") {
            role = HtmlRenderSemanticGroupRole.Division;
            return true;
        }

        role = default;
        return false;
    }
}
