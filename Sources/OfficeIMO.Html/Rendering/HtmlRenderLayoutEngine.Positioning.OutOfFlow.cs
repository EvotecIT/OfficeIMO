using AngleSharp.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private bool IsRootLayoutContainer(IElement element) => ReferenceEquals(element, _document.Body ?? _document.DocumentElement);

    private static bool ShouldExtractOutOfFlow(HtmlRenderBoxStyle childStyle) {
        return childStyle.Position == "absolute" || childStyle.Position == "fixed";
    }

    private void RegisterOutOfFlowElement(
        IElement container,
        IElement element,
        HtmlRenderBoxStyle style,
        HtmlRenderBoxStyle parentStyle,
        int depth,
        PositionedStaticAnchor? staticAnchor = null) {
        IElement root = _document.Body ?? _document.DocumentElement ?? container;
        IReadOnlyList<PositionedArtifactBoundary> artifactBoundaries = ResolvePositionedArtifactBoundaries(element.ParentElement, parentStyle);
        IReadOnlyList<FlattenedSemanticBoundary> flattenedSemanticBoundaries = ResolvePositionedFlattenedSemanticBoundaries(element.ParentElement);
        bool authoredFixed = style.Position == "fixed";
        if (authoredFixed ? !_registeredFixedElements.Add(element)
            : style.Position != "absolute" || !_registeredAbsoluteElements.Add(element)) return;
        IElement? fixedContainingBlock = authoredFixed
            ? ResolveTransformedContainingBlock(container, parentStyle)
            : null;
        if (authoredFixed && fixedContainingBlock == null) {
            if (_options.FlowPlacement != null) {
                ReportOmittedFromFlowPlacement(element, HtmlRenderDiagnosticCodes.PositioningModeUnsupported, "Fixed-position content");
                return;
            }
            _fixedPositionedElements.Add(new PositionedElementRequest(
                element,
                container,
                root,
                style.Clone(),
                parentStyle.Clone(),
                depth,
                ResolvePositionedZIndex(element, style),
                GetPositionedSourceOrder(element),
                staticAnchor,
                artifactBoundaries,
                flattenedSemanticBoundaries,
                isViewportFixed: true));
            return;
        }

        IElement containingBlock = fixedContainingBlock ?? ResolveAbsoluteContainingBlock(element, container, parentStyle);
        RecordPositionedBoxAncestors(container, containingBlock);
        var request = new PositionedElementRequest(
            element,
            container,
            containingBlock,
            style.Clone(),
            parentStyle.Clone(),
            depth,
            ResolvePositionedZIndex(element, style),
            GetPositionedSourceOrder(element),
            staticAnchor,
            artifactBoundaries,
            flattenedSemanticBoundaries);
        if (IsRootLayoutContainer(containingBlock)
            && !authoredFixed && !_registeredAbsoluteElements.Contains(containingBlock)
            && (!_layoutStyles.TryGetValue(containingBlock, out HtmlRenderBoxStyle? rootStyle)
                || rootStyle.Position == "static" && !EstablishesTransformedContainingBlock(rootStyle))) {
            _rootPositionedElements.Add(request);
            return;
        }

        if (!_localPositionedElements.TryGetValue(containingBlock, out List<PositionedElementRequest>? requests)) {
            requests = new List<PositionedElementRequest>();
            _localPositionedElements[containingBlock] = requests;
        }
        requests.Add(request);
    }

    private IReadOnlyList<PositionedArtifactBoundary> ResolvePositionedArtifactBoundaries(IElement? directParent, HtmlRenderBoxStyle directParentStyle) {
        var boundaries = new List<PositionedArtifactBoundary>();
        if (directParent == null) return boundaries;
        double referenceWidth = Math.Max(1D, ActiveSurfaceWidth - ActiveMargins.Left - ActiveMargins.Right);
        for (IElement? ancestor = directParent; ancestor != null; ancestor = ancestor.ParentElement) {
            HtmlRenderBoxStyle ancestorStyle = ReferenceEquals(ancestor, directParent)
                ? directParentStyle
                : _styleResolver.Resolve(ancestor, referenceWidth);
            if (ancestorStyle.SemanticArtifact) boundaries.Add(CreatePositionedArtifactBoundary(ancestor));
        }
        return boundaries;
    }

    private PositionedArtifactBoundary CreatePositionedArtifactBoundary(IElement element) {
        int nodeId = GetSemanticNodeId(element);
        return new PositionedArtifactBoundary(
            element,
            HtmlRenderStyleResolver.DescribeSource(element),
            "html-positioned-artifact:" + nodeId.ToString(System.Globalization.CultureInfo.InvariantCulture));
    }

    private IReadOnlyList<FlattenedSemanticBoundary> ResolvePositionedFlattenedSemanticBoundaries(IElement? directParent) {
        var boundaries = new List<FlattenedSemanticBoundary>();
        for (IElement? ancestor = directParent; ancestor != null; ancestor = ancestor.ParentElement) {
            if (_flattenedSemanticBoundaries.TryGetValue(ancestor, out FlattenedSemanticBoundary? boundary)
                && !boundary.Style.SemanticArtifact) {
                boundaries.Add(boundary);
            }
        }
        return boundaries;
    }

    private IElement ResolveAbsoluteContainingBlock(IElement element, IElement directParent, HtmlRenderBoxStyle directParentStyle) {
        IElement root = _document.Body ?? _document.DocumentElement ?? directParent;
        if (_document.DocumentElement is IElement html && _registeredAbsoluteElements.Contains(html)) root = html;
        if (ReferenceEquals(directParent, root)) return root;
        if (_registeredAbsoluteElements.Contains(directParent) || _registeredFixedElements.Contains(directParent)) return directParent;
        if (EstablishesSupportedAbsoluteContainingBlock(directParentStyle)) return directParent;

        double referenceWidth = Math.Max(1D, ActiveSurfaceWidth - ActiveMargins.Left - ActiveMargins.Right);
        bool flattenedFlexOrGridChild = directParentStyle.Display == "contents";
        for (IElement? ancestor = ResolveColumnContainingParent(directParent); ancestor != null;
            ancestor = ResolveColumnContainingParent(ancestor)) {
            if (ReferenceEquals(ancestor, root)) return root;
            HtmlRenderBoxStyle ancestorStyle = _styleResolver.Resolve(ancestor, referenceWidth);
            if (ancestorStyle.Position != "static" || EstablishesTransformedContainingBlock(ancestorStyle)) return ancestor;
            if (flattenedFlexOrGridChild && (ancestorStyle.Display == "flex" || ancestorStyle.Display == "grid" || ancestorStyle.Display == "inline-flex" || ancestorStyle.Display == "inline-grid")) {
                return ancestor;
            }
            flattenedFlexOrGridChild = flattenedFlexOrGridChild && ancestorStyle.Display == "contents";
        }

        return root;
    }

    private static bool EstablishesSupportedAbsoluteContainingBlock(HtmlRenderBoxStyle style) {
        if (style.Display == "flex" || style.Display == "grid" || style.Display == "inline-flex" || style.Display == "inline-grid") return true;
        return style.Position != "static" || EstablishesTransformedContainingBlock(style);
    }

    private void AppendLocalPositionedVisuals(
        IElement container,
        double containingWidth,
        double containingHeight,
        double originX,
        double originY,
        PositionedPaintBand band,
        ICollection<HtmlRenderVisual> visuals,
        ICollection<HtmlCssRunningStringAssignment> runningStringAssignments) {
        if (!_localPositionedElements.TryGetValue(container, out List<PositionedElementRequest>? requests)) return;
        PrepareLocalPositionedRequests(requests, containingWidth, containingHeight);
        foreach (PositionedElementRequest request in OrderPositionedRequests(requests, band)) {
            AppendLocalPositionedRequest(request, containingWidth, containingHeight, originX, originY, visuals, runningStringAssignments);
        }
    }

    private void AppendBlockPositionedVisuals(
        IElement container,
        double containingWidth,
        double containingHeight,
        double originX,
        double originY,
        PositionedPaintBand band,
        HtmlRenderBoxStyle parentStyle,
        IReadOnlyList<FlowPaintLayer>? flowLayers,
        double flowOriginX,
        double flowOriginY,
        ICollection<HtmlRenderVisual> visuals,
        ICollection<HtmlCssRunningStringAssignment> runningStringAssignments) {
        StartBelowLegend(parentStyle, ref containingHeight, ref originY);
        var layers = new List<(int ZIndex, int SourceOrder, PositionedElementRequest? Request, HtmlPseudoElementKind? Pseudo, FlowPaintLayer? Flow)>();
        if (_localPositionedElements.TryGetValue(container, out List<PositionedElementRequest>? requests)) {
            PrepareLocalPositionedRequests(requests, containingWidth, containingHeight);
            layers.AddRange(requests.Select(request => (request.ZIndex, request.SourceOrder, (PositionedElementRequest?)request, (HtmlPseudoElementKind?)null, (FlowPaintLayer?)null)));
        }
        if (flowLayers != null) {
            layers.AddRange(flowLayers
                .Where(layer => layer.Block.StackingZIndex.HasValue)
                .Select(layer => (layer.Block.StackingZIndex!.Value, layer.Block.StackingSourceOrder,
                    (PositionedElementRequest?)null, (HtmlPseudoElementKind?)null, (FlowPaintLayer?)layer)));
        }
        foreach (HtmlPseudoElementKind kind in new[] { HtmlPseudoElementKind.Before, HtmlPseudoElementKind.After }) {
            if (TryGetLocallyPositionedGeneratedContentZIndex(container, kind, containingWidth, parentStyle, out int zIndex)) {
                layers.Add((zIndex, kind == HtmlPseudoElementKind.Before ? int.MinValue : int.MaxValue, null, kind, null));
            }
        }
        foreach (var layer in layers
            .Where(item => band == PositionedPaintBand.Negative ? item.ZIndex < 0 : item.ZIndex >= 0)
            .OrderBy(item => item.ZIndex)
            .ThenBy(item => item.SourceOrder)) {
            if (layer.Request != null) {
                AppendLocalPositionedRequest(layer.Request, containingWidth, containingHeight, originX, originY, visuals, runningStringAssignments);
            } else if (layer.Pseudo.HasValue) {
                AppendLocallyPositionedGeneratedContent(container, layer.Pseudo.Value, containingWidth, containingHeight, originX, originY, parentStyle, visuals);
            } else if (layer.Flow != null) {
                foreach (HtmlRenderVisual visual in layer.Flow.Block.Visuals) {
                    visuals.Add(visual.Translate(flowOriginX + layer.Flow.X, flowOriginY + layer.Flow.Y, visuals.Count));
                }
            }
        }
    }

    private void AppendLocalPositionedRequest(
        PositionedElementRequest request,
        double containingWidth,
        double containingHeight,
        double originX,
        double originY,
        ICollection<HtmlRenderVisual> visuals,
        ICollection<HtmlCssRunningStringAssignment> runningStringAssignments) {
        if (!IsColumnPositionedRequestSelected(request)) return;
        if (TryGetColumnSourceFragment(request.ContainingBlock, out _)
            && _columnSourceFlowContext != null && !_columnSourceFlowContext.PaintedRequests.Add(request)) return;
        bool hasRect = _positionedContainingRects.TryGetValue(request.Element, out PositionedContainingRect? rect);
        double requestWidth = hasRect ? rect!.Width : containingWidth;
        double requestHeight = hasRect ? rect!.Height : containingHeight;
        double requestOriginX = hasRect ? rect!.X : 0D;
        double requestOriginY = hasRect ? rect!.Y : 0D;
        double heightBefore = hasRect || _columnContentDepth == 0 || request.IsViewportFixed ? 0D : ResumedContainingHeight(request.ContainingBlock);
        requestHeight += heightBefore;
        PositionedLayer layer = request.Resolve(this, requestWidth, requestHeight);
        if (heightBefore > 0D && !KeepsStaticTop(request)) {
            // The box keeps its distance from the start of its containing block. Boxes above this page are there already.
            if (layer.Y < heightBefore - 0.0001D) return;
            originY -= heightBefore;
        } else if (heightBefore > 0D && _resumedContent is { } resumed && !ContainsElementOrSelf(request.Element, resumed.Content)
            && GetDocumentOrder(request.Element) < GetDocumentOrder(resumed.Content)) return;
        if (IsPlacedByPages(request)) {
            foreach (HtmlRenderVisual anchor in CreatePositionedAnchors(request, layer, requestWidth, requestHeight,
                originX + requestOriginX, originY + requestOriginY)) visuals.Add(anchor.Translate(0D, 0D, visuals.Count));
            return;
        }
        // A positioned body uses the root padding edge, not its content
        // origin. Propagated backgrounds leave no visual to measure later.
        if (_options.Mode == HtmlRenderMode.Continuous && ReferenceEquals(request.Element, _surfaceRootElement)
            && IsAbsoluteDocumentRoot(request.ContainingBlock) && _surfaceRootStyle != null
            && HasDeclaredCanvasBackground(_surfaceRootStyle)) {
            _nestedSurfaceRight = originX + requestOriginX + layer.X + layer.Block.Width;
            _nestedSurfaceBottom = originY + requestOriginY + layer.Y + layer.Block.Height;
        }
        // Inline reflow restarts the fragment at zero. Absolute offsets still
        // refer to the unfragmented root, including paint crossing a page edge.
        if (_absoluteRootConsumedHeight > 0D && ReferenceEquals(request.ContainingBlock, _document.DocumentElement)
            && !request.IsViewportFixed) originY -= _absoluteRootConsumedHeight;
        // Preserve the body's page range without making it part of normal flow.
        if (_options.Mode == HtmlRenderMode.Paged && ReferenceEquals(request.Element, _document.Body)
            && request.Style.Position == "absolute" && IsAbsoluteDocumentRoot(request.ContainingBlock)) {
            _positionedBodyLayer = new FlowPaintLayer(layer.Block, originX + requestOriginX + layer.X,
                originY + requestOriginY + layer.Y, request.SourceOrder);
        }
        IReadOnlyList<HtmlRenderVisual> clipEnvelopes = ResolveLocalFixedAncestorClips(request, containingWidth, containingHeight, originX, originY);
        bool followsColumnStaticPosition = _columnContentDepth > 0 && request.Style.Position == "absolute"
            && (IsAutoInset(request.Style.Top) && IsAutoInset(request.Style.Bottom)
                // The part of a box below its containing block continues in the next columns.
                || layer.Y >= 0D && layer.Y + layer.Block.Height > requestHeight + 0.0001D
                || _emptyColumnBreakThreshold.HasValue && !request.Element.HasChildNodes
                    && request.Style.ExplicitHeight.HasValue && !request.Style.AvoidBreakInside
                    && !IsAtomicPaginationOwner(request.Style) && !HasBlockSizeContainment(request.Element));
        bool dividedByColumns = _columnContentDepth > 0 && request.Style.Position == "absolute" && !request.IsViewportFixed && clipEnvelopes.Count == 0;
        _hasColumnBoxes |= dividedByColumns;
        foreach (HtmlRenderVisual visual in layer.Block.Visuals) {
            HtmlRenderVisual painted = visual.Translate(originX + requestOriginX + layer.X, originY + requestOriginY + layer.Y, visuals.Count);
            if (dividedByColumns) painted.IdentifyPaintProjection(new ColumnBoxPaint(layer.Block, visual.X, visual.Y, visual.Height));
            visuals.Add(ApplyFixedLegacyClipEnvelopes(painted, clipEnvelopes)
                .IdentifyOutOfFlowPaint(followsColumnStaticPosition));
        }
        AssignRunningStrings();

        void AssignRunningStrings() {
            foreach (HtmlCssRunningStringAssignment assignment in layer.Block.RunningStringAssignments) {
                runningStringAssignments.Add(assignment.Translate(originY + requestOriginY + layer.Y));
            }
        }
    }

    private void PrepareLocalPositionedRequests(List<PositionedElementRequest> requests, double width, double height) {
        // Resolving a positioned ancestor can discover fixed descendants belonging
        // to this same transformed containing block. Finish discovery before sorting.
        for (int index = 0; index < requests.Count; index++) {
            PositionedElementRequest request = requests[index];
            if (!IsColumnPositionedRequestSelected(request)) continue;
            bool hasRect = _positionedContainingRects.TryGetValue(request.Element, out PositionedContainingRect? rect);
            request.Resolve(this, hasRect ? rect!.Width : width, hasRect ? rect!.Height : height);
        }
    }

    private void PrepareGlobalPositionedRequests(
        bool includeRoot,
        double surfaceWidth,
        double surfaceHeight,
        double contentWidth,
        double contentHeight) {
        if (includeRoot) {
            for (int index = 0; index < _rootPositionedElements.Count; index++) {
                _rootPositionedElements[index].Resolve(this, contentWidth,
                    Math.Max(1D, contentHeight - (_options.FlowPlacement?.StartOffset ?? 0D)));
            }
        }
        for (int index = 0; index < _fixedPositionedElements.Count; index++) {
            PositionedRequestPlacement placement = CreateFixedPositionedPlacement(
                _fixedPositionedElements[index], surfaceWidth, surfaceHeight);
            placement.Request.Resolve(this, placement.Width, placement.Height);
        }
    }

    private void AppendGlobalPositionedRequests(
        ICollection<HtmlRenderVisual> visuals,
        bool includeRoot,
        double surfaceWidth,
        double surfaceHeight,
        double contentWidth,
        double contentHeight,
        PositionedPaintBand band) {
        foreach (PositionedRequestPlacement placement in CreateGlobalPositionedPlacements(
            includeRoot,
            surfaceWidth,
            surfaceHeight,
            contentWidth,
            contentHeight)
            .Where(item => band == PositionedPaintBand.Negative ? item.Request.ZIndex < 0 : item.Request.ZIndex >= 0)
            .OrderBy(item => item.Request.ZIndex)
            .ThenBy(item => item.Request.SourceOrder)) {
            AppendGlobalPositionedRequest(visuals, placement, band);
        }
    }

    private IReadOnlyList<PositionedRequestPlacement> CreateGlobalPositionedPlacements(
        bool includeRoot,
        double surfaceWidth,
        double surfaceHeight,
        double contentWidth,
        double contentHeight) {
        var placements = new List<PositionedRequestPlacement>();
        if (includeRoot) {
            double startOffset = _options.FlowPlacement?.StartOffset ?? 0D;
            placements.AddRange(_rootPositionedElements.Select(request => new PositionedRequestPlacement(
                request,
                contentWidth,
                Math.Max(1D, contentHeight - startOffset),
                ActiveMargins.Left,
                ActiveMargins.Top + startOffset)));
        }
        placements.AddRange(_fixedPositionedElements.Select(request =>
            CreateFixedPositionedPlacement(request, surfaceWidth, surfaceHeight)));
        return placements;
    }

    private PositionedRequestPlacement CreateFixedPositionedPlacement(
        PositionedElementRequest request, double surfaceWidth, double surfaceHeight) =>
        _options.Mode == HtmlRenderMode.Paged
            // Fixed boxes use the entire page area, including reserved footnote/float
            // space, rather than the reduced normal-flow body or the page margins.
            ? new PositionedRequestPlacement(request, _activePageGeometry.ContentWidth,
                _activePageGeometry.ContentHeight, ActiveMargins.Left, ActiveMargins.Top)
            : new PositionedRequestPlacement(request, surfaceWidth, surfaceHeight, 0D, 0D);

    private void CollectGlobalPositionedRunningStringAssignments(
        ICollection<HtmlCssRunningStringAssignment> target,
        bool includeRoot,
        double surfaceWidth,
        double surfaceHeight,
        double contentWidth,
        double contentHeight) {
        foreach (PositionedRequestPlacement placement in CreateGlobalPositionedPlacements(
            includeRoot,
            surfaceWidth,
            surfaceHeight,
            contentWidth,
            contentHeight)) {
            if (IsPlacedByPages(placement.Request)) continue;
            PositionedLayer layer = placement.Request.Resolve(this, placement.Width, placement.Height);
            foreach (HtmlCssRunningStringAssignment assignment in layer.Block.RunningStringAssignments) {
                target.Add(assignment.Translate(placement.OriginY + layer.Y));
            }
        }
    }

    private void AppendGlobalPositionedRequest(
        ICollection<HtmlRenderVisual> visuals,
        PositionedRequestPlacement placement,
        PositionedPaintBand band) {
        PositionedLayer layer = placement.Request.Resolve(this, placement.Width, placement.Height);
        if (IsPlacedByPages(placement.Request)) {
            int fallbackOrder = band == PositionedPaintBand.Negative ? -1000000000 : _paintOrder++;
            int order = ResolveRootStackingPaintOrder(placement.Request.SourceOrder, fallbackOrder);
            foreach (HtmlRenderVisual anchor in CreatePositionedAnchors(placement.Request, layer, placement.Width, placement.Height,
                placement.OriginX, placement.OriginY, isRoot: true)) visuals.Add(anchor.Translate(0D, 0D, order));
            return;
        }
        if (_options.Mode == HtmlRenderMode.Paged && !placement.Request.IsViewportFixed
            && IsWhollyBeforePagedArea(layer)) return;
        foreach (HtmlRenderVisual visual in layer.Block.Visuals) {
            int fallback = band == PositionedPaintBand.Negative ? -1000000000 : _paintOrder++;
            int paintOrder = ResolveRootStackingPaintOrder(placement.Request.SourceOrder, fallback);
            HtmlRenderVisual painted = visual.Translate(placement.OriginX + layer.X, placement.OriginY + layer.Y, paintOrder).IdentifyOutOfFlowPaint();
            visuals.Add(painted);
            if (placement.Request.IsViewportFixed) _fixedClipPaintRequests[painted] = placement.Request;
        }
    }

    private static bool IsWhollyBeforePagedArea(PositionedLayer layer) {
        // Root absolute boxes entirely before the initial containing block do not paint in
        // browser print. Keep partial overlaps and positive overflow into page margins.
        // The untransformed bounds cannot safely cull descendants moved into view by paint transforms.
        if (layer.X >= 0D && layer.Y >= 0D) return false;
        if (HasTransformedPositionedContent(layer.Block.Visuals)) return false;
        if (layer.X < 0D && layer.X + Math.Max(layer.Block.Width, MaximumScrollRight(layer.Block.Visuals)) <= 0D) return true;
        return layer.Y < 0D && layer.Y + Math.Max(layer.Block.Height, MaximumScrollBottom(layer.Block.Visuals)) <= 0D;
    }

    private static bool HasTransformedPositionedContent(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderEffectGroup translatedEffect && translatedEffect.Transform != OfficeTransform.Identity) return true;
            IEnumerable<HtmlRenderVisual>? children = visual switch {
                HtmlRenderEffectGroup effectGroup => effectGroup.Visuals,
                HtmlRenderClipGroup clip => clip.Visuals,
                HtmlRenderPathClipGroup pathClip => pathClip.Visuals,
                HtmlRenderSemanticGroup semantic => semantic.Visuals,
                HtmlRenderLogicalTextGroup logical => logical.Visuals,
                HtmlRenderLayoutRegion region => region.Visuals,
                HtmlRenderFormField form => form.Visuals,
                _ => null
            };
            if (children != null && HasTransformedPositionedContent(children)) return true;
        }
        return false;
    }

    private static IEnumerable<PositionedElementRequest> OrderPositionedRequests(IEnumerable<PositionedElementRequest> requests, PositionedPaintBand band) =>
        requests
            .Where(request => band == PositionedPaintBand.Negative ? request.ZIndex < 0 : request.ZIndex >= 0)
            .OrderBy(request => request.ZIndex)
            .ThenBy(request => request.SourceOrder);

    private PositionedLayer LayoutPositionedElement(PositionedElementRequest request, double containingWidth, double containingHeight,
        IElement? continuationTarget = null, int continuationCharacters = 0, PagedFloatBoundary? pageBoundary = null,
        HtmlRenderBoxStyle? usedStyle = null) {
        bool isPlacedByPages = IsPlacedByPages(request);
        using var pageBoundaries = new DescendantPageBoundaryScope(this,
            retainsPageBoundaries: isPlacedByPages || ReferenceEquals(request.Element, _document.DocumentElement),
            isUndivided: request.IsViewportFixed);
        bool ignoresPageBreaks = _suppressedPageBoundaryDepth > 0;
        HtmlRenderBoxStyle parentStyle = request.ParentStyle;
        HtmlRenderBoxStyle style = request.Style.Clone();
        if (request.IsViewportFixed) {
            parentStyle = ResolveFixedPositionedParentStyle(request);
            style = _styleResolver.Resolve(request.Element, containingWidth, parentStyle);
        }
        string source = HtmlRenderStyleResolver.DescribeSource(request.Element);
        double? left = ResolveOutOfFlowInset(style.Left, containingWidth, style, source, "left");
        double? right = ResolveOutOfFlowInset(style.Right, containingWidth, style, source, "right");
        double? top = ResolveOutOfFlowInset(style.Top, containingHeight, style, source, "top");
        double? bottom = ResolveOutOfFlowInset(style.Bottom, containingHeight, style, source, "bottom");
        _styleResolver.ApplyPositionedPercentages(request.Element, style, containingWidth, containingHeight,
            (left ?? 0D) + (right ?? 0D), (top ?? 0D) + (bottom ?? 0D));
        style = ResolveIntrinsicWidths(request.Element, _styleResolver.ResolveIntrinsicWidthPercentages(request.Element, style, containingWidth),
            containingWidth - (left ?? 0D) - (right ?? 0D), request.Depth);
        double outerWidth = ResolvePositionedOuterWidth(request.Element, style, containingWidth, left, right, request.Depth);
        if (!style.ExplicitWidth.HasValue) SetPositionedExplicitWidth(style, outerWidth);
        if (!HasAuthoredHeight(style) && top.HasValue && bottom.HasValue
            && !IsReplacedImageElement(request.Element)) {
            SetPositionedExplicitHeight(style, containingHeight - top.Value - bottom.Value);
        }
        // A positioned box lays out its own flow, which keeps the margins of its content inside.
        if (style.Display == "block") style.Display = "flow-root";
        style.Position = "static";
        style.IsPositionedLayer = true;
        style.IsStackingLayer = request.IsViewportFixed || !style.ZIndex.Equals("auto", StringComparison.OrdinalIgnoreCase);
        style.ZIndex = "auto";
        // The box has a fixed start, so a page end inside it cannot be avoided.
        if (isPlacedByPages) style.AvoidBreakInside = false;
        if (usedStyle != null) style = usedStyle.Clone();
        HtmlRenderFlowBlock block = LayoutElementWithoutEditableRegionMarker(
            request.Element, Math.Max(1D, outerWidth), style, parentStyle, request.Depth, continuationTarget, continuationCharacters, pageBoundary);
        if (!request.IsViewportFixed && CapturePrintLayoutBoxes) {
            // Locally positioned boxes retain their scrollable print geometry even when
            // an ancestor clips their paint. Paint effects may wrap the border
            // box, so search those groups without marking descendant boxes.
            MarkAbsolutePrintOverflow(block.Visuals, source);
        }
        double translatedX = 0D;
        double translatedY = 0D;
        bool localPagedBox = _options.Mode == HtmlRenderMode.Paged && !request.IsViewportFixed
            && !ReferenceEquals(request.ContainingBlock, _document.Body ?? _document.DocumentElement);
        if (localPagedBox) TryTakePositionedTranslation(ref block, style, Math.Max(1D, outerWidth), out translatedX, out translatedY);
        block = WrapEditableLayoutRegion(block, request.Element, request.Style, HtmlRenderLayoutRegionKind.Positioned);
        int artifactIndex = 0;
        foreach (FlattenedSemanticBoundary boundary in request.FlattenedSemanticBoundaries) {
            while (artifactIndex < request.ArtifactBoundaries.Count
                && ContainsElementOrSelf(boundary.Element, request.ArtifactBoundaries[artifactIndex].Element)) {
                block = ApplyPositionedArtifactBoundary(block, request.ArtifactBoundaries[artifactIndex]);
                artifactIndex++;
            }
            block = ApplyFlattenedSemanticBoundary(block, boundary, firstFragment: true);
        }
        while (artifactIndex < request.ArtifactBoundaries.Count) {
            block = ApplyPositionedArtifactBoundary(block, request.ArtifactBoundaries[artifactIndex]);
            artifactIndex++;
        }
        PositionedPoint staticPosition = ResolvePositionedStaticPoint(
            request,
            block,
            containingWidth,
            containingHeight,
            left.HasValue || right.HasValue,
            top.HasValue || bottom.HasValue);
        double x = left ?? (right.HasValue ? containingWidth - right.Value - block.Width : staticPosition.X);
        double y = top ?? (bottom.HasValue ? containingHeight - bottom.Value - block.Height : staticPosition.Y);
        x += ResolvePositionedAutoMarginOffset(left, right, containingWidth, outerWidth, style.MarginLeftAuto, style.MarginRightAuto);
        y += ResolvePositionedAutoMarginOffset(top, bottom, containingHeight, block.Height, style.MarginTopAuto, style.MarginBottomAuto);
        return new PositionedLayer(block, x + translatedX, y + translatedY, style, ignoresPageBreaks);
    }

    private static bool MarkAbsolutePrintOverflow(IReadOnlyList<HtmlRenderVisual> visuals, string source) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (visual is HtmlRenderLayoutBox box && box.Source == source) {
                box.MarkAbsolutePrintOverflow();
                return true;
            }
            var packed = visual as HtmlRenderSemanticGroup;
            if (packed?.HoldsPackedVisuals == true) packed.HoldVisuals(true);
            else packed = null;
            IReadOnlyList<HtmlRenderVisual>? children = GetGroupChildren(visual);
            if (children != null && MarkAbsolutePrintOverflow(children, source)) {
                packed?.KeepVisuals();
                return true;
            }
            packed?.HoldVisuals(false);
        }
        return false;
    }

    private static HtmlRenderFlowBlock ApplyPositionedArtifactBoundary(
        HtmlRenderFlowBlock block,
        PositionedArtifactBoundary boundary) =>
        block.WithVisuals(new[] {
            new HtmlRenderSemanticGroup(
                HtmlRenderSemanticGroupRole.Artifact,
                0D,
                0D,
                Math.Max(0.01D, block.Width),
                Math.Max(0.01D, block.Height),
                block.Visuals,
                0,
                boundary.Source,
                structureElementKey: boundary.StructureElementKey)
        });

    private HtmlRenderBoxStyle ResolveFixedPositionedParentStyle(PositionedElementRequest request) {
        var ancestors = new Stack<IElement>();
        for (IElement? ancestor = request.DirectParent; ancestor != null; ancestor = ancestor.ParentElement) {
            ancestors.Push(ancestor);
        }

        HtmlRenderBoxStyle? parentStyle = null;
        double containingWidth = _options.Mode == HtmlRenderMode.Paged
            ? _activePageGeometry.ContentWidth
            : Math.Max(1D, _options.ViewportWidth - _options.Margins.Left - _options.Margins.Right);
        while (ancestors.Count > 0) {
            parentStyle = _styleResolver.Resolve(ancestors.Pop(), containingWidth, parentStyle);
        }
        return parentStyle ?? request.ParentStyle;
    }

    private double ResolvePositionedOuterWidth(IElement element, HtmlRenderBoxStyle style, double containingWidth, double? left, double? right, int depth) =>
        Math.Max(1D, ResolveShrinkToFitOuterWidth(element, style, containingWidth, left, right, depth));

    /// <summary>Resolves the margin-box width, which negative margins can bring to zero or below.</summary>
    private double ResolveShrinkToFitOuterWidth(IElement element, HtmlRenderBoxStyle style, double containingWidth, double? left, double? right, int depth) {
        // Replaced elements resolve auto dimensions from their intrinsic size/ratio;
        // opposing insets position the box rather than stretching its content.
        if (IsReplacedImageElement(element)) return ResolveFloatingImageOuterWidth(element, style);
        if (style.ExplicitWidth.HasValue) {
            double boxWidth = style.ExplicitWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets);
            if (style.MaxWidth.HasValue) boxWidth = Math.Min(boxWidth, style.MaxWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
            if (style.MinWidth.HasValue) boxWidth = Math.Max(boxWidth, style.MinWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
            return style.MarginLeft + boxWidth + style.MarginRight;
        }
        if (left.HasValue && right.HasValue) {
            double stretched = containingWidth - left.Value - right.Value;
            double margins = style.MarginLeft + style.MarginRight;
            return Math.Max(1D, style.MinWidth.HasValue || style.MaxWidth.HasValue ? ResolveBoxWidth(Math.Max(1D, stretched - margins), style) + margins : stretched);
        }
        string tag = element.TagName.ToLowerInvariant();
        if (tag == "table") return containingWidth;
        // Form controls have no in-flow text to shrink to; their used width is the control's own
        // default size, exactly as in normal flow (a positioned checkbox stays a checkbox).
        if (IsFormControlElement(tag) && !UsesButtonChildLayout(element)) {
            HtmlRenderBoxStyle controlStyle = CreateFormControlStyle(element, style);
            double controlAvailable = Math.Max(1D, containingWidth - controlStyle.MarginLeft - controlStyle.MarginRight);
            double controlContent = ResolveDefaultFormControlContentWidth(element, controlStyle, controlAvailable);
            double controlBox = ResolveFormControlBoxWidth(controlStyle, controlContent, controlAvailable);
            return controlStyle.MarginLeft + controlBox + controlStyle.MarginRight;
        }
        // Shrink-to-fit uses the same styled in-flow content as flex/grid sizing.
        // TextContent omits generated content and replaced descendants and loses child font styles.
        IReadOnlyList<IntrinsicTextRun> content = ResolveInFlowIntrinsicTextRuns(
            new FlexItem(element, style, 0), containingWidth, depth + 1, includeDescendantInsets: true);
        double preferredContentWidth = content.Count == 0 ? 1D : MeasureMaxContentRuns(content);
        double minimumContentWidth = content.Count == 0 ? 1D : MeasureMinContentRuns(content);
        double availableContentWidth = Math.Max(1D, containingWidth - style.HorizontalInsets - style.MarginLeft - style.MarginRight);
        double contentWidth = Math.Min(preferredContentWidth, Math.Max(minimumContentWidth, availableContentWidth));
        double resolvedBoxWidth = contentWidth + style.HorizontalInsets;
        if (style.MaxWidth.HasValue) resolvedBoxWidth = Math.Min(resolvedBoxWidth, style.MaxWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        if (style.MinWidth.HasValue) resolvedBoxWidth = Math.Max(resolvedBoxWidth, style.MinWidth.Value + (style.BorderBox ? 0D : style.HorizontalInsets));
        return resolvedBoxWidth + style.MarginLeft + style.MarginRight;
    }

    private static void SetPositionedExplicitWidth(HtmlRenderBoxStyle style, double targetOuterWidth) {
        double targetBoxWidth = Math.Max(0.01D, targetOuterWidth - style.MarginLeft - style.MarginRight);
        style.ExplicitWidth = style.BorderBox ? targetBoxWidth : Math.Max(0.01D, targetBoxWidth - style.HorizontalInsets);
    }

    private static void SetPositionedExplicitHeight(HtmlRenderBoxStyle style, double targetOuterHeight) {
        double targetBoxHeight = Math.Max(0.01D, targetOuterHeight - style.MarginTop - style.MarginBottom);
        style.ExplicitHeight = style.BorderBox ? targetBoxHeight : Math.Max(0.01D, targetBoxHeight - style.VerticalInsets);
    }

    /// <summary>Automatic margins between two insets share the space that a sized box leaves; overflow keeps its start edge.</summary>
    private static double ResolvePositionedAutoMarginOffset(
        double? start, double? end, double containingSize, double outerSize, bool startAuto, bool endAuto) {
        if (!start.HasValue || !end.HasValue || !startAuto) return 0D;
        double free = Math.Max(0D, containingSize - start.Value - end.Value - outerSize);
        return endAuto ? free / 2D : free;
    }

    private double? ResolveOutOfFlowInset(string value, double reference, HtmlRenderBoxStyle style, string source, string property) {
        if (string.IsNullOrWhiteSpace(value) || string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase)) return null;
        if (TryResolveLength(value, reference, style, out double resolved)) return resolved;
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.PositionInsetUnsupported, "A positioned inset could not be resolved and used auto.", OfficeDiagnosticSeverity.Warning, source, property + "=" + value);
        return null;
    }

    private sealed class PositionedElementRequest {
        private PositionedLayer? _cached;
        private double _width;
        private double _height;
        private double _pageViewportWidth;
        private double _pageViewportHeight;
        internal PositionedElementRequest(
            IElement element,
            IElement directParent,
            IElement containingBlock,
            HtmlRenderBoxStyle style,
            HtmlRenderBoxStyle parentStyle,
            int depth,
            int zIndex,
            int sourceOrder,
            PositionedStaticAnchor? staticAnchor,
            IReadOnlyList<PositionedArtifactBoundary> artifactBoundaries,
            IReadOnlyList<FlattenedSemanticBoundary> flattenedSemanticBoundaries,
            bool isViewportFixed = false) {
            Element = element;
            DirectParent = directParent;
            ContainingBlock = containingBlock;
            Style = style;
            ParentStyle = parentStyle;
            Depth = depth;
            ZIndex = zIndex;
            SourceOrder = sourceOrder;
            StaticAnchor = staticAnchor;
            ArtifactBoundaries = artifactBoundaries;
            FlattenedSemanticBoundaries = flattenedSemanticBoundaries;
            IsViewportFixed = isViewportFixed;
        }
        internal IElement Element { get; }
        internal IElement DirectParent { get; }
        internal IElement ContainingBlock { get; }
        internal HtmlRenderBoxStyle Style { get; }
        internal HtmlRenderBoxStyle ParentStyle { get; }
        internal int Depth { get; }
        internal int ZIndex { get; }
        internal int SourceOrder { get; }
        internal PositionedStaticAnchor? StaticAnchor { get; }
        internal IReadOnlyList<PositionedArtifactBoundary> ArtifactBoundaries { get; }
        internal IReadOnlyList<FlattenedSemanticBoundary> FlattenedSemanticBoundaries { get; }
        // Authored position stays in Style; only viewport-fixed requests repeat per page.
        internal bool IsViewportFixed { get; }
        internal PositionedAnchor? Anchor { get; set; }
        internal PositionedLayer Resolve(HtmlRenderLayoutEngine engine, double width, double height) {
            bool pageViewportChanged = IsViewportFixed && engine._options.Mode == HtmlRenderMode.Paged
                && (Math.Abs(engine.CssViewportWidth - _pageViewportWidth) > 0.0001D
                    || Math.Abs(engine.CssViewportHeight - _pageViewportHeight) > 0.0001D);
            if (_cached == null || Math.Abs(width - _width) > 0.0001D || Math.Abs(height - _height) > 0.0001D
                || pageViewportChanged) {
                _cached = engine.LayoutPositionedElement(this, width, height);
                _width = width;
                _height = height;
                _pageViewportWidth = engine.CssViewportWidth;
                _pageViewportHeight = engine.CssViewportHeight;
            }
            return _cached;
        }
    }

    private sealed class PositionedArtifactBoundary {
        internal PositionedArtifactBoundary(IElement element, string source, string structureElementKey) {
            Element = element;
            Source = source;
            StructureElementKey = structureElementKey;
        }

        internal IElement Element { get; }
        internal string Source { get; }
        internal string StructureElementKey { get; }
    }

    private sealed class PositionedLayer {
        internal PositionedLayer(HtmlRenderFlowBlock block, double x, double y, HtmlRenderBoxStyle style, bool ignoresPageBreaks) {
            Block = block;
            X = x;
            Y = y;
            Style = style;
            IgnoresPageBreaks = ignoresPageBreaks;
        }
        internal HtmlRenderFlowBlock Block { get; }
        internal double X { get; }
        internal double Y { get; }
        internal HtmlRenderBoxStyle Style { get; }
        /// <summary>Whether a container around the box, such as a table cell, left out the page breaks inside it.</summary>
        internal bool IgnoresPageBreaks { get; }
    }

    private sealed class PositionedRequestPlacement {
        internal PositionedRequestPlacement(PositionedElementRequest request, double width, double height, double originX, double originY) {
            Request = request;
            Width = width;
            Height = height;
            OriginX = originX;
            OriginY = originY;
        }
        internal PositionedElementRequest Request { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal double OriginX { get; }
        internal double OriginY { get; }
    }

    private enum PositionedPaintBand {
        Negative,
        NonNegative
    }
}
