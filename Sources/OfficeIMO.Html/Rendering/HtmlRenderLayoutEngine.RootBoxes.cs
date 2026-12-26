using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    /// <summary>Resolves a body layout root against its document element's inherited used values.</summary>
    private HtmlRenderBoxStyle ResolveRootStyle(IElement root, double contentWidth) {
        HtmlRenderBoxStyle? parentStyle = root.ParentElement == null
            ? null
            : _styleResolver.Resolve(root.ParentElement, contentWidth);
        return _styleResolver.Resolve(root, contentWidth, parentStyle);
    }

    private void ConfigureRootSurface(IElement root, HtmlRenderBoxStyle rootStyle, double contentWidth) {
        _surfaceRootElement = root;
        _surfaceRootStyle = rootStyle;
        _viewportOverflowElement = root;
        _viewportOverflowStyle = rootStyle;
        IElement? documentRoot = _document.DocumentElement;
        if (documentRoot != null && !ReferenceEquals(documentRoot, root)) {
            HtmlRenderBoxStyle documentRootStyle = _styleResolver.Resolve(documentRoot, contentWidth);
            if (HasDeclaredCanvasBackground(documentRootStyle)) {
                _surfaceRootElement = documentRoot;
                _surfaceRootStyle = documentRootStyle;
            }
            if (HasNonVisibleOverflow(documentRootStyle)) {
                _viewportOverflowElement = documentRoot;
                _viewportOverflowStyle = documentRootStyle;
            }
        }
    }

    private double _absoluteRootPositionedHeight;
    private bool IsAbsoluteDocumentRoot(IElement owner) =>
        ReferenceEquals(owner, _document.DocumentElement) && _registeredAbsoluteElements.Contains(owner);

    private IElement PaginationRoot(IElement owner) =>
        IsAbsoluteDocumentRoot(owner) ? owner : _document.Body ?? _document.DocumentElement ?? owner;

    private double _absoluteRootConsumedHeight;
    private double _absoluteRootPaddingOrigin;
    private double _nestedSurfaceRight;
    private double _nestedSurfaceBottom;
    private FlowPaintLayer? _positionedBodyLayer;

    private HtmlRenderFlowBlock LayoutAbsoluteDocumentRoot(IElement html, HtmlRenderBoxStyle style, double width,
        IElement? continuationTarget = null, int continuationCharacters = 0, double consumedHeight = 0D,
        PagedFloatBoundary? pageBoundary = null) {
        _registeredAbsoluteElements.Add(html);
        var request = new PositionedElementRequest(html, html, html, RootBoxStyle(html, style), style,
            0, 0, 0, null, Array.Empty<PositionedArtifactBoundary>(), Array.Empty<FlattenedSemanticBoundary>());
        _nestedSurfaceRight = _nestedSurfaceBottom = 0D;
        _positionedBodyLayer = null;
        // The first fragment includes the root inset. Descendant positions
        // are relative to the root and must exclude that inset exactly once.
        _absoluteRootConsumedHeight = continuationTarget == null ? 0D : consumedHeight - _absoluteRootPaddingOrigin;
        PositionedLayer layer;
        try {
            layer = LayoutPositionedElement(request, width, _activePageGeometry.ContentHeight, continuationTarget, continuationCharacters, pageBoundary);
        } finally {
            _absoluteRootConsumedHeight = 0D;
        }
        if (continuationTarget == null) {
            _absoluteRootPaddingOrigin = layer.Y + style.MarginTop + style.BorderTopWidth;
        }
        // A propagated body has no background rectangle to measure. Its flow
        // placement is relative to the root content box in block, flex and grid
        // layout. Positioned bodies already include their padding-edge origin.
        if (_nestedSurfaceRight > 0D || _nestedSurfaceBottom > 0D) {
            double x = layer.X;
            double y = layer.Y;
            if (_surfaceRootElement is { } body && !_registeredAbsoluteElements.Contains(body)) {
                x += style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
                y += style.MarginTop + style.BorderTopWidth + style.PaddingTop;
                if (_normalFlowPlacements.TryGetValue(body, out NormalFlowPlacement? placement)
                    && ReferenceEquals(placement.Parent, html)) {
                    x += placement.X;
                    y += placement.Y;
                }
            }
            if (_nestedSurfaceRight > 0D) _nestedSurfaceRight += x;
            if (_nestedSurfaceBottom > 0D) _nestedSurfaceBottom += y;
        }
        // Shift fragment boundaries, repeated groups and breaks with the paint.
        HtmlRenderFlowBlock block = continuationTarget == null ? layer.Block.AdjustLeadingFlowSpace(-layer.Y) : layer.Block;
        return block.WithVisuals(block.Visuals.Select((visual, index) => visual.Translate(layer.X, 0D, index)),
            continuationGroups: block.ContinuationGroups.Select(group => group.Translate(layer.X, 0D)),
            trailingGroups: block.TrailingGroups.Select(group => group.Translate(layer.X, 0D)),
            width: Math.Max(width, layer.X + block.Width))
            .WithLayoutViewport(CssViewportWidth, CssViewportHeight);
    }

    private bool RequiresRootBox(IElement root, HtmlRenderBoxStyle style) =>
        style.Position != "static" || EstablishesTransformedContainingBlock(style) || style.HasGroupEffects || style.HasBorderLayout || style.HorizontalInsets != 0D || style.VerticalInsets != 0D ||
        style.MarginLeft != 0D || style.MarginRight != 0D || style.MarginTop != 0D || style.MarginBottom != 0D;

    private HtmlRenderFlowBlock LayoutRootBox(IElement root, double width, HtmlRenderBoxStyle style,
        IElement? continuationTarget = null, int continuationLogicalCharacters = 0, PagedFloatBoundary? pageBoundary = null) {
        if (style.Display == "contents") {
            IReadOnlyList<HtmlRenderFlowBlock> children = BuildChildBlocks(root, width, style, 0,
                continuationTarget, continuationLogicalCharacters, pageBoundary);
            return BuildNormalFlowSurface(children, width, root, retainsRootReflow: true);
        }
        HtmlRenderBoxStyle boxStyle = RootBoxStyle(root, style);
        HtmlRenderBoxStyle parentStyle = root.ParentElement == null ? boxStyle : _styleResolver.Resolve(root.ParentElement, width);
        HtmlRenderFlowBlock block = LayoutElement(root, width, boxStyle, parentStyle, 0,
            continuationTarget, continuationLogicalCharacters, pageBoundary);
        // A propagated canvas background no longer paints a root-box rectangle,
        // but its authored width and trailing padding still bound the scroll surface.
        double outerWidth = boxStyle.MarginLeft + boxStyle.MarginRight
            + ResolveBoxWidth(Math.Max(1D, width - boxStyle.MarginLeft - boxStyle.MarginRight), boxStyle);
        return block.WithVisuals(block.Visuals, width: Math.Max(width, outerWidth))
            .WithLayoutViewport(CssViewportWidth, CssViewportHeight);
    }

    private HtmlRenderBoxStyle RootBoxStyle(IElement root, HtmlRenderBoxStyle style) {
        var boxStyle = style.Clone();
        // The items follow each other when their arrangement would lose a break or a table header.
        if (_stacksRootItems) boxStyle.Display = "block";
        // The canvas owns a propagated background. Paint the root border and content
        // without compositing a translucent background a second time over that canvas.
        if (ReferenceEquals(_surfaceRootElement, root)) {
            boxStyle.BackgroundColor = null;
            boxStyle.BackgroundImageLayers = Array.Empty<HtmlRenderBackgroundLayer>();
            boxStyle.BackgroundImageLayerCount = 0;
            boxStyle.HasDeclaredBackgroundImage = false;
        }
        // Propagated overflow clips at the viewport, not again at the body box.
        if (ReferenceEquals(_viewportOverflowElement, root)) {
            boxStyle.OverflowX = "visible";
            boxStyle.OverflowY = "visible";
        }
        return boxStyle;
    }
}
