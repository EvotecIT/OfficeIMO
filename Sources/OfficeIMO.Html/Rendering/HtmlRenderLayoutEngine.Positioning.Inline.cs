using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // The lines that stand between the blocks of a container, and the height of the blocks above them.
    private (IElement Container, double Offset)? _inlineFlow;

    private void RecordInlineStaticMarker(
        HtmlInlineRun run,
        IElement? formattingContainer,
        double x,
        double y,
        double lineHeight,
        IDictionary<IElement, InlineContainingBounds> bounds) {
        if (run.PositionedMarkerElement == null) return;
        IElement? anchorParent = formattingContainer ?? run.OwnerElement;
        if (anchorParent != null) {
            _inlineStaticPositions[run.PositionedMarkerElement] = new InlineStaticPosition(
                anchorParent,
                x + run.PaintOffsetX,
                y + run.PaintOffsetY,
                _inlineFlow is { } flow && ReferenceEquals(flow.Container, formattingContainer) ? flow.Offset : 0D);
        }
        RecordInlineOwnerGeometry(run, formattingContainer, x, y, 0.01D, lineHeight, bounds);
    }

    private void RecordInlineOwnerGeometry(
        HtmlInlineRun run,
        IElement? formattingContainer,
        double x,
        double y,
        double width,
        double height,
        IDictionary<IElement, InlineContainingBounds> bounds,
        bool decorationFragment = true) {
        for (IElement? current = run.OwnerElement; current != null; current = current.ParentElement) {
            if ((_localPositionedElements.ContainsKey(current) || _inlineStackingElements.Contains(current))
                && _layoutStyles.TryGetValue(current, out HtmlRenderBoxStyle? style)
                && style.Display == "inline") {
                if (!bounds.TryGetValue(current, out InlineContainingBounds? currentBounds)) {
                    currentBounds = new InlineContainingBounds(this);
                    bounds[current] = currentBounds;
                }
                double contentX = x;
                double contentWidth = width;
                double paintOffsetX = run.PaintOffsetX;
                HtmlInlineEdgeScope? scope = run.InlineEdgeScopes.FirstOrDefault(edge => ReferenceEquals(edge.Owner, current));
                if (scope != null && TryGetInlineBoxPart(scope, x, out var edgeGeometry)) {
                    contentX = edgeGeometry.Left;
                    contentWidth = Math.Max(0D, edgeGeometry.Right - edgeGeometry.Left);
                    paintOffsetX = scope.PaintOffsetX;
                }
                currentBounds.Include(
                    contentX + paintOffsetX,
                    y + run.PaintOffsetY,
                    Math.Max(0.01D, contentWidth),
                    Math.Max(0.01D, height), decorationFragment, run.PaintOffsetY);
            }
            if (ReferenceEquals(current, formattingContainer)) break;
        }
    }

    private bool AtomicRunOwnsAnchorFragment(HtmlInlineRun run, HtmlRenderFlowBlock atomic) {
        IElement? owner = run.OwnerElement;
        if (owner == null || !string.Equals(owner.LocalName, "a", StringComparison.OrdinalIgnoreCase)) return false;
        int nodeId = GetSemanticNodeId(owner);
        // A laid-out anchor already owns its positioned/effected hit area. A second
        // synthetic rectangle at the unpositioned inline slot would create an orphan link.
        return EnumeratePageFloatVisuals(atomic.Visuals).OfType<HtmlRenderAnchorFragment>()
            .Any(fragment => fragment.AnchorNodeId == nodeId);
    }

    private void RecordInlineAnchorGeometry(
        HtmlInlineRun run,
        IElement? formattingContainer,
        double x,
        double y,
        double width,
        double height,
        IDictionary<IElement, InlineAnchorBounds> bounds) {
        if (run.LinkUri == null || !run.Style.PaintVisible) return;
        for (IElement? current = run.OwnerElement; current != null; current = current.ParentElement) {
            if (string.Equals(current.TagName, "a", StringComparison.OrdinalIgnoreCase)) {
                // A laid-out anchor owns its border box. Its descendant runs must
                // not create a second, content-sized PDF hit area.
                if (_layoutStyles.TryGetValue(current, out HtmlRenderBoxStyle? style)
                    && style.Display != "inline" && style.Display != "contents") return;
                if (!bounds.TryGetValue(current, out InlineAnchorBounds? entry)) {
                    entry = new InlineAnchorBounds(run.LinkUri, new InlineContainingBounds(this));
                    bounds[current] = entry;
                }
                HtmlInlineEdgeScope? scope = run.InlineEdgeScopes.FirstOrDefault(edge => ReferenceEquals(edge.Owner, current));
                double paintOffsetX = run.PaintOffsetX;
                if (scope != null && TryGetInlineBoxPart(scope, x, out var edgeGeometry)) {
                    x = edgeGeometry.Left;
                    width = Math.Max(0D, edgeGeometry.Right - edgeGeometry.Left);
                    paintOffsetX = scope.PaintOffsetX;
                }
                entry.Bounds.Include(
                    x + paintOffsetX,
                    y + run.PaintOffsetY,
                    Math.Max(0.01D, width),
                    Math.Max(0.01D, height), relativePaintOffsetY: run.PaintOffsetY);
                return;
            }
            if (ReferenceEquals(current, formattingContainer)) break;
        }
    }

    private void AppendInlineAnchorFragments(
        ICollection<HtmlRenderVisual> visuals,
        IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals,
        IReadOnlyDictionary<IElement, InlineAnchorBounds> bounds,
        IElement? formattingContainer,
        bool isInlineContinuation) {
        foreach (KeyValuePair<IElement, InlineAnchorBounds> entry in bounds) {
            IElement anchor = entry.Key;
            int nodeId = GetSemanticNodeId(anchor);
            string source = HtmlRenderStyleResolver.DescribeSource(anchor);
            if (!_layoutStyles.TryGetValue(anchor, out HtmlRenderBoxStyle? style)) continue;
            IReadOnlyList<InlineFragmentRect> fragments = OrderFragmentsFromStart(style, entry.Value.Bounds.Fragments
                .OrderBy(item => item.Y).ThenBy(item => item.X).ToArray());
            bool clone = string.Equals(style.BoxDecorationBreak, "clone", StringComparison.Ordinal);
            for (int index = 0; index < fragments.Count; index++) {
                bool includeStartEdge = clone || index == 0 && !isInlineContinuation;
                bool includeEndEdge = clone || index == fragments.Count - 1;
                HtmlRenderBoxStyle fragmentStyle = CreateInlineFragmentPaintStyle(
                    style, includeStartEdge, includeEndEdge);
                InlineFragmentRect fragment = ExpandInlineFragmentToBorderBox(
                    fragments[index], fragmentStyle, includeStartEdge, includeEndEdge);
                AddInlineOwnedVisual(
                    visuals,
                    ownedVisuals,
                    new HtmlRenderAnchorFragment(nodeId, entry.Value.LinkUri,
                        ResolveAnchorLinkContents(anchor),
                        fragment.X, fragment.Y - fragment.RelativePaintOffsetY, fragment.Width, fragment.Height,
                        visuals.Count, source).TranslateRelativePaint(0D, fragment.RelativePaintOffsetY, visuals.Count),
                    anchor,
                    formattingContainer);
            }
        }
    }

    private sealed class InlineAnchorBounds {
        internal InlineAnchorBounds(string linkUri, InlineContainingBounds bounds) {
            LinkUri = linkUri;
            Bounds = bounds;
        }
        internal string LinkUri { get; }
        internal InlineContainingBounds Bounds { get; }
    }

    private void EnsureInlineStackingOwner(
        IElement? ownerElement,
        IElement? formattingContainer,
        IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals) {
        IElement? stackingElement = FindNearestInlineStackingElement(ownerElement, formattingContainer);
        if (stackingElement != null && !ownedVisuals.ContainsKey(stackingElement)) {
            ownedVisuals[stackingElement] = new List<HtmlRenderVisual>();
        }
    }

    private void AddInlineOwnedVisual(
        ICollection<HtmlRenderVisual> rootVisuals,
        IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals,
        HtmlRenderVisual visual,
        IElement? ownerElement,
        IElement? formattingContainer) =>
        (ResolveInlineStackingVisuals(ownedVisuals, ownerElement, formattingContainer) ?? rootVisuals).Add(visual);

    /// <summary>Returns the visuals of the stacking element that owns the content, or null when the root does.</summary>
    private List<HtmlRenderVisual>? ResolveInlineStackingVisuals(
        IDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals,
        IElement? ownerElement,
        IElement? formattingContainer) {
        IElement? stackingElement = FindNearestInlineStackingElement(ownerElement, formattingContainer);
        if (stackingElement == null) return null;
        if (!ownedVisuals.TryGetValue(stackingElement, out List<HtmlRenderVisual>? visuals)) {
            visuals = new List<HtmlRenderVisual>();
            ownedVisuals[stackingElement] = visuals;
        }
        return visuals;
    }

    private IElement? FindNearestInlineStackingElement(IElement? element, IElement? formattingContainer) {
        for (IElement? current = element; current != null; current = current.ParentElement) {
            if (_inlineStackingElements.Contains(current)) return current;
            if (ReferenceEquals(current, formattingContainer)) break;
        }
        return null;
    }

    private IReadOnlyList<HtmlRenderVisual> ComposeInlinePositionedVisuals(
        IReadOnlyList<HtmlRenderVisual> content,
        IReadOnlyDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals,
        IReadOnlyDictionary<IElement, InlineContainingBounds> bounds,
        IElement? formattingContainer,
        bool isInlineContinuation,
        IReadOnlyList<InlinePaintCapture>? paintChunks = null) {
        if (formattingContainer == null || paintChunks == null && ownedVisuals.Count == 0 && bounds.Count == 0) return content;
        var nodes = new Dictionary<IElement, InlineStackingNode>();
        foreach (IElement element in ownedVisuals.Keys) CreateInlineStackingNode(element, formattingContainer, ownedVisuals, nodes);

        var positionedPlacements = new List<InlinePositionedPlacement>();
        foreach (KeyValuePair<IElement, InlineContainingBounds> entry in bounds) {
            InlineContainingRect rect = entry.Value.ToRect(formattingContainer, isInlineContinuation);
            _inlineContainingRects[entry.Key] = rect;
            if (nodes.TryGetValue(entry.Key, out InlineStackingNode? node)) node.Bounds = rect;
            if (!_localPositionedElements.TryGetValue(entry.Key, out List<PositionedElementRequest>? requests)) continue;
            foreach (PositionedElementRequest request in requests.Where(item => ReferenceEquals(item.ContainingBlock, entry.Key))) {
                positionedPlacements.Add(new InlinePositionedPlacement(request, rect));
            }
        }

        var rootLayers = new List<InlinePaintLayer>();
        foreach (InlineStackingNode node in nodes.Values) {
            var layer = new InlinePaintLayer(node.ZIndex, node.SourceOrder, node);
            if (node.Parent != null) node.Parent.Children.Add(layer);
            else rootLayers.Add(layer);
        }
        foreach (InlinePositionedPlacement placement in positionedPlacements) {
            PositionedLayer positioned = placement.Request.Resolve(this, placement.Rect.Width, placement.Rect.Height);
            List<HtmlRenderVisual> positionedVisuals = IsPlacedByPages(placement.Request)
                ? CreatePositionedAnchors(placement.Request, positioned, placement.Rect.Width, placement.Rect.Height, placement.Rect.X, placement.Rect.Y).ToList()
                : positioned.Block.Visuals.Select((visual, index) => visual.Translate(placement.Rect.X + positioned.X, placement.Rect.Y + positioned.Y, index).IdentifyOutOfFlowPaint()).ToList();
            var layer = new InlinePaintLayer(placement.Request.ZIndex, placement.Request.SourceOrder, positionedVisuals);
            IElement? ownerElement = FindNearestInlineStackingElement(placement.Request.ContainingBlock, formattingContainer);
            if (ownerElement != null) {
                InlineStackingNode owner = CreateInlineStackingNode(ownerElement, formattingContainer, ownedVisuals, nodes);
                owner.Children.Add(layer);
            } else {
                rootLayers.Add(layer);
            }
        }
        if (paintChunks != null) {
            CheckCancellation();
            // Every owner participates in chunk composition, including owners
            // without bounds. Reserve that cross product before allocating any
            // per-owner bounds arrays rather than relying on final projection.
            ChargeLayoutOperations((long)nodes.Count * paintChunks.Count, "inline paint chunk bounds");
            foreach (InlineStackingNode node in nodes.Values) node.SetPaintChunks(paintChunks);
        }
        if (rootLayers.Count == 0) return content;
        return ComposeInlineLayers(content, rootLayers);
    }

    private InlineStackingNode CreateInlineStackingNode(
        IElement element,
        IElement formattingContainer,
        IReadOnlyDictionary<IElement, List<HtmlRenderVisual>> ownedVisuals,
        IDictionary<IElement, InlineStackingNode> nodes) {
        if (nodes.TryGetValue(element, out InlineStackingNode? existing)) return existing;
        HtmlRenderBoxStyle style = _layoutStyles[element];
        var node = new InlineStackingNode(
            this,
            element,
            style,
            ResolvePositionedZIndex(element, style),
            GetPositionedSourceOrder(element),
            ownedVisuals.TryGetValue(element, out List<HtmlRenderVisual>? regular) ? regular : new List<HtmlRenderVisual>());
        nodes[element] = node;
        IElement? parentElement = FindNearestInlineStackingElement(element.ParentElement, formattingContainer);
        if (parentElement != null) node.Parent = CreateInlineStackingNode(parentElement, formattingContainer, ownedVisuals, nodes);
        return node;
    }

    private static IReadOnlyList<HtmlRenderVisual> ComposeInlineLayers(
        IReadOnlyList<HtmlRenderVisual> content,
        IEnumerable<InlinePaintLayer> layers) {
        List<InlinePaintLayer> materialized = layers.ToList();
        var combined = new List<HtmlRenderVisual>();
        foreach (InlinePaintLayer layer in materialized.Where(item => item.ZIndex < 0).OrderBy(item => item.ZIndex).ThenBy(item => item.SourceOrder)) {
            combined.AddRange(layer.ResolveVisuals());
        }
        combined.AddRange(content);
        foreach (InlinePaintLayer layer in materialized.Where(item => item.ZIndex >= 0).OrderBy(item => item.ZIndex).ThenBy(item => item.SourceOrder)) {
            combined.AddRange(layer.ResolveVisuals());
        }
        return combined;
    }

    private sealed class InlineContainingBounds {
        private readonly HtmlRenderLayoutEngine _owner;
        private double _left = double.PositiveInfinity;
        private double _top = double.PositiveInfinity;
        private double _right = double.NegativeInfinity;
        private double _bottom = double.NegativeInfinity;
        private readonly List<InlineFragmentRect> _fragments = new List<InlineFragmentRect>();
        private readonly Dictionary<long, List<int>> _fragmentsByLine = new Dictionary<long, List<int>>();
        private InlineContainingBounds? _fontDecorationBounds;
        private bool _retainDecorationFallback;
        // Vertical lines start at the same height, so looking for touching fragments would compare every line with all others.
        private bool _hasTurnedFragments;

        internal InlineContainingBounds(HtmlRenderLayoutEngine owner) => _owner = owner;

        internal IReadOnlyList<InlineFragmentRect> Fragments => _fragments;

        // Font decoration has its own fragments. The descendant extent above is
        // still the reference box for positioning and paint effects, and anchors
        // retain their independently collected fragments.
        internal void IncludeFontDecoration(double x, double y, double width, double height) {
            if (_retainDecorationFallback) return;
            _fontDecorationBounds ??= new InlineContainingBounds(_owner);
            _fontDecorationBounds.Include(x, y, width, height);
        }

        internal void RetainDecorationFallback() {
            _retainDecorationFallback = true;
            _fontDecorationBounds = null;
        }

        internal void Include(double x, double y, double width, double height, bool decorationFragment = true, double relativePaintOffsetY = 0D) {
            _left = Math.Min(_left, x);
            _top = Math.Min(_top, y);
            _right = Math.Max(_right, x + width);
            _bottom = Math.Max(_bottom, y + height);
            if (decorationFragment) IncludeFragment(x, y, width, height, relativePaintOffsetY);
        }

        /// <summary>The bounds after their horizontal lines were turned into vertical ones, with one fragment per line as before.</summary>
        internal InlineContainingBounds Turn(string writingMode, HtmlInlineLayout lines, double lineLength) {
            _owner.CheckCancellation();
            _owner.ChargeLayoutOperations(_fragments.Count, "vertical inline paint fragments");
            var turned = new InlineContainingBounds(_owner) { _retainDecorationFallback = _retainDecorationFallback, _hasTurnedFragments = true };
            foreach (InlineFragmentRect fragment in _fragments) {
                double x = StartsVerticalBlocksAtRight(writingMode) ? lines.Height - fragment.Bottom
                    : writingMode == "vertical-lr" ? ResolveVerticalLineShift(fragment.Y, fragment.Height, lines.LineBreakOffsets) - fragment.Bottom
                    : fragment.Y;
                double y = writingMode == "sideways-lr" ? lineLength - fragment.Right : fragment.X;
                turned.Include(x, y, fragment.Height, fragment.Width, decorationFragment: false);
                turned._fragments.Add(new InlineFragmentRect(x, y, fragment.Height, fragment.Width));
            }
            turned._fontDecorationBounds = _fontDecorationBounds?.Turn(writingMode, lines, lineLength);
            return turned;
        }

        internal void Merge(InlineContainingBounds other, double offsetX, double offsetY) {
            _owner.CheckCancellation();
            _owner.ChargeLayoutOperations(other._fragments.Count, "inline paint capture fragments");
            if (!double.IsPositiveInfinity(other._left)) {
                Include(other._left + offsetX, other._top + offsetY, other._right - other._left,
                    other._bottom - other._top, decorationFragment: false);
            }
            _hasTurnedFragments |= other._hasTurnedFragments;
            foreach (InlineFragmentRect fragment in other._fragments) {
                _owner.CheckCancellation();
                if (_hasTurnedFragments) _fragments.Add(new InlineFragmentRect(fragment.X + offsetX, fragment.Y + offsetY, fragment.Width, fragment.Height));
                else IncludeFragment(fragment.X + offsetX, fragment.Y + offsetY, fragment.Width, fragment.Height, fragment.RelativePaintOffsetY);
            }
            if (other._retainDecorationFallback) RetainDecorationFallback();
            else if (!_retainDecorationFallback && other._fontDecorationBounds != null) {
                _fontDecorationBounds ??= new InlineContainingBounds(_owner);
                _fontDecorationBounds.Merge(other._fontDecorationBounds, offsetX, offsetY);
            }
        }

        private void IncludeFragment(double x, double y, double width, double height, double relativePaintOffsetY) {
            _owner.CheckCancellation();
            const double tolerance = 0.01D;
            long line = (long)Math.Floor(y / tolerance);
            for (int offset = -1; offset <= 1; offset++) {
                long candidate = line + offset;
                if (!_fragmentsByLine.TryGetValue(candidate, out List<int>? indexes)) continue;
                for (int item = indexes.Count - 1; item >= 0; item--) {
                    _owner.CheckCancellation();
                    _owner.ChargeLayoutOperation("positioned inline fragment lookup");
                    int index = indexes[item];
                    InlineFragmentRect fragment = _fragments[index];
                    if (Math.Abs(fragment.Y - y) > tolerance || Math.Abs(fragment.Height - height) > tolerance
                        || Math.Abs(fragment.RelativePaintOffsetY - relativePaintOffsetY) > tolerance) continue;
                    double right = x + width;
                    if (right < fragment.X - tolerance || x > fragment.Right + tolerance) continue;
                    var merged = new InlineFragmentRect(
                        Math.Min(fragment.X, x),
                        Math.Min(fragment.Y, y),
                        Math.Max(fragment.Right, right) - Math.Min(fragment.X, x),
                        Math.Max(fragment.Bottom, y + height) - Math.Min(fragment.Y, y), relativePaintOffsetY);
                    _fragments[index] = merged;
                    long mergedLine = (long)Math.Floor(merged.Y / tolerance);
                    if (mergedLine != candidate) {
                        indexes.RemoveAt(item);
                        if (!_fragmentsByLine.TryGetValue(mergedLine, out List<int>? mergedIndexes)) {
                            mergedIndexes = new List<int>();
                            _fragmentsByLine.Add(mergedLine, mergedIndexes);
                        }
                        mergedIndexes.Add(index);
                    }
                    return;
                }
            }
            if (!_fragmentsByLine.TryGetValue(line, out List<int>? lineIndexes)) {
                lineIndexes = new List<int>();
                _fragmentsByLine.Add(line, lineIndexes);
            }
            lineIndexes.Add(_fragments.Count);
            _fragments.Add(new InlineFragmentRect(x, y, width, height, relativePaintOffsetY));
        }

        internal InlineContainingRect ToRect(IElement formattingContainer, bool isContinuation) {
            _owner.CheckCancellation();
            IReadOnlyList<InlineFragmentRect> fragments = _fontDecorationBounds?.Fragments ?? _fragments;
            _owner.ChargeLayoutOperations(fragments.Count, "inline paint fragment projection");
            return new InlineContainingRect(
                formattingContainer,
                double.IsPositiveInfinity(_left) ? 0D : _left,
                double.IsPositiveInfinity(_top) ? 0D : _top,
                double.IsNegativeInfinity(_right) ? 0.01D : _right - _left,
                double.IsNegativeInfinity(_bottom) ? 0.01D : _bottom - _top,
                fragments.OrderBy(item => item.Y).ThenBy(item => item.X).ToArray(),
                isContinuation);
        }
    }

    private readonly struct InlineFragmentRect {
        internal InlineFragmentRect(double x, double y, double width, double height, double relativePaintOffsetY = 0D) {
            X = x;
            Y = y;
            Width = Math.Max(0.01D, width);
            Height = Math.Max(0.01D, height);
            RelativePaintOffsetY = relativePaintOffsetY;
        }
        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal double RelativePaintOffsetY { get; }
        internal double Right => X + Width;
        internal double Bottom => Y + Height;
    }

    private sealed class InlineContainingRect {
        internal InlineContainingRect(
            IElement formattingContainer,
            double x,
            double y,
            double width,
            double height,
            IReadOnlyList<InlineFragmentRect> fragments,
            bool isContinuation) {
            FormattingContainer = formattingContainer;
            X = x;
            Y = y;
            Width = Math.Max(0.01D, width);
            Height = Math.Max(0.01D, height);
            Fragments = fragments;
            IsContinuation = isContinuation;
        }
        internal IElement FormattingContainer { get; }
        internal double X { get; }
        internal double Y { get; }
        internal double Width { get; }
        internal double Height { get; }
        internal IReadOnlyList<InlineFragmentRect> Fragments { get; }
        internal bool IsContinuation { get; }
    }

    private sealed class InlineStaticPosition {
        internal InlineStaticPosition(IElement formattingContainer, double x, double y, double flowOffset) {
            FormattingContainer = formattingContainer;
            X = x;
            Y = y;
            FlowOffset = flowOffset;
        }
        internal IElement FormattingContainer { get; }
        internal double X { get; }
        internal double Y { get; }
        /// <summary>The height of the blocks above these lines in the container.</summary>
        internal double FlowOffset { get; }
    }

    private sealed class InlinePositionedPlacement {
        internal InlinePositionedPlacement(PositionedElementRequest request, InlineContainingRect rect) {
            Request = request;
            Rect = rect;
        }
        internal PositionedElementRequest Request { get; }
        internal InlineContainingRect Rect { get; }
    }

    private sealed partial class InlineStackingNode {
        private readonly HtmlRenderLayoutEngine _owner;
        private readonly HtmlRenderBoxStyle _style;

        internal InlineStackingNode(HtmlRenderLayoutEngine owner, IElement element, HtmlRenderBoxStyle style, int zIndex, int sourceOrder, IReadOnlyList<HtmlRenderVisual> regularVisuals) {
            _owner = owner;
            Element = element;
            _style = style;
            ZIndex = zIndex;
            SourceOrder = sourceOrder;
            RegularVisuals = regularVisuals;
        }
        internal IElement Element { get; }
        internal int ZIndex { get; }
        internal int SourceOrder { get; }
        internal IReadOnlyList<HtmlRenderVisual> RegularVisuals { get; }
        internal InlineContainingRect? Bounds { get; set; }
        internal InlineStackingNode? Parent { get; set; }
        internal List<InlinePaintLayer> Children { get; } = new List<InlinePaintLayer>();
        internal IReadOnlyList<HtmlRenderVisual> ResolveVisuals() => _paintChunks == null
            ? _owner.ApplyInlineElementPaintEffects(Element, _style, Bounds, ComposeInlineLayers(RegularVisuals, Children))
            : ResolveChunkedVisuals();
    }

    private sealed class InlinePaintLayer {
        private readonly InlineStackingNode? _node;
        private readonly IReadOnlyList<HtmlRenderVisual>? _visuals;

        internal InlinePaintLayer(int zIndex, int sourceOrder, InlineStackingNode node) {
            ZIndex = zIndex;
            SourceOrder = sourceOrder;
            _node = node;
        }

        internal InlinePaintLayer(int zIndex, int sourceOrder, IReadOnlyList<HtmlRenderVisual> visuals) {
            ZIndex = zIndex;
            SourceOrder = sourceOrder;
            _visuals = visuals;
        }

        internal int ZIndex { get; }
        internal int SourceOrder { get; }
        internal InlineStackingNode? Node => _node;
        internal IReadOnlyList<HtmlRenderVisual> ResolveVisuals() {
            IReadOnlyList<HtmlRenderVisual> visuals = _node?.ResolveVisuals() ?? _visuals ?? Array.Empty<HtmlRenderVisual>();
            var context = new HtmlRenderStackingContext(ZIndex, SourceOrder);
            // The composed inline layer owns its descendants' external ordering.
            // A nested absolute layer must not escape and compete with root siblings.
            return visuals.Select(visual => visual.WithStackingContext(context)).ToArray();
        }
    }
}
