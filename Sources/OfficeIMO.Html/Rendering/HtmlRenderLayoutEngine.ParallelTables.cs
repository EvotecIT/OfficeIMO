using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private readonly Dictionary<IElement, HtmlRenderFlowBlock> _parallelTableRegions = new();
    private readonly Dictionary<IElement, ParallelTableProjectionContext> _parallelTableProjections = new();
    private readonly HashSet<IElement> _rejectedParallelTableProjections = new();
    private ParallelTableProjectionAttempt? _parallelTableProjectionAttempt;

    private void ResetParallelTablePagination() {
        _parallelTableRegions.Clear();
        _parallelTableProjections.Clear();
        _rejectedParallelTableProjections.Clear();
        _parallelTableProjectionAttempt = null;
    }

    private bool CanProjectParallelTableItems(IElement element, HtmlRenderBoxStyle style,
        IReadOnlyList<HtmlRenderFlowBlock> blocks, IEnumerable<HtmlRenderBoxStyle> itemStyles) {
        if (_options.Mode != HtmlRenderMode.Paged || blocks.Count < 2 || HasBoundedCrossSize(style)
            || style.WritingMode != "horizontal-tb" || style.OverflowY != "visible"
            || style.UsedTransform != "none" || style.UsedIndividualScale != "none"
            || !blocks.Any(item => item.ContinuationGroups.Count > 0 || item.TrailingGroups.Count > 0)) return false;
        foreach (HtmlRenderBoxStyle item in itemStyles) {
            CheckCancellation();
            ChargeLayoutOperation("parallel table item qualification");
            if (HasBoundedCrossSize(item) && !(item.AutoHeightLayoutStretch && !item.MaxHeight.HasValue && !item.AspectRatio.HasValue) || item.WritingMode != "horizontal-tb"
                || item.OverflowY != "visible" || item.UsedTransform != "none"
                || item.UsedIndividualScale != "none" || item.FloatSide != "none") return false;
        }
        for (IElement? parent = element.ParentElement; parent != null; parent = parent.ParentElement) {
            if (_layoutStyles.TryGetValue(parent, out HtmlRenderBoxStyle? ancestor)
                && (HasBoundedCrossSize(ancestor) || ancestor.OverflowY != "visible"
                    || ancestor.UsedTransform != "none" || ancestor.UsedIndividualScale != "none")) return false;
        }
        // Nested parallel regions retain their existing diagnosed contract. One
        // projection must not reinterpret another region's virtual page bands.
        if (_parallelTableRegions.Keys.Any(child => !ReferenceEquals(child, element)
            && ContainsElementOrSelf(element, child))) return false;
        return blocks.All(item => item.ForcedBreaks.Count == 0
            && Math.Abs(item.PagedPaintExtent - item.Height) <= 0.0001D);
    }

    private bool TryProjectParallelTableItems(IElement element, double width,
        IReadOnlyList<HtmlRenderFlowBlock> blocks, Func<int, double?, HtmlRenderFlowBlock?> layoutStretched,
        out IReadOnlyList<HtmlRenderFlowBlock> projected) {
        projected = blocks;
        bool retained = _parallelTableProjections.TryGetValue(element, out ParallelTableProjectionContext? context);
        if (!retained) {
            ParallelTableProjectionAttempt? attempt = _parallelTableProjectionAttempt;
            if (attempt == null || !ReferenceEquals(attempt.Element, element)
                || attempt.Boundary.RemainingHeight <= 0.0001D || attempt.Boundary.FragmentStart > 0.0001D) return false;
            context = new ParallelTableProjectionContext(attempt.Boundary, attempt.PageNumber,
                attempt.Geometry, attempt.PageHeight, width, attempt.PageName);
        }
        if (Math.Abs(context!.Width - width) > 0.0001D) return false;
        // Start from natural heights. The empty end of a stretched table item would repeat with its footer.
        HtmlRenderFlowBlock[] sources = blocks.Select((block, index) => layoutStretched(index, null) ?? block).ToArray();
        if (!sources.Any(block => Repeats(block) && block.Height > context.Boundary.RemainingHeight + 0.0001D)
            || !TryProjectParallelTableBands(sources, context, out projected)) return false;
        // Repeated headers and footers make the row taller. Stretched neighbors follow, so that their backgrounds reach its end.
        double height = projected.Max(item => item.Height);
        double[] contentEnds = Enumerable.Repeat(double.PositiveInfinity, sources.Length).ToArray();
        bool changed = false;
        for (int index = 0; index < sources.Length; index++) {
            HtmlRenderFlowBlock natural = sources[index];
            if (height <= projected[index].Height + 0.0001D
                || layoutStretched(index, natural.Height + height - projected[index].Height) is not { } taller) continue;
            // Extra height can also move content, for example a centered table. Its groups then no longer match.
            if (!taller.ContinuationGroups.Select(group => group.StartsAfter).SequenceEqual(natural.ContinuationGroups.Select(group => group.StartsAfter))
                || !taller.TrailingGroups.Select(group => group.ContentEndsAt).SequenceEqual(natural.TrailingGroups.Select(group => group.ContentEndsAt))) continue;
            contentEnds[index] = natural.ContinuationGroups.Select(group => group.EndsAt)
                .Concat(natural.TrailingGroups.Select(group => group.SourceEndsAt))
                .Append(LastAtomicParallelVisualBottom(taller.Visuals)).Max();
            changed = true;
            // Footers keep their natural height instead of taking the empty end with them to every page.
            sources[index] = taller.WithTrailingGroups(natural.TrailingGroups);
        }
        if (changed && !TryProjectParallelTableBands(sources, context, out projected, contentEnds)) return false;
        if (!retained) _parallelTableProjectionAttempt!.Projection = context;
        return true;

        static bool Repeats(HtmlRenderFlowBlock block) => block.ContinuationGroups.Count > 0 || block.TrailingGroups.Count > 0;
    }

    /// <summary>Lays out a stretched item with its natural height, or with the given outer height. Null when it cannot take that height.</summary>
    private static HtmlRenderFlowBlock? LayoutStretchedItem(FlexItem item, HtmlRenderFlowBlock current, double? height, Func<HtmlRenderFlowBlock> layout) {
        HtmlRenderBoxStyle stretched = item.Style;
        if (!stretched.AutoHeightLayoutStretch || !stretched.ExplicitHeight.HasValue) return height.HasValue ? null : current;
        // More height would move the rows of a table that is the item itself.
        if (height.HasValue && stretched.Display is ("table" or "inline-table")) return null;
        item.Style = stretched.Clone();
        item.Style.ExplicitHeight = height.HasValue
            ? Math.Max(0.01D, height.Value - stretched.MarginTop - stretched.MarginBottom - (stretched.BorderBox ? 0D : stretched.VerticalInsets)) : null;
        item.Style.AutoHeightLayoutStretch = height.HasValue;
        try {
            return layout();
        } finally {
            item.Style = stretched;
        }
    }

    private bool TryRelayoutBlockForParallelTables(HtmlRenderFlowBlock block, double offset,
        double available, double pageHeight, int pageNumber, HtmlCssPageGeometry geometry,
        out HtmlRenderFlowBlock reflowed) {
        reflowed = block;
        if (block.OwnerElement == null || HasInternalForcedBreak(block) || available <= 0.0001D) return false;
        IElement owner = block.OwnerElement;
        bool absoluteRoot = IsAbsoluteDocumentRoot(owner);
        IElement? target = null;
        double targetContentStart = 0D;
        foreach (KeyValuePair<IElement, HtmlRenderFlowBlock> entry in _parallelTableRegions) {
            CheckCancellation();
            ChargeLayoutOperation("parallel table boundary discovery");
            if (_parallelTableProjections.ContainsKey(entry.Key) || _rejectedParallelTableProjections.Contains(entry.Key)
                || !ContainsElementOrSelf(owner, entry.Key)
                || !_layoutStyles.TryGetValue(entry.Key, out HtmlRenderBoxStyle? entryStyle)) continue;
            double start;
            double contentStart;
            if (ReferenceEquals(owner, entry.Key)) {
                start = 0D;
                contentStart = entryStyle.MarginTop + entryStyle.BorderTopWidth + entryStyle.PaddingTop;
            } else if (TryResolveContentOrigin(entry.Key, owner, out PositionedPoint origin)) {
                contentStart = origin.Y + (absoluteRoot ? _absoluteRootPaddingOrigin : 0D);
                start = contentStart - entryStyle.MarginTop - entryStyle.BorderTopWidth - entryStyle.PaddingTop;
            } else continue;
            if (start < offset - 0.0001D || start >= offset + available - 0.0001D
                || start + entry.Value.Height <= offset + available + 0.0001D) continue;
            target = entry.Key;
            targetContentStart = contentStart;
            break;
        }
        if (target == null) return false;
        // Rebuilding a root must retain earlier projections under the geometry
        // that established their source-to-destination mapping.
        if (_parallelTableProjections.Any(entry => ContainsElementOrSelf(owner, entry.Key)
            && !SamePageGeometry(entry.Value.Geometry, geometry))) return false;
        IElement root = absoluteRoot ? owner : _document.Body ?? _document.DocumentElement ?? owner;
        bool isRoot = ReferenceEquals(owner, root);
        if (!isRoot && !ReferenceEquals(owner.ParentElement, root)) return false;
        HtmlRenderBoxStyle rootStyle = ResolveRootStyle(root, geometry.ContentWidth);
        HtmlRenderBoxStyle style = isRoot ? rootStyle : ResolveTopLevelBlockStyle(owner, geometry.ContentWidth, rootStyle);
        double leading = isRoot ? 0D : block.LeadingFlowAdjustment;
        var boundary = new PagedFloatBoundary(offset + available + leading, pageHeight, offset + leading);
        // The completed normal-flow placements include margins collapsed through
        // ordinary wrappers. A child's incoming boundary is computed earlier
        // and cannot supply this final source origin.
        var targetBoundary = boundary.Shift(targetContentStart);
        var attempt = new ParallelTableProjectionAttempt(target, pageNumber, geometry, pageHeight, block.PageName, targetBoundary);
        _parallelTableProjectionAttempt = attempt;
        try {
            HtmlRenderFlowBlock candidate = absoluteRoot
                ? LayoutAbsoluteDocumentRoot(owner, rootStyle, geometry.ContentWidth)
                : isRoot
                ? LayoutRootElement(root, geometry.ContentWidth, rootStyle, pageBoundary: boundary)
                : LayoutElement(owner, geometry.ContentWidth, style, rootStyle, 1, pageBoundary: boundary)
                    .AdjustLeadingFlowSpace(leading);
            if (attempt.Projection == null) {
                _rejectedParallelTableProjections.Add(target);
                return false;
            }
            _parallelTableProjections.Add(target, attempt.Projection);
            reflowed = candidate;
            return true;
        } finally {
            _parallelTableProjectionAttempt = null;
        }
    }

    private sealed record ParallelTableProjectionContext(PagedFloatBoundary Boundary, int PageNumber,
        HtmlCssPageGeometry Geometry, double PageHeight, double Width, string? PageName);

    private sealed class ParallelTableProjectionAttempt {
        internal ParallelTableProjectionAttempt(IElement element, int pageNumber, HtmlCssPageGeometry geometry,
            double pageHeight, string? pageName, PagedFloatBoundary boundary) {
            Element = element;
            PageNumber = pageNumber;
            Geometry = geometry;
            PageHeight = pageHeight;
            PageName = pageName;
            Boundary = boundary;
        }
        internal IElement Element { get; }
        internal int PageNumber { get; }
        internal HtmlCssPageGeometry Geometry { get; }
        internal double PageHeight { get; }
        internal string? PageName { get; }
        internal PagedFloatBoundary Boundary { get; }
        internal ParallelTableProjectionContext? Projection { get; set; }
    }
}
