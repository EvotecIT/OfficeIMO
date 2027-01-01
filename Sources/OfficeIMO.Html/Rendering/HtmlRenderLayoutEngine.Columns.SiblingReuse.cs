using AngleSharp.Dom;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    // Each column region and each flex or grid row that crosses a page lays its top-level block out again. The blocks
    // around the region come out the same every time, so they are kept from the first layout on.
    private const int MaximumKeptColumnSiblings = 65_536;
    private readonly Dictionary<IElement, ColumnSibling> _columnSiblings = new();
    private readonly Dictionary<IElement, ColumnChildren> _columnChildren = new();
    private readonly Dictionary<IElement, bool> _pageIndependentBlocks = new();
    // Lists of visuals do not compare by content, so each group keeps its own answer.
    private readonly Dictionary<IReadOnlyList<HtmlRenderVisual>, bool> _unsupportedParallelGeometry = new();
    private bool? _hasPagedColumns;
    private IElement? _columnRelayoutOwner;

    private sealed record ColumnChildren((double, double, double) Page, HtmlRenderBoxStyle Style, double Width, double? ContainingHeight, int Depth,
        IReadOnlyList<HtmlRenderFlowBlock> Blocks);

    private sealed record ColumnSibling((double, double, double) Page, HtmlRenderBoxStyle Style, double Width, double? ContainingHeight, int Depth, HtmlRenderFlowBlock Block);

    /// <summary>Viewport units and the height of columns depend on the page, also when a layout only tries the next one.</summary>
    private (double, double, double) ColumnPageSize => (CssViewportWidth, CssViewportHeight, _activePageGeometry.ContentHeight);

    private bool KeepsColumnSiblings => _hasPagedColumns ??= _options.Mode == HtmlRenderMode.Paged
        && _computedStyles.Elements.Values.Any(computed =>
            IsSet(computed, "columns") || IsSet(computed, "column-count") || IsSet(computed, "column-width")
            || computed.GetValue("display") is { } display && (display.IndexOf("flex", StringComparison.OrdinalIgnoreCase) >= 0
                || display.IndexOf("grid", StringComparison.OrdinalIgnoreCase) >= 0));

    private static bool IsSet(HtmlComputedStyle computed, string property) =>
        computed.GetValue(property).Trim() is { Length: > 0 } value && !value.Equals("auto", StringComparison.OrdinalIgnoreCase);

    private void ResetColumnSiblings() {
        ForgetColumnSiblings();
        _pageIndependentBlocks.Clear();
        _hasPagedColumns = null;
        _columnRelayoutOwner = null;
    }

    /// <summary>Layouts for another reason can change any block.</summary>
    private void ForgetColumnSiblings() {
        _columnSiblings.Clear();
        _columnChildren.Clear();
        _unsupportedParallelGeometry.Clear();
    }

    /// <summary>
    /// Every layout of a top-level block for another column region costs more in a longer block. They stop where the
    /// rest of the document needs what is left of the operation limit, and later regions keep their unbroken layout.
    /// </summary>
    private bool HasTooManyColumnLayouts(IElement owner) {
        if (!ReferenceEquals(_columnRelayoutOwner, owner) || _operationBudget.LayoutOperations <= _options.MaxLayoutOperations * 3L / 4L) return false;
        _diagnostics.Add(ComponentName, HtmlRenderDiagnosticCodes.MultiColumnValueUnsupported,
            "Later columns that cross pages keep their unbroken layout, because the block around them holds too many.",
            OfficeDiagnosticSeverity.Warning, HtmlRenderStyleResolver.DescribeSource(owner), "columns across pages");
        return true;
    }

    private HtmlRenderFlowBlock LayoutColumnSibling(IElement element, double width, HtmlRenderBoxStyle style, HtmlRenderBoxStyle parentStyle,
        int depth, Func<HtmlRenderFlowBlock> layout) {
        if (!KeepsColumnSiblings || _columnContentDepth > 0
            || _formattingContainerDepth > 0 && _parallelRelayoutTarget == null || _suppressedPageBoundaryDepth > 0 || _constrainedSourceProjection != null || _deferredColumnWrappers.Contains(element)
            || !IsPageIndependentBlock(element)) return layout();
        double? containingHeight = ResolveContainingBlockHeight(parentStyle);
        bool isBeside = _parallelRelayoutTarget is { } target ? !ContainsElementOrSelf(element, target)
            : _columnPaginationAttempt is { } attempt && !ContainsElementOrSelf(element, attempt.Element);
        if (isBeside && !_changedColumnHolders.Contains(element) && _columnSiblings.TryGetValue(element, out ColumnSibling? known)
            && known.Page == ColumnPageSize && known.Depth == depth && known.Width.Equals(width) && known.ContainingHeight.Equals(containingHeight)
            && known.Style.HasSameValues(style)) {
            CheckCancellation();
            ChargeLayoutOperation("kept block beside columns");
            return known.Block;
        }
        HtmlRenderBoxStyle key = style.Clone();
        HtmlRenderFlowBlock block = layout();
        if (_columnSiblings.Count < MaximumKeptColumnSiblings || _columnSiblings.ContainsKey(element))
            _columnSiblings[element] = new ColumnSibling(ColumnPageSize, key, width, containingHeight, depth, block);
        return block;
    }

    /// <summary>The content of columns has the same lines on every page, only the columns end elsewhere.</summary>
    private IReadOnlyList<HtmlRenderFlowBlock> LayoutKeptColumnChildren(IElement element, double width, HtmlRenderBoxStyle style, int depth,
        IElement? continuationTarget = null, int continuationLogicalCharacters = 0) {
        if (continuationTarget != null || !KeepsColumnSiblings || _columnContentDepth > 0 || _constrainedSourceProjection != null || !IsPageIndependentBlock(element)
            || _nestedColumnRegions.ContainsKey(element))
            return BuildColumnChildren(element, width, style, depth, continuationTarget, continuationLogicalCharacters);
        double? containingHeight = ResolveContainingBlockHeight(style);
        if (_columnPaginationAttempt != null && _columnChildren.TryGetValue(element, out ColumnChildren? known)
            && known.Page == ColumnPageSize && known.Depth == depth && known.Width.Equals(width) && known.ContainingHeight.Equals(containingHeight)
            && known.Style.HasSameValues(style)) {
            CheckCancellation();
            ChargeLayoutOperation("kept content of columns");
            return known.Blocks;
        }
        HtmlRenderBoxStyle key = style.Clone();
        IReadOnlyList<HtmlRenderFlowBlock> blocks = BuildColumnChildren(element, width, style, depth);
        _columnChildren[element] = new ColumnChildren(ColumnPageSize, key, width, containingHeight, depth, blocks);
        return blocks;
    }

    /// <summary>Whether no box in the block is placed by the room left on the page or outside the block.</summary>
    private bool IsPageIndependentBlock(IElement element) {
        if (_pageIndependentBlocks.TryGetValue(element, out bool known)) return known;
        CheckCancellation();
        ChargeLayoutOperation("page-independent block");
        bool independent = true;
        if (_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed)) {
            string position = computed.GetValue("position"), side = computed.GetValue("float").Trim();
            independent = (side.Length == 0 || side.Equals("none", StringComparison.OrdinalIgnoreCase))
                && position.IndexOf("absolute", StringComparison.OrdinalIgnoreCase) < 0 && position.IndexOf("fixed", StringComparison.OrdinalIgnoreCase) < 0
                && position.IndexOf("running", StringComparison.OrdinalIgnoreCase) < 0;
        }
        foreach (IElement child in element.Children) {
            if (!independent) break;
            independent = IsPageIndependentBlock(child);
        }
        _pageIndependentBlocks[element] = independent;
        return independent;
    }
}
