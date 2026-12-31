using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Core.Internal;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private const string ComponentName = "OfficeIMO.Html.Renderer";
    private readonly IHtmlDocument _document;
    private readonly HtmlComputedStyleSet _computedStyles;
    private readonly HtmlRenderOptions _options;
    private readonly HtmlDiagnosticReport _diagnostics;
    private readonly HtmlRenderStyleResolver _styleResolver;
    private HtmlGeneratedContentSet _generatedContent;
    private readonly HtmlCounterStyleRegistry _counterStyles;
    private readonly HtmlResourceSession _resources;
    private readonly HtmlCssPageRuleSet _pageRules;
    private readonly OfficeFontFaceCollection _fonts;
    private readonly HtmlRenderFontFaceUsage? _fontUsage;
    private readonly HtmlRenderMetadata _metadata;
    private readonly Uri? _baseUri;
    private readonly HtmlUrlPolicy _resourceUrlPolicy;
    private readonly CancellationToken _cancellationToken;
    private readonly HtmlConversionLimits _limits;
    private readonly int _initialLogicalTextOrder;
    private readonly int _initialSemanticNodeId;
    private IElement? _surfaceRootElement;
    private HtmlRenderBoxStyle? _surfaceRootStyle;
    private IElement? _viewportOverflowElement;
    private HtmlRenderBoxStyle? _viewportOverflowStyle;
    private int _paintOrder;
    private HtmlRenderPackedVisuals.Writer? _packedTableRows;
    private int _positionedSourceOrder;
    private int _nextLogicalTextOrder;
    private int _nextSemanticNodeId;
    private readonly HtmlRenderOperationBudget _operationBudget;
    private readonly List<PositionedElementRequest> _fixedPositionedElements = new List<PositionedElementRequest>();
    private readonly List<PositionedElementRequest> _rootPositionedElements = new List<PositionedElementRequest>();
    private readonly Dictionary<IElement, List<PositionedElementRequest>> _localPositionedElements = new Dictionary<IElement, List<PositionedElementRequest>>();
    private readonly HtmlRenderJournaledDictionary<IElement, NormalFlowPlacement> _normalFlowPlacements = new();
    private readonly Dictionary<IElement, PositionedContainingRect> _positionedContainingRects = new Dictionary<IElement, PositionedContainingRect>();
    private readonly Dictionary<IElement, InlineContainingRect> _inlineContainingRects = new Dictionary<IElement, InlineContainingRect>();
    private readonly Dictionary<IElement, InlineStaticPosition> _inlineStaticPositions = new Dictionary<IElement, InlineStaticPosition>();
    private readonly HashSet<IElement> _inlineStackingElements = new HashSet<IElement>();
    private readonly HashSet<IElement> _suppressedEditableLayoutRegionMarkers = new HashSet<IElement>();
    private readonly HtmlRenderJournaledDictionary<IElement, HtmlRenderBoxStyle> _layoutStyles = new();
    private readonly HashSet<IElement> _pagedRowFlexOwners = new HashSet<IElement>();
    private readonly HashSet<IElement> _pagedRowFlexEligibleElements = new HashSet<IElement>();
    private readonly HashSet<IElement> _pagedRowFlexEligibleOwners = new HashSet<IElement>();
    private readonly Dictionary<IElement, HtmlRenderFlowBlock> _pagedRowFlexBlocks = new Dictionary<IElement, HtmlRenderFlowBlock>();
    private readonly Dictionary<IElement, FlexLine> _pagedRowFlexLines = new Dictionary<IElement, FlexLine>();
    private readonly HashSet<HtmlRenderFlowBlock> _pagedFlexAlignedBlocks = new HashSet<HtmlRenderFlowBlock>();
    private bool _pagedFlexAlignedInRelayout;
    private readonly Dictionary<IElement, bool> _containsInFlowFloatCache = new Dictionary<IElement, bool>();
    private readonly HtmlRenderJournaledDictionary<IElement, double> _inlineFloatOverhangs = new();
    private readonly Dictionary<int, int> _rootStackingPaintOrders = new Dictionary<int, int>();
    private readonly Dictionary<IElement, int> _positionedSourceOrdersByElement = new Dictionary<IElement, int>();
    private readonly HtmlRenderJournaledDictionary<IElement, int> _semanticNodeIds = new();
    private readonly Dictionary<IElement, FlattenedSemanticBoundary> _flattenedSemanticBoundaries = new Dictionary<IElement, FlattenedSemanticBoundary>();
    private readonly OfficeIMO.Core.Internal.OfficeSegmentedDictionary<IElement, int> _documentOrderByElement = new();
    private readonly Dictionary<IElement, int> _footnoteNumbers = new Dictionary<IElement, int>();
    private readonly Dictionary<IElement, HtmlFootnoteEntry> _footnoteEntries = new Dictionary<IElement, HtmlFootnoteEntry>();
    private readonly HashSet<string> _namedDestinationIds = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<string, IElement> _namedDestinationTargets = new Dictionary<string, IElement>(StringComparer.Ordinal);
    private HtmlFootnotePagePlan _footnotePlan = HtmlFootnotePagePlan.Empty;
    private readonly Dictionary<int, HtmlRenderBookmarkDefinition> _bookmarkDefinitions = new Dictionary<int, HtmlRenderBookmarkDefinition>();
    private readonly Dictionary<IElement, string> _staticRadioGroupKeys = new Dictionary<IElement, string>();
    private readonly Dictionary<IElement, string> _blankValueRadioGroupKeys = new Dictionary<IElement, string>();
    private readonly Dictionary<IElement, string> _mixedDisabledRadioGroupKeys = new Dictionary<IElement, string>();
    private readonly Dictionary<IElement, string> _transparentRadioGroupKeys = new Dictionary<IElement, string>();
    private readonly Dictionary<IElement, string> _backgroundImageRadioGroupKeys = new Dictionary<IElement, string>();
    private readonly Dictionary<IElement, string> _staticRepeatedControlGroupKeys = new Dictionary<IElement, string>();
    private readonly HashSet<string> _formFieldNames = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<IElement, string> _formFieldNamesByElement = new Dictionary<IElement, string>();
    private readonly Dictionary<string, string> _radioFieldNames = new Dictionary<string, string>(StringComparer.Ordinal);
    private readonly HashSet<IElement> _registeredFixedElements = new HashSet<IElement>();
    private readonly HashSet<IElement> _registeredAbsoluteElements = new HashSet<IElement>();
    private readonly HashSet<IElement> _reportedPositionStaticAnchorFallbacks = new HashSet<IElement>();
    private readonly HashSet<IElement> _reportedFloatValueFallbacks = new HashSet<IElement>();
    private readonly HashSet<string> _reportedParallelTableRepeats = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<HtmlRenderFlowBlock, IReadOnlyList<SuppressedTableRepeat>> _suppressedParallelTableRepeats = new Dictionary<HtmlRenderFlowBlock, IReadOnlyList<SuppressedTableRepeat>>();
    private readonly HashSet<IElement> _reportedOverflowValueFallbacks = new HashSet<IElement>();
    private readonly HashSet<IElement> _reportedOverflowClipMarginFallbacks = new HashSet<IElement>();
    private readonly HashSet<IElement> _reportedOverflowScrollSnapshots = new HashSet<IElement>();
    private readonly HashSet<string> _reportedBorderRadiusFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedBoxShadowFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedTextShadowFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedBorderPaintFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedOutlinePaintFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedReplacedElementFallbacks = new HashSet<string>(StringComparer.Ordinal);
    // Keyed by element: distinct elements with the same description each get a warning; repeated layout passes do not.
    private readonly HashSet<IElement> _reportedEmbeddedContent = new HashSet<IElement>();
    private readonly HashSet<string> _reportedTransformedFormFieldFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedNonUniformFormFieldRadiusFallbacks = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedStaticRadioGroups = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedStaticRepeatedControlGroups = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedStickySources = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedHyphenationLanguages = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
    private readonly HashSet<IElement> _reportedComplexTextShapingElements = new HashSet<IElement>();
    private readonly HashSet<string> _reportedComplexTextShapingSources = new HashSet<string>(StringComparer.Ordinal);
    private readonly HtmlShapedTextMeasurementCache _shapedTextMeasurementCache = new HtmlShapedTextMeasurementCache();
    private readonly HashSet<string> _reportedMixedRunningElementMarginBoxes = new HashSet<string>(StringComparer.Ordinal);
    private readonly HashSet<string> _reportedPageContinuationReflow = new HashSet<string>(StringComparer.Ordinal);
    private readonly Dictionary<string, string> _runningStringValues = new Dictionary<string, string>(StringComparer.Ordinal);
    private readonly Dictionary<int, HtmlCssRunningElementSnapshot> _runningElementSnapshots = new Dictionary<int, HtmlCssRunningElementSnapshot>();
    private readonly List<HtmlCssRunningStringAssignment> _currentPageRunningStringAssignments = new List<HtmlCssRunningStringAssignment>();
    private int _nextRunningElementSnapshotId;
    private HtmlCssRunningStringPageContext? _currentRunningStringPage;
    private HtmlCssPageGeometry _activePageGeometry;
    private IElement? _activeSubgridOwner;
    private readonly Dictionary<IElement, double[]> _measuredRowSubgridRows = new();
    private IReadOnlyList<double>? _activeSubgridColumnSizes;
    private IReadOnlyDictionary<string, int>? _activeSubgridColumnLineNames;
    private double _activeSubgridColumnGap;
    private IReadOnlyList<double>? _activeSubgridRowSizes;
    private IReadOnlyDictionary<string, int>? _activeSubgridRowLineNames;
    private int? _activeSubgridRowLineCount;
    private double _activeSubgridRowGap;
    private bool _pagedFloatDeferredInRelayout;
    // A long float started on the page in the last relayout, so its breaks are already settled.
    private bool _pagedFloatStartedInRelayout;
    // Margins that only a finished layout of the child reveals. A repeated layout starts with them, so nested boxes
    // don't discover the same margin again at every level, which would double the work each time.
    private readonly Dictionary<IElement, (IElement Child, double Width, double Margin)> _leadingFloatMargins = new();
    private readonly Dictionary<IElement, double> _nestedMarginAdjustments = new();
    // The part of a box's top margin and its first paragraph's that overlaps when both collapse into one.
    private readonly Dictionary<IElement, double> _marginOverlaps = new();

    internal HtmlRenderLayoutEngine(IHtmlDocument document, HtmlComputedStyleSet computedStyles, HtmlRenderOptions options, HtmlDiagnosticReport diagnostics, HtmlResourceSession? resources = null, HtmlCssPageRuleSet? pageRules = null, OfficeFontFaceCollection? fonts = null, HtmlConversionLimits? limits = null, int logicalTextOrderStart = 0, int semanticNodeIdStart = 0, HtmlRenderOperationBudget? operationBudget = null, CancellationToken cancellationToken = default, HtmlRenderFontFaceUsage? fontUsage = null) {
        _fontUsage = fontUsage;
        _cancellationToken = cancellationToken;
        _cancellationToken.ThrowIfCancellationRequested();
        _document = document;
        _limits = (limits ?? HtmlConversionLimits.Default).Clone();
        _initialLogicalTextOrder = Math.Max(0, logicalTextOrderStart);
        _initialSemanticNodeId = Math.Max(0, semanticNodeIdStart);
        _nextLogicalTextOrder = _initialLogicalTextOrder;
        _nextSemanticNodeId = _initialSemanticNodeId;
        _operationBudget = operationBudget ?? new HtmlRenderOperationBudget();
        _computedStyles = computedStyles;
        InitializeSemanticSourceOrder(document);
        int documentOrder = 0;
        var elements = document.QuerySelectorAll("*");
        foreach (IElement element in elements) {
            _documentOrderByElement[element] = documentOrder++;
            RegisterFragmentTarget(element.Id, element);
            RegisterFragmentTarget(element.GetAttribute("name"), element);
            if (computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? elementStyle)
                && string.Equals(elementStyle.GetValue("float").Trim(), "footnote", StringComparison.OrdinalIgnoreCase)
                && !IsInsideClosedDisclosure(element)) {
                _footnoteNumbers[element] = _footnoteNumbers.Count + 1;
            }
        }
        _options = options;
        _diagnostics = diagnostics;
        _styleResolver = new HtmlRenderStyleResolver(computedStyles, options, diagnostics, MeasureCharacterAdvance,
            cancellationToken, MeasureInlineFontBox);
        _counterStyles = HtmlCounterStyleRegistry.Parse(document, options);
        _generatedContent = HtmlGeneratedContentResolver.Resolve(document, computedStyles, diagnostics, options.MaxLayoutDepth, _counterStyles, _disclosures);
        foreach (string id in _generatedContent.TargetPageIds) _namedDestinationIds.Add(id);
        if (options.AdditionalNamedDestinations != null) _namedDestinationIds.UnionWith(options.AdditionalNamedDestinations);
        if (options.ResolveSectionLink != null) {
            _namedDestinationIds.UnionWith(_namedDestinationTargets.Keys);
            _namedDestinationIds.Add("top");
        }
        foreach (IElement linkElement in document.QuerySelectorAll("[href]")) {
            string? href = linkElement.GetAttribute("href")?.Trim();
            if (href == null || href.Length <= 1 || href[0] != '#') continue;
            if (!TryDecodeFragment(href.Substring(1), out string fragment)) continue;
            _namedDestinationIds.Add(string.Equals(fragment, "top", StringComparison.OrdinalIgnoreCase) ? "top" : fragment);
        }
        _resources = resources ?? new HtmlResourceSession();
        _pageRules = pageRules ?? new HtmlCssPageRuleSet();
        _fonts = fonts?.Clone() ?? new OfficeFontFaceCollection();
        _metadata = HtmlRenderMetadata.FromDocument(document, ResolveDocumentDirection(document, computedStyles));
        _baseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(document, options.BaseUri);
        _resourceUrlPolicy = HtmlResourceUrlPolicy.Create(options.GetResourceUrlPolicy());
        _activePageGeometry = new HtmlCssPageGeometry(options.PageWidth, options.PageHeight, options.Margins);
    }

    private void RegisterFragmentTarget(string? name, IElement element) {
        if (name == null || name.Length == 0 || _namedDestinationTargets.ContainsKey(name)) return;
        _namedDestinationTargets[name] = element;
    }

    private static bool TryDecodeFragment(string encoded, out string fragment) {
        fragment = string.Empty;
        if (encoded.Length == 0) return false;
        try {
            fragment = Uri.UnescapeDataString(encoded);
            return fragment.Length > 0;
        } catch (UriFormatException) {
            return false;
        }
    }

    private bool TryResolveLength(string? value, double reference, double fontSize, out double result, double characterAdvance = double.NaN) {
        if (!HtmlRenderCssValues.TryLength(
            value,
            reference,
            fontSize,
            _styleResolver.RootFontSize,
            CssViewportWidth,
            CssViewportHeight,
            out result, characterAdvance)) return false;
        result = HtmlRenderCssValues.LayoutLength(result);
        return true;
    }

    private void SetActivePageGeometry(HtmlCssPageGeometry geometry) {
        _activePageGeometry = geometry;
        _styleResolver.SetViewport(CssViewportWidth, CssViewportHeight);
    }

    // Browser print resolves viewport lengths in the page area. The sheet
    // still owns background paint, margin boxes and media query dimensions.
    private bool UsesPageAreaViewport => _options.Mode == HtmlRenderMode.Paged
        && (_options.UserAgentStyles == HtmlRenderUserAgentStyleMode.Browser || _options.FlowPlacement != null);
    private double CssViewportWidth => UsesPageAreaViewport ? _activePageGeometry.ContentWidth : ActiveSurfaceWidth;
    private double CssViewportHeight => UsesPageAreaViewport ? PageAreaViewportHeight(_activePageGeometry)
        : _options.Mode == HtmlRenderMode.Paged ? _activePageGeometry.Height : _options.ViewportHeight ?? 1056D;

    /// <summary>Frames in another document differ in height, for example below a taller header, without being another viewport.</summary>
    private double PageAreaViewportHeight(HtmlCssPageGeometry geometry) => _options.FlowPlacement?.FrameHeight(1) ?? geometry.ContentHeight;

    private double ActiveSurfaceWidth => _options.Mode == HtmlRenderMode.Paged ? _activePageGeometry.Width : _options.ViewportWidth;
    private HtmlRenderMargins ActiveMargins => _options.Mode == HtmlRenderMode.Paged ? _activePageGeometry.Margins : _options.Margins;

    private static HtmlRenderTextDirection ResolveDocumentDirection(IHtmlDocument document, HtmlComputedStyleSet computedStyles) {
        IElement? root = document.DocumentElement;
        if (root != null && computedStyles.Elements.TryGetValue(root, out HtmlComputedStyle? style)) {
            string computedDirection = style.GetValue("direction").Trim();
            if (string.Equals(computedDirection, "rtl", StringComparison.OrdinalIgnoreCase)) {
                return HtmlRenderTextDirection.RightToLeft;
            }
            if (string.Equals(computedDirection, "ltr", StringComparison.OrdinalIgnoreCase)) {
                return HtmlRenderTextDirection.LeftToRight;
            }
            // A computed root style is authoritative even when CSS reset the
            // presentational dir hint to its initial (LTR) value.
            return HtmlRenderTextDirection.LeftToRight;
        }

        string? attributeDirection = root?.GetAttribute("dir");
        return string.Equals(attributeDirection?.Trim(), "rtl", StringComparison.OrdinalIgnoreCase)
            ? HtmlRenderTextDirection.RightToLeft
            : HtmlRenderTextDirection.LeftToRight;
    }

    private bool _stacksRootItems;

    internal HtmlRenderDocument Render() =>
        OfficeExecutionStack.TryRun(RenderWithReadyViews, OfficeExecutionStack.StackBytesFor(_options.MaxLayoutDepth), out HtmlRenderDocument rendered)
            ? rendered
            : RenderWithReadyViews();

    // Headings and flattened pages are built when read. Reading them here walks a deeply nested
    // scene on this stack rather than on the caller's.
    private HtmlRenderDocument RenderWithReadyViews() {
        HtmlRenderDocument rendered = RenderOnCurrentStack();
        _ = rendered.Headings;
        foreach (HtmlRenderPage page in rendered.Pages) {
            // A page with packed rows builds its leaves for every reader, so preparing them would be wasted.
            if (!page.HasPackedRows) _ = page.Visuals;
        }
        return rendered;
    }

    private HtmlRenderDocument RenderOnCurrentStack() {
        HtmlRenderDocument rendered = RenderCore();
        // A replacement engine has already finalized its authoritative result.
        return _fontLayoutRebuilt ? rendered : ReportEstimatedTextMetrics(ReportVerticalTextOutsidePages(rendered));
    }

    private HtmlRenderDocument RenderCore() {
        CheckCancellation();
        IdentifyStaticRadioGroups();
        HtmlRenderDocument rendered = RenderSinglePass();
        if (_fontLayoutRebuilt) return rendered;
        if (_options.Mode != HtmlRenderMode.Paged) return rendered;

        int maximumConvergencePasses = Math.Min(
            64,
            Math.Max(8, _footnoteNumbers.Count + _pageFloatEntries.Count + _generatedContent.TargetPageIds.Count + 4));
        for (int pass = 0; pass < maximumConvergencePasses; pass++) {
            bool changed = false;
            HtmlGeneratedContentSet nextGeneratedContent = _generatedContent;
            if (_generatedContent.HasTargetPageReferences) {
                IReadOnlyDictionary<string, int> targetPages = ResolveTargetPages(rendered);
                if (!_generatedContent.TargetPagesEqual(targetPages)) {
                    nextGeneratedContent = _generatedContent.WithTargetPages(targetPages);
                    changed = true;
                }
            }
            HtmlFootnotePagePlan footnotePlan = ResolveFootnotePlan(rendered);
            if (!_footnotePlan.EquivalentTo(footnotePlan)) {
                changed = true;
            }
            PageFloatPlan pageFloatPlan = ResolvePageFloatPlan(rendered, footnotePlan);
            if (!_pageFloatPlan.EquivalentTo(pageFloatPlan)) changed = true;
            if (!changed) return rendered;
            if (pass + 1 >= maximumConvergencePasses) {
                _diagnostics.Add(
                    ComponentName,
                    HtmlRenderDiagnosticCodes.PaginationConvergenceLimitExceeded,
                    "Paged cross-reference, footnote or page-float reflow did not reach a fixed point within the bounded pass limit; the last internally consistent render pass was retained.",
                    OfficeDiagnosticSeverity.Error,
                    "document",
                    maximumConvergencePasses.ToString(System.Globalization.CultureInfo.InvariantCulture),
                    OfficeConversionLossKind.Approximation);
                return rendered;
            }
            _generatedContent = nextGeneratedContent;
            _footnotePlan = footnotePlan;
            _pageFloatPlan = pageFloatPlan;
            ResetLayoutPassState();
            rendered = RenderSinglePass();
            if (_fontLayoutRebuilt) return rendered;
        }
        return rendered;
    }

    // Each pass returns before the next one starts, so the blocks and pages of a discarded pass can be released.
    private HtmlRenderDocument RenderSinglePass() {
        while (true) {
            if (LayOutAndFit() is { } rendered) return rendered;
        }
    }

    private HtmlRenderDocument? LayOutAndFit() {
        HtmlRenderDocument rendered = LayOutSinglePass();
        if (_fontLayoutRebuilt) return rendered;
        CheckCancellation();
        return CompletePrintLayout(rendered);
    }

    private HtmlRenderDocument LayOutSinglePass() {
        CheckCancellation();
        IElement root = _document.Body ?? _document.DocumentElement ?? throw new InvalidOperationException("The parsed HTML document has no renderable root element.");
        HtmlCssPageGeometry initialGeometry = _options.Mode == HtmlRenderMode.Paged
            ? _pageRules.ResolveGeometry(1, null, _options)
            : new HtmlCssPageGeometry(_options.ViewportWidth, _options.ViewportHeight ?? 1056D, _options.Margins);
        SetActivePageGeometry(initialGeometry);
        double surfaceWidth = initialGeometry.Width;
        _stacksRootItems = false;
        IReadOnlyList<HtmlRenderFlowBlock> blocks = LayoutRootBlocks(root, initialGeometry.ContentWidth);
        if (_options.Mode == HtmlRenderMode.Paged && blocks.Count > 0 && blocks[0].PageName != null) {
            HtmlCssPageGeometry namedGeometry = _pageRules.ResolveGeometry(1, blocks[0].PageName, _options);
            if (!SamePageGeometry(initialGeometry, namedGeometry)) {
                ResetLayoutPassState();
                SetActivePageGeometry(namedGeometry);
                blocks = LayoutRootBlocks(root, namedGeometry.ContentWidth);
            }
        }
        if (TryRebuildWithPreparedFontMetrics(blocks, out HtmlRenderDocument prepared)) return prepared;
        return _options.Mode == HtmlRenderMode.Paged
            ? RenderPaged(blocks)
            : RenderContinuous(blocks);
    }

    private IReadOnlyList<HtmlRenderFlowBlock> LayoutRootBlocks(IElement root, double contentWidth) {
        HtmlRenderBoxStyle rootStyle = ResolveRootStyle(root, contentWidth);
        _layoutStyles[root] = rootStyle.Clone();
        ConfigureRootSurface(root, rootStyle, contentWidth);
        IReadOnlyList<HtmlRenderFlowBlock> blocks = rootStyle.Display == "none"
            ? Array.Empty<HtmlRenderFlowBlock>()
            : BuildRootBlocks(root, contentWidth, rootStyle);
        if (!_stacksRootItems && ArrangesRootItems(root, rootStyle)
            && _rowsWithLostFragmentation.Any(row => ContainsElementOrSelf(root, row))) {
            // Separate blocks keep every forced break and repeat every table header. Start over, so that
            // nothing recorded for the arranged items remains.
            _stacksRootItems = true;
            HtmlCssPageGeometry geometry = _activePageGeometry;
            ResetLayoutPassState();
            SetActivePageGeometry(geometry);
            return LayoutRootBlocks(root, contentWidth);
        }
        return AddDocumentTopDestination(blocks, contentWidth);
    }

    /// <summary>
    /// Whether a grid or a flex row on body places its children beside each other, which separate root blocks cannot do.
    /// </summary>
    private bool ArrangesRootItems(IElement root, HtmlRenderBoxStyle rootStyle) =>
        _options.Mode == HtmlRenderMode.Paged && !_stacksRootItems && !HasMultiColumnLayout(rootStyle)
        && (rootStyle.Display == "grid" || rootStyle.Display == "flex" && (rootStyle.FlexDirection is "row" or "row-reverse"))
        && !RequiresSeparateRootBlocks(root);

    private IReadOnlyList<HtmlRenderFlowBlock> BuildRootBlocks(
        IElement root,
        double contentWidth,
        HtmlRenderBoxStyle rootStyle) {
        if (_document.DocumentElement is IElement html && !ReferenceEquals(root, html)) {
            HtmlRenderBoxStyle documentStyle = _styleResolver.Resolve(html, contentWidth);
            if (documentStyle.Position == "absolute" && documentStyle.Display is not ("none" or "contents")) {
                return new[] { LayoutAbsoluteDocumentRoot(html, documentStyle, contentWidth) };
            }
        }
        if (rootStyle.Display == "none") return Array.Empty<HtmlRenderFlowBlock>();
        if (rootStyle.Display == "contents") {
            IReadOnlyList<HtmlRenderFlowBlock> children = BuildChildBlocks(root, contentWidth, rootStyle, 0);
            return _options.Mode == HtmlRenderMode.Paged
                && (HasSignedFlowAllocation(children) || RequiresConstrainedEntryProjectionSurface(children))
                ? new[] { BuildNormalFlowSurface(children, contentWidth, root, retainsRootReflow: true) } : children;
        }
        if (HasMultiColumnLayout(rootStyle)) return new[] { LayoutRootElement(root, contentWidth, rootStyle) };
        bool pagedColumnBody = _options.Mode == HtmlRenderMode.Paged
            && (rootStyle.Display == "flex" || rootStyle.Display == "inline-flex")
            && rootStyle.FlexDirection == "column"
            && rootStyle.FlexWrap == "nowrap"
            && !HasDescendantPageDirective(root)
            && HasConstantPageGeometry();
        if (ArrangesRootItems(root, rootStyle)) return new[] { LayoutRootElement(root, contentWidth, rootStyle) };
        // When html owns the canvas, body still paints its own background box.
        // This also applies to continuous screen layout before snapshot slicing.
        bool layeredBody = !ReferenceEquals(_surfaceRootElement, root)
            && HasDeclaredCanvasBackground(rootStyle)
            && !rootStyle.ExplicitHeight.HasValue
            && !rootStyle.MaxHeight.HasValue
            && !rootStyle.AspectRatio.HasValue;
        if (string.Equals(root.LocalName, "body", StringComparison.OrdinalIgnoreCase)
            && (_options.UserAgentStyles == HtmlRenderUserAgentStyleMode.Browser || pagedColumnBody || layeredBody
                || (_options.Mode == HtmlRenderMode.Paged && rootStyle.MaxWidth.HasValue
                    && HasAuthoredRootBoxGeometry(root, rootStyle)))) {
            return new[] { LayoutRootElement(root, contentWidth, rootStyle) };
        }
        if (!RequiresRootBox(root, rootStyle) && (_options.Mode == HtmlRenderMode.Paged || !HasAuthoredRootBoxGeometry(root, rootStyle))) {
            IReadOnlyList<HtmlRenderFlowBlock> children = BuildChildBlocks(root, contentWidth, rootStyle, 0);
            // Overflowing top-level siblings must share one positioned paint
            // surface; paginating them separately would move later siblings.
            if (_options.Mode == HtmlRenderMode.Paged
                && (HasSignedFlowAllocation(children)
                    || children.Any(child => child.PagedPaintExtent > child.Height + 0.0001D)
                    || RequiresConstrainedEntryProjectionSurface(children))) {
                return new[] { LayoutRootElement(root, contentWidth, rootStyle) };
            }
            return children;
        }
        return new[] { LayoutRootElement(root, contentWidth, rootStyle) };
    }

    private HtmlRenderFlowBlock LayoutRootElement(
        IElement root,
        double contentWidth,
        HtmlRenderBoxStyle rootStyle,
        IElement? continuationTarget = null,
        int continuationLogicalCharacters = 0,
        PagedFloatBoundary? pageBoundary = null) {
        if (IsAbsoluteDocumentRoot(root)) {
            // The child layout applies margins, border and padding itself.
            // Only the positioned layer's displacement is outside that flow.
            double inset = _absoluteRootPaddingOrigin - rootStyle.MarginTop - rootStyle.BorderTopWidth;
            return LayoutAbsoluteDocumentRoot(root, rootStyle, contentWidth, continuationTarget,
                continuationLogicalCharacters, pageBoundary: pageBoundary?.Shift(inset));
        }
        HtmlRenderBoxStyle resolved = ResolveNormalFlowHorizontalAutoMargins(root, rootStyle, contentWidth);
        return LayoutRootBox(root, contentWidth, resolved, continuationTarget, continuationLogicalCharacters, pageBoundary);
    }

    /// <summary>Whether the content of a grid or flex row body relies on blocks that break and adapt to each page on their own.</summary>
    private bool RequiresSeparateRootBlocks(IElement root) {
        if (HasDescendantPageDirective(root, namedPagesOnly: true)) return true;
        HtmlCssPageGeometry first = _pageRules.ResolveGeometry(1, null, _options);
        for (int page = 2; page <= 3; page++) {
            HtmlCssPageGeometry next = _pageRules.ResolveGeometry(page, null, _options);
            // Viewport units follow the page size and text wraps at the content width; other margins may differ.
            if (Math.Abs(first.Width - next.Width) > 0.0001D || Math.Abs(first.Height - next.Height) > 0.0001D
                || Math.Abs(first.ContentWidth - next.ContentWidth) > 0.0001D) return true;
        }
        return HasGeneratedImageItems(root);
    }

    /// <summary>Whether body, or a <c>display: contents</c> element in it, generates an image. Container items have none.</summary>
    private bool HasGeneratedImageItems(IElement root) {
        var parents = new Stack<IElement>();
        parents.Push(root);
        while (parents.Count > 0) {
            IElement parent = parents.Pop();
            if (new[] { HtmlPseudoElementKind.Before, HtmlPseudoElementKind.After }.Any(kind =>
                _generatedContent.TryGetContent(parent, kind, out HtmlGeneratedContent generated)
                && generated.Fragments.Any(fragment => fragment.Kind == HtmlGeneratedContentFragmentKind.Image))) return true;
            foreach (IElement child in parent.Children) {
                CheckCancellation();
                if (_computedStyles.Elements.TryGetValue(child, out HtmlComputedStyle? computed)
                    && computed.GetValue("display").Trim().Equals("contents", StringComparison.OrdinalIgnoreCase)) parents.Push(child);
            }
        }
        return false;
    }

    private bool HasDescendantPageDirective(IElement root, bool namedPagesOnly = false) {
        bool HasDirective(HtmlComputedStyle computed) => IsPageDirective(computed.GetValue("page"), namedPage: true)
            || !namedPagesOnly && (IsPageDirective(computed.GetValue("break-before"))
                || IsPageDirective(computed.GetValue("page-break-before"))
                || IsPageDirective(computed.GetValue("break-after"))
                || IsPageDirective(computed.GetValue("page-break-after")));
        bool HasGeneratedDirective(IElement element) => _computedStyles.HasPseudoElements
            && new[] { HtmlPseudoElementKind.Before, HtmlPseudoElementKind.After }.Any(kind =>
                _generatedContent.TryGetContent(element, kind, out _)
                && _computedStyles.TryGetPseudoStyle(element, kind, out HtmlComputedStyle computed) && HasDirective(computed));
        if (HasGeneratedDirective(root)) return true;
        foreach (IElement element in root.QuerySelectorAll("*")) {
            CheckCancellation();
            if (_computedStyles.Elements.TryGetValue(element, out HtmlComputedStyle? computed) && HasDirective(computed)
                || HasGeneratedDirective(element)) return true;
        }
        return false;
    }

    private static bool IsPageDirective(string value, bool namedPage = false) =>
        namedPage ? !string.IsNullOrWhiteSpace(value) && !string.Equals(value, "auto", StringComparison.OrdinalIgnoreCase)
            : value.Trim().ToLowerInvariant() is "page" or "always" or "left" or "right" or "recto" or "verso";

    private bool HasAuthoredRootBoxGeometry(IElement root, HtmlRenderBoxStyle style) {
        bool effectiveGeometry = style.ExplicitWidth.HasValue
        || style.ExplicitHeight.HasValue
        || style.MinWidth.HasValue
        || style.MaxWidth.HasValue
        || style.MinHeight.HasValue
        || style.MaxHeight.HasValue
        || Math.Abs(style.MarginLeft) > 0.0001D
        || Math.Abs(style.MarginTop) > 0.0001D
        || Math.Abs(style.MarginRight) > 0.0001D
        || Math.Abs(style.MarginBottom) > 0.0001D
        || style.HorizontalInsets > 0.0001D
        || style.VerticalInsets > 0.0001D;
        if (!effectiveGeometry) return false;

        return new[] {
            "width", "height", "min-width", "max-width", "min-height", "max-height",
            "margin", "margin-left", "margin-top", "margin-right", "margin-bottom",
            "padding", "padding-left", "padding-top", "padding-right", "padding-bottom",
            "border", "border-width", "border-left-width", "border-top-width",
            "border-right-width", "border-bottom-width"
        }.Any(property => _styleResolver.IsPropertySpecified(root, property));
    }

    private string QualifyDestination(string name) => _options.NamedDestinationPrefix +
        (_options.IsPublicationSection ? HtmlRenderOptions.PublicationFragmentPrefix : string.Empty) + name;

    private string QualifyDocumentStart() => _options.IsPublicationSection
        ? _options.NamedDestinationPrefix + HtmlRenderOptions.PublicationStartAnchor : QualifyDestination("top");

    private IReadOnlyList<HtmlRenderFlowBlock> AddDocumentTopDestination(
        IReadOnlyList<HtmlRenderFlowBlock> blocks,
        double contentWidth) {
        if (!_namedDestinationIds.Contains("top")) return blocks;
        var destination = new HtmlRenderNamedDestination(QualifyDocumentStart(), 0D, 0D, 0, "document:top-anchor");
        if (blocks.Count == 0) {
            return new[] {
                new HtmlRenderFlowBlock(
                    contentWidth,
                    0.01D,
                    new HtmlRenderVisual[] { destination },
                    HtmlPageBreakTarget.None,
                    HtmlPageBreakTarget.None,
                    false,
                    "document:top-anchor")
            };
        }

        var result = blocks.ToList();
        HtmlRenderFlowBlock first = result[0];
        result[0] = first.WithVisuals(new HtmlRenderVisual[] { destination }
            .Concat(first.Visuals.Select((visual, index) => visual.Translate(0D, 0D, index + 1))));
        return result;
    }

    private IReadOnlyDictionary<string, int> ResolveTargetPages(HtmlRenderDocument rendered) {
        var targetPages = new Dictionary<string, int>(StringComparer.Ordinal);
        foreach (string id in _generatedContent.TargetPageIds) {
            if (!_namedDestinationTargets.TryGetValue(id, out IElement? target)) continue;
            string targetSource = HtmlRenderStyleResolver.DescribeSource(target);
            string anchorSource = HtmlRenderStyleResolver.DescribeSource(target) + ":target-page-anchor";
            foreach (HtmlRenderPage page in rendered.Pages) {
                if (!ContainsVisualSource(page.Scene, targetSource)) continue;
                targetPages[id] = page.PageNumber;
                break;
            }
            if (targetPages.ContainsKey(id)) continue;
            foreach (HtmlRenderPage page in rendered.Pages) {
                if (!ContainsVisualSource(page.Scene, anchorSource)) continue;
                targetPages[id] = page.PageNumber;
                break;
            }
        }
        return targetPages;
    }

    private static bool ContainsVisualSource(IEnumerable<HtmlRenderVisual> visuals, string source) {
        foreach (HtmlRenderVisual visual in visuals) {
            if (string.Equals(visual.Source, source, StringComparison.Ordinal)) return true;
            IEnumerable<HtmlRenderVisual>? children = visual is HtmlRenderSemanticGroup semantic ? semantic.Visuals
                : visual is HtmlRenderLogicalTextGroup logical ? logical.Visuals
                : visual is HtmlRenderClipGroup clip ? clip.Visuals
                : visual is HtmlRenderPathClipGroup pathClip ? pathClip.Visuals
                : visual is HtmlRenderEffectGroup effect ? effect.Visuals
                : visual is HtmlRenderLayoutRegion region ? region.Visuals
                : visual is HtmlRenderFormField form ? form.Visuals
                : null;
            if (children != null && ContainsVisualSource(children, source)) return true;
        }
        return false;
    }

    private static bool SamePageGeometry(HtmlCssPageGeometry left, HtmlCssPageGeometry right) =>
        Math.Abs(left.Width - right.Width) <= 0.0001D
        && Math.Abs(left.Height - right.Height) <= 0.0001D
        && Math.Abs(left.Margins.Left - right.Margins.Left) <= 0.0001D
        && Math.Abs(left.Margins.Top - right.Margins.Top) <= 0.0001D
        && Math.Abs(left.Margins.Right - right.Margins.Right) <= 0.0001D
        && Math.Abs(left.Margins.Bottom - right.Margins.Bottom) <= 0.0001D;

    private void ResetLayoutPassState() {
        _verticalContentWidths.Clear();
        _verticalMeasurements.Clear();
        _verticalCellWidths.Clear();
        _verticalFlowWidths.Clear();
        _verticalTextSources.Clear();
        // Images masked during a discarded pass do not count towards the allowance of the document.
        _effectPixels = 0D;
        _rowsWithLostFragmentation.Clear();
        _rowsIgnoringBreaks.Clear();
        ResetColumnPagination();
        ResetParallelTablePagination();
        ResetConstrainedSourceProjection();
        _pagedRowFlexOwners.Clear();
        _pagedRowFlexEligibleElements.Clear();
        _pagedRowFlexEligibleOwners.Clear();
        _pagedRowFlexBlocks.Clear();
        _pagedRowFlexLines.Clear();
        _pagedFlexAlignedBlocks.Clear();
        _pagedFlexAlignedInRelayout = false;
        _surfaceRootElement = null;
        _surfaceRootStyle = null;
        _nestedSurfaceRight = _nestedSurfaceBottom = 0D;
        _viewportOverflowElement = null;
        _viewportOverflowStyle = null;
        _paintOrder = 0;
        _positionedSourceOrder = 0;
        _nextLogicalTextOrder = _initialLogicalTextOrder;
        _nextSemanticNodeId = _initialSemanticNodeId;
        // Convergence and print fitting remain part of this render operation.
        _fixedPositionedElements.Clear();
        ResetFixedClipPaintBoundaries();
        _rootPositionedElements.Clear();
        _localPositionedElements.Clear();
        _normalFlowPlacements.Clear();
        _positionedContainingRects.Clear();
        _inlineContainingRects.Clear();
        _inlineStaticPositions.Clear();
        _inlineStackingElements.Clear();
        _suppressedEditableLayoutRegionMarkers.Clear();
        _layoutStyles.Clear();
        _columnSpannerContainingOwners.Clear();
        _containsInFlowFloatCache.Clear();
        _inlineFloatOverhangs.Clear();
        _rootStackingPaintOrders.Clear();
        _positionedSourceOrdersByElement.Clear();
        _semanticNodeIds.Clear();
        _flattenedSemanticBoundaries.Clear();
        _footnoteEntries.Clear();
        _pageFloatEntries.Clear();
        _columnEdgeFloatEntries.Clear();
        _bookmarkDefinitions.Clear();
        _runningStringValues.Clear();
        _runningElementSnapshots.Clear();
        _currentPageRunningStringAssignments.Clear();
        _nextRunningElementSnapshotId = 0;
        _currentRunningStringPage = null;
        _formFieldNames.Clear();
        _formFieldNamesByElement.Clear();
        _radioFieldNames.Clear();
        _registeredFixedElements.Clear();
        _registeredAbsoluteElements.Clear();
        _reportedPositionStaticAnchorFallbacks.Clear();
        _reportedParallelTableRepeats.Clear();
        _suppressedParallelTableRepeats.Clear();
        _tablesRepeatedInsideEffects.Clear();
        ResetBoxDecorations();
        _activeSubgridOwner = null;
        _activeSubgridColumnSizes = null;
        _activeSubgridColumnLineNames = null;
        _activeSubgridColumnGap = 0D;
        _activeSubgridRowSizes = null;
        _activeSubgridRowLineNames = null;
        _activeSubgridRowLineCount = null;
        _activeSubgridRowGap = 0D;
    }

    private void CheckCancellation() => _cancellationToken.ThrowIfCancellationRequested();

    private int GetSemanticNodeId(IElement element) {
        if (_semanticNodeIds.TryGetValue(element, out int nodeId)) return nodeId;
        nodeId = ++_nextSemanticNodeId;
        _semanticNodeIds[element] = nodeId;
        return nodeId;
    }

    private int GetDocumentOrder(IElement element) =>
        _documentOrderByElement.TryGetValue(element, out int order) ? order : int.MaxValue;

    private HtmlRenderDocument RenderContinuous(IReadOnlyList<HtmlRenderFlowBlock> blocks) {
        double viewportWidth = _options.ViewportWidth;
        double width = viewportWidth;
        double y = _options.Margins.Top;
        var placements = new List<FlowPaintLayer>(blocks.Count);
        foreach (HtmlRenderFlowBlock block in blocks) {
            CheckCancellation();
            placements.Add(new FlowPaintLayer(block, _options.Margins.Left, y, placements.Count));
            y += block.NormalFlowAdvance;
        }

        if (!_options.ClipContinuousSurfaceToViewport) {
            double maximumRight = placements.Count == 0
                ? width
                : placements.Max(placement => placement.X + Math.Max(MaximumScrollRight(placement.Block.Visuals),
                    ReferenceEquals(placement.Block.OwnerElement, _surfaceRootElement)
                        && _surfaceRootStyle != null && HasDeclaredCanvasBackground(_surfaceRootStyle)
                        ? placement.Block.Width : 0D));
            width = Math.Max(width, Math.Max(maximumRight, _options.Margins.Left + _nestedSurfaceRight));
        }

        double height = y + _options.Margins.Bottom;
        if (_options.ClipContinuousSurfaceToViewport) {
            height = _options.ViewportHeight ?? throw new InvalidOperationException("A bounded viewport requires an explicit height.");
        } else {
            height = Math.Max(height, _options.Margins.Top + _nestedSurfaceBottom + _options.Margins.Bottom);
            // A negative margin can move the final flow cursor above an earlier
            // painted tail. Size the full-page surface from that retained paint
            // as well, respecting the same clipping owner as positioned content.
            foreach (FlowPaintLayer placement in placements) {
                CheckCancellation();
                height = Math.Max(height, placement.Y
                    + MaximumScrollBottom(placement.Block.Visuals) + _options.Margins.Bottom);
            }
            if (_options.ViewportHeight.HasValue)
                height = Math.Max(height, _options.ViewportHeight.Value);
        }
        height = Math.Max(1D, height);
        double viewportHeight = _options.ViewportHeight ?? height;
        double rootContainingWidth = Math.Max(1D, viewportWidth - _options.Margins.Left - _options.Margins.Right);
        double rootContainingHeight = Math.Max(1D, viewportHeight - _options.Margins.Top - _options.Margins.Bottom);
        if (!_options.ClipContinuousSurfaceToViewport) {
            ExpandContinuousSurfaceForRootPositionedContent(
                ref width,
                ref height,
                rootContainingWidth,
                rootContainingHeight);
        }
        ValidateSurface(width, height);

        List<HtmlRenderVisual> visuals = CreatePageVisuals(width, height);
        PrepareGlobalPositionedRequests(includeRoot: true, viewportWidth, viewportHeight, rootContainingWidth, rootContainingHeight);
        BuildRootStackingPaintOrders(blocks);
        AppendGlobalPositionedRequests(visuals, includeRoot: true, viewportWidth, viewportHeight, rootContainingWidth, rootContainingHeight, PositionedPaintBand.Negative);
        foreach (FlowPaintLayer placement in placements) {
            CheckCancellation();
            AddTranslatedVisuals(visuals, placement.Block.Visuals, placement.X, placement.Y, placement.Block);
        }
        AppendGlobalPositionedRequests(visuals, includeRoot: true, viewportWidth, viewportHeight, rootContainingWidth, rootContainingHeight, PositionedPaintBand.NonNegative);
        ApplyFixedAncestorLegacyClips(visuals);
        ApplyViewportOverflow(visuals, width, height);
        var page = new HtmlRenderPage(1, width, height, OrderPageFloatPaint(visuals), fonts: _fonts);
        return new HtmlRenderDocument(HtmlRenderMode.Continuous, CompleteBoxDecorations(ProjectPaintEffects(new[] { page })), _diagnostics, _fonts, _metadata, _bookmarkDefinitions);
    }

    private void ExpandContinuousSurfaceForRootPositionedContent(
        ref double width,
        ref double height,
        double containingWidth,
        double containingHeight) {
        foreach (PositionedElementRequest request in _rootPositionedElements) {
            PositionedLayer layer = request.Resolve(this, containingWidth, containingHeight);
            double paintedWidth = Math.Max(layer.Block.Width, MaximumScrollRight(layer.Block.Visuals));
            double paintedHeight = Math.Max(layer.Block.Height, MaximumScrollBottom(layer.Block.Visuals));
            double candidateWidth = Math.Max(width, _options.Margins.Left + layer.X + paintedWidth);
            if (CanRepresentSurface(candidateWidth, height)) width = candidateWidth;
            double candidateHeight = Math.Max(height, _options.Margins.Top + layer.Y + paintedHeight);
            if (CanRepresentSurface(width, candidateHeight)) height = candidateHeight;
        }
    }

    private static double MaximumScrollRight(IReadOnlyList<HtmlRenderVisual> visuals) {
        double maximum = 0D;
        // Scene owners already expose indexed lists; avoid boxing an enumerator
        // for every nested group on every printed fragment.
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            // Semantic owners do not create a CSS box or painted overflow.
            bool paintOnlyBounds = visual is HtmlRenderPathClipGroup || visual is HtmlRenderEffectGroup
                || visual is HtmlRenderSemanticGroup;
            double right = paintOnlyBounds ? 0D : visual.X + visual.Width;
            IReadOnlyList<HtmlRenderVisual>? children = visual switch {
                HtmlRenderClipGroup clip when !clip.ClipHorizontal => clip.Visuals,
                HtmlRenderPathClipGroup pathClip => pathClip.Visuals,
                HtmlRenderEffectGroup effect => effect.Visuals,
                HtmlRenderSemanticGroup semantic => semantic.Visuals,
                HtmlRenderLogicalTextGroup logical => logical.Visuals,
                HtmlRenderLayoutRegion region => region.Visuals,
                HtmlRenderFormField form => form.Visuals,
                _ => null
            };
            if (children != null) right = Math.Max(right, MaximumScrollRight(children));
            maximum = Math.Max(maximum, right);
        }
        return maximum;
    }

    private static double MaximumScrollBottom(IReadOnlyList<HtmlRenderVisual> visuals) {
        double maximum = 0D;
        // Scene owners already expose indexed lists; avoid boxing an enumerator
        // for every nested group on every printed fragment.
        for (int index = 0; index < visuals.Count; index++) {
            maximum = Math.Max(maximum, ScrollBottom(visuals[index]));
        }
        return maximum;
    }

    private static double ScrollBottom(HtmlRenderVisual visual) {
        bool paintOnlyBounds = visual is HtmlRenderPathClipGroup || visual is HtmlRenderEffectGroup;
        double bottom = paintOnlyBounds ? 0D : visual.Y + visual.Height;
        if (visual is HtmlRenderClipGroup { ClipVertical: true }) return bottom;
        if (ChildScrollBottom(visual) is not double childBottom) return bottom;
        if (visual is HtmlRenderEffectGroup effect && TryGetVerticalPaintTranslation(effect.Transform, out double translation)) {
            childBottom += translation;
        }
        return Math.Max(bottom, childBottom);
    }

    /// <summary>
    /// <see cref="MaximumScrollBottom"/> of a container's children, or null for a leaf. A container's subtree is
    /// immutable, so every printed fragment that asks reuses the first walk instead of revisiting the subtree.
    /// </summary>
    private static double? ChildScrollBottom(HtmlRenderVisual visual) {
        IReadOnlyList<HtmlRenderVisual>? children = visual switch {
            HtmlRenderClipGroup clip => clip.Visuals,
            HtmlRenderPathClipGroup pathClip => pathClip.Visuals,
            HtmlRenderEffectGroup effect => effect.Visuals,
            HtmlRenderSemanticGroup => null,
            HtmlRenderLogicalTextGroup logical => logical.Visuals,
            HtmlRenderLayoutRegion region => region.Visuals,
            HtmlRenderFormField form => form.Visuals,
            _ => null
        };
        if (children == null && visual is not HtmlRenderSemanticGroup) return null;
        if (visual.CachedChildScrollBottom is double cached) return cached;
        double childBottom = visual is HtmlRenderSemanticGroup semantic
            ? TryMaximumPendingScrollBottom(semantic, out double pendingBottom) ? pendingBottom : MaximumScrollBottom(semantic.Visuals)
            : MaximumScrollBottom(children!);
        visual.CachedChildScrollBottom = childBottom;
        return childBottom;
    }

    /// <summary>
    /// The scroll bottom a group's children would give once its pending translation is applied, read from the
    /// untranslated children instead of copying them. Each child's position is moved by the same additions, in
    /// the same order, as its translated copy, so the answer is exactly the one the copies give. Kinds that
    /// translate differently or carry paint-only bounds return false, and the caller reads the copies.
    /// </summary>
    private static bool TryMaximumPendingScrollBottom(HtmlRenderSemanticGroup group, out double maximum) {
        maximum = 0D;
        return group.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> source, out HtmlRenderOffset[] offsets)
            && TryMaximumTranslatedScrollBottom(source, offsets, out maximum);
    }

    private static bool TryMaximumTranslatedScrollBottom(IReadOnlyList<HtmlRenderVisual> visuals,
        HtmlRenderOffset[] offsets, out double maximum) {
        maximum = 0D;
        for (int index = 0; index < visuals.Count; index++) {
            HtmlRenderVisual visual = visuals[index];
            double y = visual.Y;
            if (visual is HtmlRenderText text) {
                // A text copy skips a step that neither moves nor renumbers it.
                bool copied = false;
                foreach (HtmlRenderOffset offset in offsets) {
                    if (offset.IsZero && (copied ? index : text.PaintOrder) == index) continue;
                    copied = true;
                    y += offset.Y;
                }
            } else if (visual is HtmlRenderShape or HtmlRenderLayoutBox or HtmlRenderBorderLines or HtmlRenderSemanticGroup) {
                foreach (HtmlRenderOffset offset in offsets) y += offset.Y;
            } else {
                return false;
            }
            double bottom = y + visual.Height;
            if (visual is HtmlRenderSemanticGroup child) {
                IReadOnlyList<HtmlRenderVisual> children;
                HtmlRenderOffset[] childOffsets;
                if (child.TryGetPendingTranslation(out IReadOnlyList<HtmlRenderVisual> childSource, out HtmlRenderOffset[] own)) {
                    children = childSource;
                    childOffsets = HtmlRenderOffset.Append(own, offsets);
                } else {
                    children = child.Visuals;
                    childOffsets = offsets;
                }
                if (!TryMaximumTranslatedScrollBottom(children, childOffsets, out double childBottom)) return false;
                bottom = Math.Max(bottom, childBottom);
            }
            maximum = Math.Max(maximum, bottom);
        }
        return true;
    }

    private static bool TryGetVerticalPaintTranslation(OfficeTransform transform, out double translation) {
        translation = transform.OffsetY;
        return Math.Abs(transform.M12) < 0.000001D && Math.Abs(transform.M22 - 1D) < 0.000001D;
    }

    private HtmlRenderFlowBlock RelayoutTopLevelBlockForPage(HtmlRenderFlowBlock block, HtmlCssPageGeometry geometry) {
        if (!RequiresPageRelayout(block, geometry)) return block;
        if (block.OwnerElement == null) {
            ReportPageContinuationReflowPending(block, geometry);
            return block;
        }
        if (ReferenceEquals(block.OwnerElement, _document.DocumentElement) && _registeredAbsoluteElements.Contains(block.OwnerElement)) {
            return LayoutAbsoluteDocumentRoot(block.OwnerElement, ResolveRootStyle(block.OwnerElement, geometry.ContentWidth), geometry.ContentWidth);
        }
        IElement root = _document.Body ?? _document.DocumentElement ?? block.OwnerElement;
        if (ReferenceEquals(block.OwnerElement, root)) {
            HtmlRenderBoxStyle bodyStyle = ResolveRootStyle(root, geometry.ContentWidth);
            return LayoutRootElement(root, geometry.ContentWidth, bodyStyle);
        }
        if (!ReferenceEquals(block.OwnerElement.ParentElement, root)) {
            ReportPageContinuationReflowPending(block, geometry);
            return block;
        }
        HtmlRenderBoxStyle rootStyle = ResolveRootStyle(root, geometry.ContentWidth);
        HtmlRenderBoxStyle style = ResolveTopLevelBlockStyle(block.OwnerElement, geometry.ContentWidth, rootStyle);
        HtmlRenderFlowBlock reflowed = LayoutElement(block.OwnerElement, geometry.ContentWidth, style, rootStyle, 1);
        // The margin that the block shares with the one before it was already taken off.
        return block.LeadingFlowAdjustment > 0D && block.HasCollapsibleMargins && reflowed.HasCollapsibleMargins
            ? reflowed.AdjustLeadingFlowSpace(block.LeadingFlowAdjustment - reflowed.LeadingFlowAdjustment) : reflowed;
    }

    private bool RequiresPageRelayout(HtmlRenderFlowBlock block, HtmlCssPageGeometry geometry) =>
        !IsGeometryIndependentAssignmentMarker(block)
        && (Math.Abs(block.Width - geometry.ContentWidth) > 0.0001D
        || !MatchesCssViewport(block, geometry));

    private bool MatchesCssViewport(HtmlRenderFlowBlock block, HtmlCssPageGeometry geometry) =>
        Math.Abs(block.LayoutViewportWidth - (UsesPageAreaViewport ? geometry.ContentWidth : geometry.Width)) <= 0.0001D
        && Math.Abs(block.LayoutViewportHeight - (UsesPageAreaViewport ? PageAreaViewportHeight(geometry) : geometry.Height)) <= 0.0001D;

    private static bool IsGeometryIndependentAssignmentMarker(HtmlRenderFlowBlock block) =>
        block.Height <= 0.0001D
        && block.Visuals.Count == 0
        && block.RunningStringAssignments.Count > 0;

    private void ReportPageContinuationReflowPending(HtmlRenderFlowBlock block, HtmlCssPageGeometry geometry) {
        string key = block.Source
            + "|" + geometry.ContentWidth.ToString("R", System.Globalization.CultureInfo.InvariantCulture)
            + "|" + geometry.Width.ToString("R", System.Globalization.CultureInfo.InvariantCulture)
            + "|" + geometry.Height.ToString("R", System.Globalization.CultureInfo.InvariantCulture);
        if (!_reportedPageContinuationReflow.Add(key)) return;
        _diagnostics.Add(
            ComponentName,
            HtmlRenderDiagnosticCodes.PagePseudoGeometryPending,
            "A fragment crossing into a page with different geometry retained its source-page layout.",
            OfficeDiagnosticSeverity.Warning,
            block.Source,
            "target-content-width=" + geometry.ContentWidth.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture));
    }

    private static HtmlInlineBreakProgress? ResolveInlineContinuationProgress(HtmlRenderFlowBlock block, double fragmentEnd) {
        if (!block.SupportsInlineContinuationReflow) return null;
        HtmlInlineBreakProgress? selected = null;
        foreach (HtmlInlineBreakProgress item in HtmlRenderFragmentIndex.InlineBreakProgress(block, fragmentEnd)) {
            if (!item.IsBlockExit && !item.IsFlexGap && item.OwnerElement != null && Math.Abs(item.Offset - fragmentEnd) <= 0.0001D) selected = item;
        }
        return selected;
    }

    private bool TryRelayoutInlineContinuation(
        HtmlRenderFlowBlock source,
        HtmlCssPageGeometry geometry,
        HtmlInlineBreakProgress continuation,
        double consumedHeight,
        out HtmlRenderFlowBlock reflowed) {
        reflowed = source;
        if (source.OwnerElement == null || continuation.OwnerElement == null) return false;
        if (ReferenceEquals(source.OwnerElement, _document.DocumentElement) && _registeredAbsoluteElements.Contains(source.OwnerElement)
            && ContainsElementOrSelf(source.OwnerElement, continuation.OwnerElement)) {
            reflowed = LayoutAbsoluteDocumentRoot(source.OwnerElement, ResolveRootStyle(source.OwnerElement, geometry.ContentWidth),
                geometry.ContentWidth, continuation.OwnerElement, continuation.LogicalCharacters, consumedHeight);
            return true;
        }
        IElement root = _document.Body ?? _document.DocumentElement ?? source.OwnerElement;
        if (ReferenceEquals(source.OwnerElement, root) && ContainsElementOrSelf(root, continuation.OwnerElement)) {
            HtmlRenderBoxStyle bodyStyle = ResolveRootStyle(root, geometry.ContentWidth);
            reflowed = LayoutRootElement(root, geometry.ContentWidth, bodyStyle,
                continuation.OwnerElement, continuation.LogicalCharacters);
            return true;
        }
        if (!ReferenceEquals(source.OwnerElement.ParentElement, root)) return false;
        if (!ContainsElementOrSelf(source.OwnerElement, continuation.OwnerElement)) return false;
        HtmlRenderBoxStyle rootStyle = ResolveRootStyle(root, geometry.ContentWidth);
        HtmlRenderBoxStyle style = _styleResolver.Resolve(source.OwnerElement, geometry.ContentWidth, rootStyle);
        reflowed = LayoutElement(
            source.OwnerElement,
            geometry.ContentWidth,
            style,
            rootStyle,
            1,
            continuation.OwnerElement,
            continuation.LogicalCharacters);
        return true;
    }

    private List<HtmlRenderVisual> CreatePageVisuals(double width, double height, HtmlCssPageGeometry? pageGeometry = null) {
        if (_options.FlowPlacement != null) return new List<HtmlRenderVisual>();
        var visuals = new List<HtmlRenderVisual> { CreatePageBackground(width, height) };
        OfficeColor? pageBackgroundColor = pageGeometry?.BackgroundColor;
        double backgroundInset = pageGeometry?.PrintProduction?.MarkArea ?? 0D;
        double backgroundWidth = Math.Max(0D, width - backgroundInset * 2D);
        double backgroundHeight = Math.Max(0D, height - backgroundInset * 2D);
        bool paintsPageBackground = pageBackgroundColor.HasValue && pageBackgroundColor.Value.A > 0;
        if (paintsPageBackground && backgroundWidth > 0D && backgroundHeight > 0D) {
            OfficeShape pageBackground = OfficeShape.Rectangle(backgroundWidth, backgroundHeight);
            pageBackground.FillColor = pageBackgroundColor;
            pageBackground.StrokeWidth = 0D;
            visuals.Add(new HtmlRenderShape(
                pageBackground,
                backgroundInset,
                backgroundInset,
                int.MinValue + 1,
                source: "@page background"));
        }
        visuals.AddRange(CreateRootBackground(backgroundInset, backgroundInset, backgroundWidth, backgroundHeight,
            int.MinValue + (paintsPageBackground ? 2 : 1)));
        return visuals;
    }

    /// <summary>Paints the background that the document root spreads over its canvas.</summary>
    private List<HtmlRenderVisual> CreateRootBackground(double x, double y, double width, double height, int firstPaintOrder) {
        var visuals = new List<HtmlRenderVisual>();
        if (_surfaceRootElement == null || _surfaceRootStyle == null || !_surfaceRootStyle.PaintVisible || _surfaceRootStyle.Display == "none") return visuals;

        var rootBackground = new List<HtmlRenderVisual>();
        AddBoxBackground(
            rootBackground,
            _surfaceRootStyle,
            x,
            y,
            width,
            height,
            default,
            _surfaceRootElement,
            HtmlRenderStyleResolver.DescribeSource(_surfaceRootElement),
            "render-root-background");
        for (int index = 0; index < rootBackground.Count; index++) {
            visuals.Add(rootBackground[index].Translate(0D, 0D, firstPaintOrder + index));
        }

        return visuals;
    }

    private void ApplyBreakBefore(
        HtmlPageBreakTarget target,
        ICollection<HtmlRenderPage> pages,
        ref List<HtmlRenderVisual> visuals,
        ref double y,
        ref HtmlCssPageGeometry geometry,
        string? pageName) {
        if (y > ResolvePageBodyTop(pages.Count + 1, geometry) + 0.0001D) {
            CommitPage(pages, visuals, geometry, pageName);
            geometry = _pageRules.ResolveGeometry(pages.Count + 1, pageName, _options);
            SetActivePageGeometry(geometry);
            ValidateSurface(geometry.Width, geometry.Height);
            visuals = CreatePageVisuals(geometry.Width, geometry.Height, geometry);
            y = ResolvePageBodyTop(pages.Count + 1, geometry);
        }

        EnsurePageSide(target, pages, ref visuals, ref y, ref geometry, pageName);
    }

    private void EnsurePageSide(
        HtmlPageBreakTarget target,
        ICollection<HtmlRenderPage> pages,
        ref List<HtmlRenderVisual> visuals,
        ref double y,
        ref HtmlCssPageGeometry geometry,
        string? pageName) {
        if (target != HtmlPageBreakTarget.Left && target != HtmlPageBreakTarget.Right) return;
        // The host decides which side its pages are on.
        if (_options.FlowPlacement != null) return;
        int nextPageNumber = pages.Count + 1 + _options.PageNumberOffset;
        bool nextIsRight = nextPageNumber % 2 != 0;
        bool targetIsRight = target == HtmlPageBreakTarget.Right;
        if (nextIsRight == targetIsRight) return;
        CommitPage(pages, visuals, geometry, pageName);
        geometry = _pageRules.ResolveGeometry(pages.Count + 1, pageName, _options);
        SetActivePageGeometry(geometry);
        ValidateSurface(geometry.Width, geometry.Height);
        visuals = CreatePageVisuals(geometry.Width, geometry.Height, geometry);
        y = ResolvePageBodyTop(pages.Count + 1, geometry);
    }

    private HtmlRenderShape CreatePageBackground(double width, double height) {
        OfficeShape background = OfficeShape.Rectangle(width, height);
        background.FillColor = _options.BackgroundColor;
        background.StrokeWidth = 0D;
        return new HtmlRenderShape(background, 0D, 0D, int.MinValue, source: "render-surface");
    }

    private static bool HasDeclaredCanvasBackground(HtmlRenderBoxStyle style) =>
        style.BackgroundColor.HasValue && style.BackgroundColor.Value.A > 0
        || style.HasDeclaredBackgroundImage;

    private void CommitPage(
        ICollection<HtmlRenderPage> pages,
        List<HtmlRenderVisual> visuals,
        HtmlCssPageGeometry geometry,
        string? pageName) {
        if (pages.Count >= _options.MaxPages) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxPages", _options.MaxPages, message: "HTML rendering exceeded the configured maximum page count.");
        }

        double width = geometry.Width;
        double height = geometry.Height;
        bool includeRoot = pages.Count == 0;
        double contentWidth = geometry.ContentWidth;
        double contentHeight = ResolvePageBodyContentHeight(pages.Count + 1, geometry);
        AddPageFloatVisuals(visuals, pages.Count + 1, geometry);
        AddFootnoteVisuals(visuals, pages.Count + 1, geometry);
        PrepareGlobalPositionedRequests(includeRoot, width, height, contentWidth, contentHeight);
        AppendGlobalPositionedRequests(visuals, includeRoot, width, height, contentWidth, contentHeight, PositionedPaintBand.Negative);
        AppendGlobalPositionedRequests(visuals, includeRoot, width, height, contentWidth, contentHeight, PositionedPaintBand.NonNegative);
        CollectGlobalPositionedRunningStringAssignments(
            _currentPageRunningStringAssignments,
            includeRoot,
            width,
            height,
            contentWidth,
            contentHeight);
        if (_currentRunningStringPage != null) {
            foreach (HtmlCssRunningStringAssignment assignment in _currentPageRunningStringAssignments.OrderBy(item => item.OrderOffset)) {
                _currentRunningStringPage.Assign(assignment, _runningStringValues);
            }
        }
        ApplyFixedAncestorLegacyClips(visuals);
        ApplyViewportOverflow(visuals, width, height);
        AddPrintProductionMarks(visuals, geometry);
        pages.Add(new HtmlRenderPage(pages.Count + 1, width, height, OrderPageFloatPaint(visuals), pageName, _fonts, _currentRunningStringPage, geometry.Margins, geometry.PrintProduction));
        _currentPageRunningStringAssignments.Clear();
        _currentRunningStringPage = new HtmlCssRunningStringPageContext(_runningStringValues);
    }

    private void AddPrintProductionMarks(List<HtmlRenderVisual> visuals, HtmlCssPageGeometry geometry) {
        HtmlRenderPrintProductionSettings? production = geometry.PrintProduction;
        if (production == null || production.Marks == HtmlRenderPrintMarks.None) return;

        double trimInset = production.TrimInset;
        double trimRight = geometry.Width - trimInset;
        double trimBottom = geometry.Height - trimInset;
        // Marks have physical dimensions. Compensate for the PDF adapter's final
        // canvas reduction so their size and stroke remain unchanged on paper.
        double markScale = _options.PrintFitScale is double fitScale ? 1D / fitScale : 1D;
        double markGap = 4D * markScale;
        double markLength = 12D * markScale;
        void AddLine(double x1, double y1, double x2, double y2, string suffix) {
            double width = Math.Max(0.0001D, x2 - x1);
            double height = Math.Max(0.0001D, y2 - y1);
            OfficeShape line = OfficeShape.Line(0D, 0D, width, height);
            line.FillColor = null;
            line.StrokeColor = OfficeColor.Black;
            line.StrokeWidth = 0.6666666667D * markScale;
            visuals.Add(new HtmlRenderShape(line, x1, y1, _paintOrder++, source: "@page marks:" + suffix));
        }

        if ((production.Marks & HtmlRenderPrintMarks.Crop) != 0) {
            AddLine(trimInset - markGap - markLength, trimInset, trimInset - markGap, trimInset, "crop-top-left-h");
            AddLine(trimInset, trimInset - markGap - markLength, trimInset, trimInset - markGap, "crop-top-left-v");
            AddLine(trimRight + markGap, trimInset, trimRight + markGap + markLength, trimInset, "crop-top-right-h");
            AddLine(trimRight, trimInset - markGap - markLength, trimRight, trimInset - markGap, "crop-top-right-v");
            AddLine(trimInset - markGap - markLength, trimBottom, trimInset - markGap, trimBottom, "crop-bottom-left-h");
            AddLine(trimInset, trimBottom + markGap, trimInset, trimBottom + markGap + markLength, "crop-bottom-left-v");
            AddLine(trimRight + markGap, trimBottom, trimRight + markGap + markLength, trimBottom, "crop-bottom-right-h");
            AddLine(trimRight, trimBottom + markGap, trimRight, trimBottom + markGap + markLength, "crop-bottom-right-v");
        }

        if ((production.Marks & HtmlRenderPrintMarks.Cross) != 0) {
            double centerX = geometry.Width / 2D;
            double centerY = geometry.Height / 2D;
            double radius = 4D * markScale;
            double topY = production.MarkArea / 2D;
            double bottomY = geometry.Height - topY;
            double leftX = production.MarkArea / 2D;
            double rightX = geometry.Width - leftX;
            AddLine(centerX - radius, topY, centerX + radius, topY, "cross-top-h");
            AddLine(centerX, topY - radius, centerX, topY + radius, "cross-top-v");
            AddLine(centerX - radius, bottomY, centerX + radius, bottomY, "cross-bottom-h");
            AddLine(centerX, bottomY - radius, centerX, bottomY + radius, "cross-bottom-v");
            AddLine(leftX - radius, centerY, leftX + radius, centerY, "cross-left-h");
            AddLine(leftX, centerY - radius, leftX, centerY + radius, "cross-left-v");
            AddLine(rightX - radius, centerY, rightX + radius, centerY, "cross-right-h");
            AddLine(rightX, centerY - radius, rightX, centerY + radius, "cross-right-v");
        }
    }

    private void RecordRunningStringAssignments(HtmlRenderFlowBlock block, double start, double end, double pageOffset) {
        if (_currentRunningStringPage == null || block.RunningStringAssignments.Count == 0) return;
        if (end < start - 0.0001D) return;
        bool finalFragment = end >= block.Height - 0.0001D;
        foreach (HtmlCssRunningStringAssignment assignment in block.RunningStringAssignments) {
            if (assignment.Offset < start - 0.0001D) continue;
            if (assignment.Offset > end + 0.0001D) continue;
            if (!finalFragment && assignment.Offset >= end - 0.0001D) continue;
            _currentPageRunningStringAssignments.Add(assignment.Translate(pageOffset - start));
        }
    }

    private void AddTranslatedVisuals(
        ICollection<HtmlRenderVisual> target,
        IEnumerable<HtmlRenderVisual> source,
        double offsetX,
        double offsetY,
        HtmlRenderFlowBlock? stackingBlock = null) {
        foreach (HtmlRenderVisual visual in source) {
            IEnumerable<HtmlRenderVisual> layers = stackingBlock?.StackingZIndex.HasValue == true
                ? new[] { visual } : EnumerateRootStackingLayers(visual);
            foreach (HtmlRenderVisual layer in layers) {
                int sourceOrder = stackingBlock?.StackingZIndex.HasValue == true
                    ? stackingBlock.StackingSourceOrder : layer.StackingContext?.SourceOrder ?? -1;
                int paintOrder = ResolveRootStackingPaintOrder(sourceOrder, _paintOrder++);
                target.Add(layer.Translate(offsetX, offsetY, paintOrder));
            }
        }
    }

    private void ValidateSurface(double width, double height) {
        if (!CanRepresentSurface(width, height)) {
            // The height fits on its own, so the width is what does not.
            bool wide = height > 0D && CanRepresentSurface(double.Epsilon, height);
            throw new OfficeLimitExceededException(OfficeLimitOwners.Html,
                wide ? nameof(HtmlRenderOptions.MaxSurfaceWidth) : nameof(HtmlRenderOptions.MaxSurfaceHeight),
                wide ? _options.MaxSurfaceWidth : _options.MaxSurfaceHeight,
                message: "HTML rendering exceeded the configured maximum image surface dimensions.");
        }
    }

    private bool CanRepresentSurface(double width, double height) {
        if (width <= 0D || height <= 0D || double.IsNaN(width) || double.IsInfinity(width)
            || double.IsNaN(height) || double.IsInfinity(height)) return false;
        double scale;
        try {
            scale = _options.GetEffectiveScale(width, height);
        } catch (ArgumentOutOfRangeException) {
            // A scale so large that it overflows cannot describe a surface.
            return false;
        }
        double pixelWidth = Math.Ceiling(width * scale);
        double pixelHeight = Math.Ceiling(height * scale);
        return !double.IsNaN(pixelWidth) && !double.IsInfinity(pixelWidth)
            && !double.IsNaN(pixelHeight) && !double.IsInfinity(pixelHeight)
            && pixelWidth <= _options.MaxSurfaceWidth && pixelHeight <= _options.MaxSurfaceHeight;
    }

    private void AddUnsupported(
        string code,
        string message,
        IElement element,
        string? detail = null,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.Approximation) =>
        AddUnsupported(code, message, HtmlRenderStyleResolver.DescribeSource(element), detail, lossKind);

    /// <summary>Reports paint loss for DOM and generated contexts without synthesizing an element.</summary>
    private void AddUnsupported(string code, string message, string source, string? detail = null,
        OfficeConversionLossKind lossKind = OfficeConversionLossKind.Approximation) {
        if (_measuresEffects) return;
        _diagnostics.Add(ComponentName, code, message, OfficeDiagnosticSeverity.Warning, source, detail, lossKind);
    }
}
