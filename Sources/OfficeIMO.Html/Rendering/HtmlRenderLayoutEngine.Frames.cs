using AngleSharp.Dom;
using AngleSharp.Html.Dom;
using OfficeIMO.Drawing;

namespace OfficeIMO.Html;

internal sealed partial class HtmlRenderLayoutEngine {
    private HtmlRenderFlowBlock LayoutFrame(
        IElement element,
        double containingWidth,
        HtmlRenderBoxStyle style) {
        const double intrinsicWidth = 300D;
        const double intrinsicHeight = 150D;
        ReplacedContentSize contentSize = ResolveReplacedContentSize(
            style, intrinsicWidth, intrinsicHeight, hasIntrinsicSize: true);
        double boxWidth = contentSize.Width + style.HorizontalInsets;
        double boxHeight = contentSize.Height + style.VerticalInsets;
        EnsureReplacedBoxSize(boxWidth, boxHeight);

        string source = HtmlRenderStyleResolver.DescribeSource(element);
        var visuals = new List<HtmlRenderVisual>();
        AddBoxPaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        double contentX = style.MarginLeft + style.BorderLeftWidth + style.PaddingLeft;
        double contentY = style.MarginTop + style.BorderTopWidth + style.PaddingTop;
        IReadOnlyList<HtmlRenderVisual> frameVisuals = RenderFrameContent(
            element, contentSize.Width, contentSize.Height, source, out HtmlRenderLayoutEngine? frameEngine,
            out HtmlRenderFrameFonts? frameFonts);
        IReadOnlyList<HtmlRenderVisual> translated = frameVisuals
            .Select((visual, index) => visual.Translate(contentX, contentY, index))
            .ToArray();

        HtmlResolvedBorderRadii outerRadii = ResolveBoxRadii(style, boxWidth, boxHeight, element, source);
        HtmlResolvedBorderRadii contentRadii = outerRadii.Inset(
            style.BorderLeftWidth + style.PaddingLeft,
            style.BorderTopWidth + style.PaddingTop,
            style.BorderRightWidth + style.PaddingRight,
            style.BorderBottomWidth + style.PaddingBottom,
            contentSize.Width,
            contentSize.Height);
        IEnumerable<HtmlRenderVisual> clippedChildren = translated;
        HtmlResolvedBorderRadii normalized = contentRadii.Normalize(contentSize.Width, contentSize.Height);
        if (!normalized.IsZero && translated.Count > 0) {
            clippedChildren = new[] {
                new HtmlRenderPathClipGroup(
                    contentX,
                    contentY,
                    CreateBoxClipPath(contentSize.Width, contentSize.Height, normalized),
                    translated,
                    0,
                    source + ":rounded-content-clip")
            };
        }
        visuals.Add(new HtmlRenderClipGroup(
            contentX,
            contentY,
            contentSize.Width,
            contentSize.Height,
            clipHorizontal: true,
            clipVertical: true,
            clippedChildren,
            visuals.Count,
            source + ":frame-viewport") {
            SemanticSourceOrder = GetSemanticSourceOrder(element),
            SourceOrderScope = new HtmlRenderSourceOrderScope()
        });

        ReportReplacedElementFallbacks(style, element);
        AddBoxOutlinePaint(visuals, style, style.MarginLeft, style.MarginTop, boxWidth, boxHeight, element);
        if (!style.PaintVisible) visuals.Clear();
        else if (frameEngine != null) AcceptEstimatedTextMetrics(frameEngine, frameFonts!);
        double outerHeight = style.MarginTop + boxHeight + style.MarginBottom;
        var block = new HtmlRenderFlowBlock(
            containingWidth,
            outerHeight,
            visuals,
            style.BreakBefore,
            style.BreakAfter,
            style.AvoidBreakInside,
            source,
            pageName: style.PageName);
        // Both block and inline frames enter here. Their child documents use
        // local source coordinates, scoped at the frame's parent DOM position.
        // Explicit roles and artifacts keep their existing caller-owned scope.
        if (style.SemanticArtifact || style.SemanticGroupRoleOverride.HasValue) return block;
        string structureElementKey = "html-element:" + GetSemanticNodeId(element)
            .ToString(System.Globalization.CultureInfo.InvariantCulture);
        return WrapSemanticBlock(block, HtmlRenderSemanticGroupRole.Division, source,
            structureElementKey, GetSemanticSourceOrder(element));
    }

    private IReadOnlyList<HtmlRenderVisual> RenderFrameContent(
        IElement frame,
        double viewportWidth,
        double viewportHeight,
        string source,
        out HtmlRenderLayoutEngine? renderedEngine,
        out HtmlRenderFrameFonts? frameFonts) {
        renderedEngine = null;
        frameFonts = null;
        string? srcdoc = frame.GetAttribute("srcdoc");
        if (string.IsNullOrWhiteSpace(srcdoc)) return Array.Empty<HtmlRenderVisual>();
        if (_options.FrameDepth >= _options.MaxFrameDepth) {
            _diagnostics.Add(
                ComponentName,
                HtmlRenderDiagnosticCodes.FrameDepthLimitExceeded,
                "Nested iframe rendering exceeded the configured frame-depth limit.",
                OfficeDiagnosticSeverity.Error,
                source,
                "limit=" + _options.MaxFrameDepth,
                OfficeConversionLossKind.Omission);
            return Array.Empty<HtmlRenderVisual>();
        }

        _cancellationToken.ThrowIfCancellationRequested();
        // A srcdoc page never renders in quirks mode, and a doctype of its own after this one is ignored.
        IHtmlDocument document = HtmlDocumentParser.ParseDocument("<!DOCTYPE html>" + srcdoc, _cancellationToken);
        HtmlRenderInputGuard.ValidateDocument(document, _options, _cancellationToken);
        var options = _options.Clone();
        options.Mode = HtmlRenderMode.Continuous;
        options.CssMediaContextOverride = _options.MediaContext;
        options.ViewportWidth = Math.Max(0.01D, viewportWidth);
        options.CssMediaWidthOverride = null;
        options.CssMediaHeightOverride = null;
        options.ViewportHeight = Math.Max(0.01D, viewportHeight);
        options.Margins = HtmlRenderMargins.All(0D);
        options.HonorCssPageRules = false;
        options.AutoFitWidePrintRoot = false;
        options.FlowPlacement = null;
        options.PrintFitContentWidth = null;
        options.PrintFitScale = null;
        options.ClipContinuousSurfaceToViewport = false;
        options.BaseUri = HtmlDocumentParser.ResolveEffectiveBaseUri(document, _baseUri);
        options.ResourceResolver = null;
        options.SynchronousResourceResolver = null;
        options.AdditionalStylesheets.Clear();
        options.FrameDepth++;
        options.Validate();

        HtmlCssRuleBlockScanner.ValidateDocument(document, _limits);
        HtmlCssByteBudget cssBudget = HtmlRenderStylesheetApplier.CreateBudget(document, _limits, options);
        HtmlRenderStylesheetApplier.Apply(document, _resources, options, _limits, cssBudget, _diagnostics);
        HtmlCssRuleBlockScanner.ValidateDocument(document, _limits);
        HtmlRenderFontFaceLoader fontFaces = HtmlRenderFontFaceLoader.Read(document, _resources, options, _limits, _diagnostics);
        HtmlCssPageRuleSet pageRules = HtmlCssPageSettingsResolver.Apply(document, options, _diagnostics, _limits, _cancellationToken);
        HtmlComputedStyleSet styles = HtmlComputedStyleEngine.ComputeForRendering(document, options, _limits);
        OfficeFontFaceCollection fonts = fontFaces.Load(document, styles, pageRules: null, _cancellationToken, out HtmlRenderFontFaceUsage fontUsage);
        fonts.AddRange(options.Fonts);
        HtmlRenderSystemFontLoader.Load(document, styles, fonts, options, _resources, _diagnostics, _cancellationToken);
        var engine = new HtmlRenderLayoutEngine(
            document,
            styles,
            options,
            _diagnostics,
            _resources,
            pageRules,
            fonts,
            _limits,
            _nextLogicalTextOrder,
            _nextSemanticNodeId,
            _operationBudget,
            _cancellationToken,
            fontUsage);
        HtmlRenderDocument rendered = engine.Render();
        renderedEngine = engine;
        _nextLogicalTextOrder = engine._nextLogicalTextOrder;
        _nextSemanticNodeId = engine._nextSemanticNodeId;
        // The finished document also holds the fonts of frames inside this one.
        frameFonts = new HtmlRenderFrameFonts(_fonts, _fontUsage, rendered.Fonts, fontUsage);
        _fonts.AddRange(frameFonts.Fonts);
        IReadOnlyList<HtmlRenderVisual> content = ReplaceDescendantFormFieldsForPaintEffect(
            rendered.Pages.SelectMany(page => page.Scene).ToArray(),
            "iframe-content");
        return frameFonts.ChangesNames ? RenameFrameFonts(content, frameFonts, _cancellationToken) : content;
    }

    private static IReadOnlyList<HtmlRenderVisual> RenameFrameFonts(IReadOnlyList<HtmlRenderVisual> visuals, HtmlRenderFrameFonts fonts,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        var renamed = new HtmlRenderVisual[visuals.Count];
        bool changed = false;
        for (int index = 0; index < renamed.Length; index++) {
            HtmlRenderVisual visual = visuals[index];
            renamed[index] = visual;
            if (visual is HtmlRenderText text) {
                string family = fonts.RenameRequest(text.Font.FamilyName);
                if (!string.Equals(family, text.Font.FamilyName, StringComparison.Ordinal)) renamed[index] = text.WithFontFamily(family);
            } else if (visual is HtmlRenderDrawing drawing) {
                renamed[index] = fonts.Rename(drawing, cancellationToken);
            } else if (GetGroupChildren(visual) is { } children) {
                IReadOnlyList<HtmlRenderVisual> renamedChildren = RenameFrameFonts(children, fonts, cancellationToken);
                if (!ReferenceEquals(renamedChildren, children)) renamed[index] = CloneGroupWithChildren(visual, renamedChildren);
                if (renamed[index] is HtmlRenderEffectGroup { Effects: { Mask: { } mask } effects } group
                    && RenameFrameFonts(mask, fonts, cancellationToken) is { } renamedMask && !ReferenceEquals(renamedMask, mask)) {
                    renamed[index] = group.CopyStackingContextTo(new HtmlRenderEffectGroup(group.X, group.Y, group.Width, group.Height, group.Transform,
                        group.Opacity, renamedChildren, group.PaintOrder, group.Source, group.LayoutY, effects with { Mask = renamedMask }).WithTransformedBox(group.TransformedBox));
                }
            }
            changed |= !ReferenceEquals(renamed[index], visual);
        }
        return changed ? renamed : visuals;
    }
}
