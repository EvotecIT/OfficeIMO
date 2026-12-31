using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    // Decides whether a Form is painted as one surface, and which backdrop its members then composite with.
    private bool IsSupportedOrdinaryTransparencyGroup(PdfDictionary form, PdfDictionary? resources, string content,
        PdfPageXObjectInvocation invocation, bool insideKnockoutGroup, out bool overBackdrop, out bool knocksOut) {
        overBackdrop = false;
        knocksOut = false;
        if (ResolveEffectObject(form.Items.TryGetValue("Group", out var groupObject) ? groupObject : null) is not PdfDictionary group ||
            !HasOrdinaryTransparencyGroupDeclaration(group) || !TryReadFormMatrix(form, out _)) return false;
        bool knockout = group.Items.TryGetValue("K", out var knockoutObject) &&
            ResolveEffectObject(knockoutObject) is not PdfNull and not PdfBoolean { Value: false };
        bool isolated = ResolveEffectObject(group.Items.TryGetValue("I", out var isolatedObject) ? isolatedObject : null) is PdfBoolean { Value: true };
        PdfObject? color = group.Items.TryGetValue("CS", out var colorObject) ? ResolveEffectObject(colorObject) : null;
        if (isolated && !knockout && (color is null or PdfNull or PdfName { Name: "DeviceRGB" })) return true;
        // Opaque members with Normal blending hide what they cover, so knocking it out changes nothing.
        knocksOut = knockout && !PaintsOnlyWithNormalBlending(resources, content, new HashSet<PdfDictionary>(), requireOpaque: true);
        // A group composited through a blend mode, constant alpha or mask must be painted as one surface:
        // applying the invocation effect to each member shows the members through each other, and the
        // members' own graphics state replaces it. Without such an effect, members of a non-isolated group
        // composite with the page exactly as if the group were not there. A knockout group replaces its
        // members as a whole, so a group nested in one always needs a surface.
        if (!knocksOut && !insideKnockoutGroup && invocation.BlendMode == OfficeBlendMode.Normal &&
            (invocation.FillOpacity ?? 1D) >= 1D && !invocation.HasSoftMask) return false;
        // Members that paint only with Normal blending give the same result whether or not the group is
        // isolated, and nearly the same one in every blending space.
        overBackdrop = !isolated && !PaintsOnlyWithNormalBlending(resources, content, new HashSet<PdfDictionary>());
        return true;
    }

    // A page's content is an isolated group that the white paper shows through afterwards (ISO 32000-1, 11.4.7).
    // For the other blend modes, painting straight onto white gives the same color.
    private static bool BlendsWithPaper(OfficeBlendMode mode) =>
        mode is not (OfficeBlendMode.Normal or OfficeBlendMode.Multiply or OfficeBlendMode.Darken);

    private static bool BlendsWithPaper(OfficeDrawing group) => group.Elements.Any(static element =>
        element is OfficeDrawingEffectGroup effect && (BlendsWithPaper(effect.BlendMode) ||
            effect.InnerDrawing.CompositesOverBackdrop && BlendsWithPaper(effect.InnerDrawing)));

    /// <summary>
    /// The stroke opacity a form's content starts with. <c>Do</c> composites a transparency group with the nonstroking
    /// opacity, and the group's own content starts opaque (ISO 32000-1, 11.6.6), so the caller's stroke opacity never enters it.
    /// </summary>
    private double? GetFormStrokeOpacity(PdfDictionary form, double? fillOpacity, double? strokeOpacity) =>
        strokeOpacity != fillOpacity && IsTransparencyGroup(form) ? fillOpacity : strokeOpacity;

    private bool IsType3Font(PdfObject value) => ResolveEffectObject(value) is PdfDictionary font &&
        ResolveEffectObject(font.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null) is PdfName { Name: "Type3" };

    // Conservative: every graphics state the Form's content can name in its effective resources (its own,
    // or those it inherits) keeps Normal blending and no soft mask, and so do the nested Forms it can name.
    // Type3 glyph procedures have states of their own, so a Form that can name such a font does not qualify.
    private bool PaintsOnlyWithNormalBlending(PdfDictionary? resources, string? content, HashSet<PdfDictionary> visited, bool requireOpaque = false) {
        if (resources == null || content == null && !visited.Add(resources)) return true;
        // Without the content, or with names that can be written in more than one way, every declared resource counts as used.
        bool MayUse(string name) => content == null || content.Contains('#') || name.Any(static character => character > '~') || content.Contains("/" + name);
        if (ResolveDictionary(resources.Items.TryGetValue("ExtGState", out PdfObject? statesObject) ? statesObject : null) is PdfDictionary states) {
            foreach (KeyValuePair<string, PdfObject> entry in states.Items) {
                if (!MayUse(entry.Key)) continue;
                if (ResolveEffectObject(entry.Value) is not PdfDictionary state) return false;
                if (requireOpaque && (IsTranslucent(state, "ca") || IsTranslucent(state, "CA"))) return false;
                if (state.Items.ContainsKey("BM") && ReadBlendMode(state) != OfficeBlendMode.Normal) return false;
                if (state.Items.TryGetValue("SMask", out PdfObject? mask) && ResolveEffectObject(mask) is not PdfName { Name: "None" }) return false;
                if (state.Items.TryGetValue("Font", out PdfObject? selection) && ResolveEffectObject(selection) is PdfArray { Items.Count: > 0 } fontAndSize &&
                    IsType3Font(fontAndSize.Items[0])) return false;
            }
        }
        if (ResolveDictionary(resources.Items.TryGetValue("Font", out PdfObject? fontsObject) ? fontsObject : null) is PdfDictionary fonts) {
            foreach (KeyValuePair<string, PdfObject> entry in fonts.Items) {
                if (MayUse(entry.Key) && IsType3Font(entry.Value)) return false;
            }
        }
        if (ResolveDictionary(resources.Items.TryGetValue("Pattern", out PdfObject? patternsObject) ? patternsObject : null) is PdfDictionary patterns) {
            // The cell of a tiling pattern has graphics states of its own, and a shading pattern can name one.
            foreach (KeyValuePair<string, PdfObject> entry in patterns.Items) {
                if (!MayUse(entry.Key)) continue;
                PdfObject? pattern = ResolveEffectObject(entry.Value);
                if (pattern is PdfDictionary shading && shading.Items.ContainsKey("ExtGState") ||
                    pattern is PdfStream cell && (visited.Count > 32 || !PaintsOnlyWithNormalBlending(
                        ResolveDictionary(cell.Dictionary.Items.TryGetValue("Resources", out PdfObject? cellResources) ? cellResources : null),
                        null, visited, requireOpaque))) return false;
            }
        }
        if (ResolveDictionary(resources.Items.TryGetValue("XObject", out PdfObject? xObjects) ? xObjects : null) is PdfDictionary objects) {
            foreach (KeyValuePair<string, PdfObject> entry in objects.Items) {
                if (!MayUse(entry.Key) || ResolveEffectObject(entry.Value) is not PdfStream stream) continue;
                if (requireOpaque && (PdfImageMaskSemantics.HasSoftMask(stream.Dictionary, _objects) ||
                    stream.Dictionary.Items.TryGetValue("SMaskInData", out PdfObject? embedded) &&
                    ResolveEffectObject(embedded) is not (PdfNull or PdfNumber { Value: 0D }))) return false;
                if (ResolveEffectObject(stream.Dictionary.Items.TryGetValue("Subtype", out PdfObject? subtype) ? subtype : null) is not PdfName { Name: "Form" }) continue;
                // A deep chain of Forms is not worth following on the caller's stack.
                if (visited.Count > 32 ||
                    !PaintsOnlyWithNormalBlending(ResolveDictionary(stream.Dictionary.Items.TryGetValue("Resources", out PdfObject? own) ? own : null) ?? resources,
                        null, visited, requireOpaque)) return false;
            }
        }
        return true;
    }

    private bool IsTranslucent(PdfDictionary state, string key) =>
        state.Items.TryGetValue(key, out PdfObject? alpha) && ResolveEffectObject(alpha) is not PdfNumber { Value: >= 1D };

    // An isolated Form starts with opaque paint and no inherited blend/mask.
    // Its invocation opacity and effects apply to the completed surface once.
    private OfficeDrawing CreateOrdinaryTransparencyGroupDrawing(PdfContentSource content, PdfDictionary? resources,
        Matrix2D transform, double width, double height, PdfPageXObjectInvocation invocation,
        HashSet<PdfStream> activeForms, HashSet<PdfStream> activeType3Glyphs,
        RenderedType3TextTracker renderedType3PaintOrders, Type3GlyphBudget type3GlyphBudget,
        double paintOrderScale, TextContentParser.TextOutputBudget? textOutputBudget, PageContentBudget budget,
        PdfTextClippingBudget invocationClipping, PdfTextClippingBudget patternClipping,
        int nestingDepth, PdfContentOrderKey orderPrefix, PdfFontResourceSet fonts, PdfTextStateSnapshot textState,
        bool overBackdrop, bool knocksOut, PdfPageInvokedResourceNames invokedResourceNames) {
        using IDisposable knockoutScope = budget.BeginGroupMemberScope(knocksOut);
        var elements = new List<PdfPageDrawingElement>();
        CollectVisualPrimitivesAndForms(content, resources, transform, width, height,
            primitive => elements.Add(PdfPageDrawingElement.FromPrimitive(primitive, elements.Count)),
            activeForms, activeType3Glyphs, renderedType3PaintOrders, type3GlyphBudget,
            invocation.PaintOrder, paintOrderScale * .000000001D,
            initialClipPath: invocation.ClipPath,
            initialFillColor: invocation.FillColor, initialFillColorSpace: invocation.FillColorSpace,
            initialFillPattern: invocation.FillPattern, initialFillPatternBaseColorSpace: invocation.FillPatternBaseColorSpace,
            initialFillOpacity: 1D,
            initialStrokeColor: invocation.StrokeColor, initialStrokeColorSpace: invocation.StrokeColorSpace,
            initialStrokePattern: invocation.StrokePattern, initialStrokePatternBaseColorSpace: invocation.StrokePatternBaseColorSpace,
            initialStrokeOpacity: 1D, initialStrokeWidth: invocation.StrokeWidth,
            initialStrokeDashStyle: invocation.StrokeDashStyle, initialStrokeDashPattern: invocation.StrokeDashPattern,
            initialStrokeLineCap: invocation.StrokeLineCap, initialStrokeLineJoin: invocation.StrokeLineJoin,
            contentNestingDepth: nestingDepth + 1,
            type3ImageVisitor: (placement, image, effect) => elements.Add(PdfPageDrawingElement.FromImage(placement, image, elements.Count).WithEffect(effect)),
            type3PrimitiveVisitor: (primitive, effect) => elements.Add(PdfPageDrawingElement.FromPrimitive(primitive, elements.Count).WithEffect(effect)),
            type3GroupVisitor: (group, mapping, order, key, effect) => elements.Add(PdfPageDrawingElement.FromGroup(group, mapping, order, key, elements.Count).WithEffect(effect)),
            textOutputBudget: textOutputBudget, pageContentBudget: budget,
            invocationTextClippingBudget: invocationClipping, patternTextClippingBudget: patternClipping,
            contentOrderPrefix: orderPrefix, initialRenderingIntent: invocation.RenderingIntent,
            initialFillColorSelection: invocation.FillColorSelection, initialStrokeColorSelection: invocation.StrokeColorSelection,
            invokedResourceNames: invokedResourceNames, scaleStrokeWidthWithTransform: true, outlineStrokes: true, initialStrokeMiterLimit: invocation.StrokeMiterLimit,
            initialTextState: textState, inheritedFontResources: fonts);

        var spans = new List<PdfTextSpan>();
        var drawingScopes = new List<TextContentParser.DrawingScope>();
        PdfContentSource textContent = WrapReusedContentWithTransform(content, transform, out int textOffset);
        CollectTextAndForms(textContent, resources, fonts.Decoders, fonts.WidthProviders, fonts.Fonts, spans, activeForms, height,
            invocation.PaintOrder, paintOrderScale * .000000001D, -textOffset,
            initialFillColor: invocation.FillColor, initialFillColorSpace: invocation.FillColorSpace,
            initialStrokeColor: invocation.StrokeColor, initialStrokeColorSpace: invocation.StrokeColorSpace,
            initialFillOpacity: 1D, initialStrokeOpacity: 1D, initialClipPath: invocation.ClipPath,
            useLogicalTextFilters: false, includeArtifactText: true, contentNestingDepth: nestingDepth + 1,
            textOutputBudget: textOutputBudget, textClippingBudget: invocationClipping, pageContentBudget: budget,
            contentOrderPrefix: orderPrefix, contentOrderOffset: -textOffset,
            initialRenderingIntent: invocation.RenderingIntent, initialTextState: textState,
            initialTextRenderingMode: textState.TextRenderingMode, cancellationCheck: budget.CancellationToken.ThrowIfCancellationRequested,
            onCompletedDrawingScope: drawingScopes.Add);
        PdfPaintedGlyphRuns.SplitComplexRuns(spans, budget.ChargePositionedTextWorkCharacters, budget.CancellationToken);
        PdfArabicPaintedForms.Apply(spans, budget.CancellationToken);
        foreach (var span in spans) {
            if (!renderedType3PaintOrders.Contains(span.PaintOrder, span.ContentOrderKey))
                elements.Add(PdfPageDrawingElement.FromText(span.ForDrawing(), elements.Count));
        }

        var placements = new List<PdfImagePlacement>();
        CollectImagePlacementsAndForms(content, resources, 0, transform, height, placements, activeForms,
            invocation.FillColor, invocation.FillColorSpace, 1D, invocation.PaintOrder, paintOrderScale * .000000001D,
            initialClipPath: invocation.ClipPath, contentNestingDepth: nestingDepth + 1,
            pageContentBudget: budget, textClippingBudget: invocationClipping, contentOrderPrefix: orderPrefix,
            initialRenderingIntent: invocation.RenderingIntent, invokedResourceNames: invokedResourceNames);
        foreach (var placement in placements) {
            var image = GetImageForPlacement(resources, placement, colorizeImageMasks: true, budget);
            if (image != null) elements.Add(PdfPageDrawingElement.FromImage(placement, image, elements.Count));
        }
        var effects = new List<PdfPageDrawingEffectTransition>();
        CollectGraphicsEffectTransitions(content, resources, transform, height, effects, new HashSet<PdfStream>(),
            PdfPageDrawingEffect.Default, invocation.PaintOrder, paintOrderScale * .000000001D,
            initialClipPath: invocation.ClipPath, initialFillColor: invocation.FillColor, initialFillColorSpace: invocation.FillColorSpace,
            initialFillOpacity: 1D, initialStrokeColor: invocation.StrokeColor, initialStrokeColorSpace: invocation.StrokeColorSpace,
            initialStrokeOpacity: 1D, initialStrokeWidth: invocation.StrokeWidth,
            initialStrokeDashStyle: invocation.StrokeDashStyle, initialStrokeDashPattern: invocation.StrokeDashPattern,
            initialStrokeLineCap: invocation.StrokeLineCap, initialStrokeLineJoin: invocation.StrokeLineJoin,
            initialRenderingIntent: invocation.RenderingIntent, contentNestingDepth: nestingDepth + 1,
            textClippingBudget: invocationClipping, pageContentBudget: budget, contentOrderPrefix: orderPrefix,
            invokedResourceNames: invokedResourceNames);
        SortGraphicsEffectTransitions(effects); OverlayDrawingEffects(elements, effects); SortDrawingElements(elements);

        var drawing = new OfficeDrawing(width, height) { CompositesOverBackdrop = overBackdrop, KnocksOutEarlierElements = knocksOut };
        var registeredFonts = new Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource>();
        foreach (PdfFontResource font in fonts.Fonts.Values) RegisterEmbeddedFont(drawing, font, registeredFonts);
        RegisterEmbeddedFonts(drawing, resources, new HashSet<PdfStream>(), nestingDepth + 1, registeredFonts, cancellationToken: budget.CancellationToken);
        ConfigureDrawingFonts(drawing, registeredFonts, budget);
        AddPaintedGlyphMappings(drawing, registeredFonts, elements, drawingScopes, budget.PaintedGlyphMaps, budget, budget.CancellationToken);
        var masks = new Dictionary<(PdfStream Group, PdfDictionary? ParentResources, OfficeSoftMaskMode Mode, OfficeColor Backdrop, Matrix2D Transform, double Width, double Height, OfficeIccRenderingIntent Intent), OfficeDrawingSoftMask>();
        var activeMasks = budget.ActiveSoftMasks;
        var outputBudget = textOutputBudget ?? CreateTextOutputBudget();
        ReplayDrawingElements(drawing, height, elements, drawingScopes, budget, (destination, element) => {
            int first = destination.Elements.Count;
            AddDrawingElement(destination, height, transform, element, masks, activeMasks,
                outputBudget, budget, type3GlyphBudget, invocationClipping, patternClipping, cancellationToken: budget.CancellationToken);
            MarkSource(destination, first, element, renderedType3PaintOrders);
        }, budget.CancellationToken);
        ApplyPaintedGlyphMappings(drawing, registeredFonts, budget.PaintedGlyphMaps);
        double opacity = invocation.FillOpacity ?? 1D;
        if (opacity == 1D) return drawing;
        var surface = new OfficeDrawing(width, height) { CompositesOverBackdrop = overBackdrop };
        surface.AddEffectDrawing(drawing, OfficeTransform.Identity, opacity);
        return surface;
    }

    // Tells an adapter where in the page an element comes from, and which text it draws as shapes.
    private static void MarkSource(OfficeDrawing drawing, int first, PdfPageDrawingElement element, RenderedType3TextTracker type3Text) {
        PdfContentOrderKey? glyphText = type3Text.FindText(element.ContentOrderKey);
        for (int added = first; added < drawing.Elements.Count; added++) {
            drawing.Elements[added].SourcePaintOrder = element.PaintOrder;
            drawing.Elements[added].SourceTextKey = glyphText;
            if (drawing.Elements[added] is OfficeDrawingGroup group) MarkClippedText(group);
        }

        // A clip puts the text in a group of its own.
        void MarkClippedText(OfficeDrawingGroup group) {
            foreach (OfficeDrawingElement inner in group.InnerDrawing.Elements) {
                if (inner is OfficeDrawingText) inner.SourcePaintOrder ??= element.PaintOrder;
                else if (inner is OfficeDrawingGroup nested) MarkClippedText(nested);
            }
        }
    }

    private PdfFontResourceSet CreateInheritedFormFontResources(PdfFontResourceSet parent, PdfDictionary? resources,
        PdfTextStateSnapshot inherited, out PdfTextStateSnapshot state, System.Threading.CancellationToken cancellationToken) {
        PdfFontResourceSet local = _fontResourceCache.GetOrCreate(resources, _objects, forDrawing: true, cancellationToken: cancellationToken);
        var decoders = MergeDecoders(parent.Decoders, local.Decoders);
        var widths = MergeWidthProviders(parent.WidthProviders, local.WidthProviders);
        var fonts = MergeFonts(parent.Fonts, local.Fonts);
        state = PreserveInheritedFormFontState(inherited, parent.Decoders, parent.WidthProviders, parent.Fonts,
            local.Decoders, local.WidthProviders, local.Fonts, decoders, widths, fonts);
        return new PdfFontResourceSet(fonts, decoders, widths);
    }

    internal sealed partial class PageContentBudget {
        private HashSet<PdfContentOrderKey> _projectedTransparencyGroups = new();
        internal void RecordProjectedTransparencyGroup(PdfContentOrderKey key) => _projectedTransparencyGroups.Add(key);
        // Each walker tests the Form invocation before descending into its children.
        internal bool HasProjectedTransparencyGroup(PdfContentOrderKey? key) => key != null &&
            _projectedTransparencyGroups.Contains(key);

        /// <summary>Whether the content being read consists of the members of a knockout group.</summary>
        internal bool InsideKnockoutGroup { get; private set; }

        /// <summary>
        /// Whether the content being read is a soft mask, an annotation appearance or a pattern cell. The page can use each
        /// of them many times.
        /// </summary>
        private bool ReadsContentApartFromPage { get; set; }

        internal IDisposable BeginTransparencyGroupProjectionScope() => new TransparencyGroupProjectionScope(this);

        internal IDisposable BeginGroupMemberScope(bool knockout) => new GroupMemberScope(this, knockout);

        private sealed class GroupMemberScope : IDisposable {
            private readonly PageContentBudget _owner;
            private readonly bool _previous;
            internal GroupMemberScope(PageContentBudget owner, bool knockout) {
                _owner = owner; _previous = owner.InsideKnockoutGroup;
                owner.InsideKnockoutGroup = knockout;
            }
            public void Dispose() => _owner.InsideKnockoutGroup = _previous;
        }

        private sealed class TransparencyGroupProjectionScope : IDisposable {
            private readonly PageContentBudget _owner;
            private readonly HashSet<PdfContentOrderKey> _previous;
            private readonly bool _previousKnockout;
            private readonly bool _previousApart;
            internal TransparencyGroupProjectionScope(PageContentBudget owner) {
                _owner = owner; _previous = owner._projectedTransparencyGroups; _previousKnockout = owner.InsideKnockoutGroup;
                _previousApart = owner.ReadsContentApartFromPage;
                owner.InsideKnockoutGroup = false;
                owner.ReadsContentApartFromPage = true;
                owner._projectedTransparencyGroups = new HashSet<PdfContentOrderKey>();
            }
            public void Dispose() {
                _owner._projectedTransparencyGroups = _previous;
                _owner.InsideKnockoutGroup = _previousKnockout;
                _owner.ReadsContentApartFromPage = _previousApart;
            }
        }
    }
}
