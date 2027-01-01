using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfReadPage {
    private object? _rootInvokedResourceNamesSync;
    private PdfPageInvokedResourceNames? _rootInvokedResourceNames;
    private bool _rootInvokedResourceNamesInitialized;
    private HashSet<string>? _rootVisibleColorSpaceNames;

    private object RootInvokedResourceNamesSync => LazyInitializer.EnsureInitialized(ref _rootInvokedResourceNamesSync)!;

    internal bool WouldAppendingTextChangeVisibleStacking(IReadOnlyList<PdfTextSpan> sourceSpans, IReadOnlyList<PdfAppendedTextBounds>? appendedBounds = null) {
        if (sourceSpans.Count == 0) return false;
        if (HasUnboundedUnsupportedPaint()) return true;
        (double Width, double Height) size = GetVisualPageSize();
        Matrix2D pageTransform = GetVisualPageTransform();
        var textOutputBudget = CreateTextOutputBudget();
        var pageContentBudget = new PageContentBudget(this);
        var targetOrders = new HashSet<double>(sourceSpans.Select(static span => span.PaintOrder));
        var targetBounds = new List<(double Left, double Top, double Right, double Bottom, double PaintOrder)>();
        IReadOnlyList<PdfTextSpan> textSpans = GetVisualTextSpans(size.Height, pageTransform, textOutputBudget, pageContentBudget);
        if (appendedBounds != null) {
            for (int index = 0; index < appendedBounds.Count; index++) {
                PdfAppendedTextBounds bounds = appendedBounds[index];
                PdfVisualBounds visual = TransformBoundsToVisual(bounds.Left, bounds.Bottom, bounds.Right, bounds.Top);
                targetBounds.Add((visual.Left, visual.Top, visual.Right, visual.Bottom, bounds.PaintOrder));
            }
        } else {
            for (int index = 0; index < textSpans.Count; index++) {
                PdfTextSpan span = textSpans[index];
                if (!targetOrders.Contains(span.PaintOrder)) continue;
                var bounds = GetTextVisualBounds(span, size.Height);
                targetBounds.Add((bounds.Left, bounds.Top, bounds.Right, bounds.Bottom, span.PaintOrder));
            }
        }
        var laterBounds = new List<(double Left, double Top, double Right, double Bottom, double PaintOrder)>();
        IReadOnlyList<PdfPageVisualPrimitive> primitives = GetVisualPrimitives(size.Width, size.Height, pageTransform, textOutputBudget, pageContentBudget);
        for (int index = 0; index < primitives.Count; index++) {
            PdfPageVisualPrimitive primitive = primitives[index];
            laterBounds.Add((primitive.X, primitive.Y, primitive.X + Math.Max(0.1D, primitive.Width), primitive.Y + Math.Max(0.1D, primitive.Height), primitive.PaintOrder));
        }
        for (int index = 0; index < textSpans.Count; index++) {
            PdfTextSpan span = textSpans[index];
            if (!span.IsVisible || span.Color?.A <= 3) continue;
            var bounds = GetTextVisualBounds(span, size.Height);
            laterBounds.Add((bounds.Left, bounds.Top, bounds.Right, bounds.Bottom, span.PaintOrder));
        }
        IReadOnlyList<PdfImagePlacement> images = GetVisualImagePlacements(size.Height, pageTransform, pageContentBudget);
        for (int index = 0; index < images.Count; index++) {
            PdfImagePlacement image = images[index];
            laterBounds.Add((image.X, image.Y, image.X + Math.Max(0.1D, image.Width), image.Y + Math.Max(0.1D, image.Height), image.PaintOrder));
        }
        for (int targetIndex = 0; targetIndex < targetBounds.Count; targetIndex++) {
            var target = targetBounds[targetIndex];
            for (int elementIndex = 0; elementIndex < laterBounds.Count; elementIndex++) {
                var later = laterBounds[elementIndex];
                if (later.PaintOrder <= target.PaintOrder || targetOrders.Contains(later.PaintOrder)) continue;
                if (later.Left < target.Right && later.Right > target.Left && later.Top < target.Bottom && later.Bottom > target.Top) return true;
            }
        }
        return false;
    }

    private static (double Left, double Top, double Right, double Bottom) GetTextVisualBounds(PdfTextSpan span, double pageHeight) {
        double radians = span.RotationDegrees * Math.PI / 180D;
        double ux = Math.Cos(radians);
        double uy = Math.Sin(radians);
        double nx = -uy;
        double ny = ux;
        double advance = Math.Max(0.1D, Math.Abs(span.Advance));
        double restampFontSize = span.RestampFontSize > 0D && !double.IsNaN(span.RestampFontSize) && !double.IsInfinity(span.RestampFontSize)
            ? span.RestampFontSize
            : span.FontSize;
        double fontSize = Math.Max(0.1D, restampFontSize);
        double[] x = {
            span.X - (nx * fontSize * 0.25D),
            span.X + (ux * advance) - (nx * fontSize * 0.25D),
            span.X + (nx * fontSize * 0.8D),
            span.X + (ux * advance) + (nx * fontSize * 0.8D)
        };
        double[] y = {
            span.Y - (ny * fontSize * 0.25D),
            span.Y + (uy * advance) - (ny * fontSize * 0.25D),
            span.Y + (ny * fontSize * 0.8D),
            span.Y + (uy * advance) + (ny * fontSize * 0.8D)
        };
        return (x.Min(), pageHeight - y.Max(), x.Max(), pageHeight - y.Min());
    }

    internal readonly struct PdfAppendedTextBounds {
        internal PdfAppendedTextBounds(double left, double bottom, double right, double top, double paintOrder) {
            Left = left;
            Bottom = bottom;
            Right = right;
            Top = top;
            PaintOrder = paintOrder;
        }

        internal double Left { get; }
        internal double Bottom { get; }
        internal double Right { get; }
        internal double Top { get; }
        internal double PaintOrder { get; }
    }

    /// <summary>
    /// Projects supported page drawing operators, text spans, and image placements into a dependency-free drawing scene.
    /// </summary>
    /// <param name="cancellationToken">Token used to cancel page projection.</param>
#pragma warning disable RS0026 // Each overload takes a different required input, so calls stay unambiguous.
    public OfficeDrawing ToDrawing(CancellationToken cancellationToken = default) => ToDrawing(cancellationToken, configureDrawing: null);
#pragma warning restore RS0026

    /// <summary>
    /// Projects supported page content using the supplied fonts and shaping profile before checking glyph visibility.
    /// </summary>
    /// <param name="fonts">Fonts to add after embedded fonts, replacing faces with matching family and style.</param>
    /// <param name="textShapingProvider">Optional provider used for glyph shaping and visibility measurements.</param>
    /// <param name="textShapingLanguage">Optional language passed to the shaping provider.</param>
    /// <param name="cancellationToken">Token used to cancel page projection.</param>
    /// <returns>A drawing scene with the supplied profile applied to the page and nested drawings.</returns>
    /// <remarks>Supply substitute fonts here; adding fonts after projection cannot restore glyphs already culled.</remarks>
    public OfficeDrawing ToDrawing(OfficeFontFaceCollection fonts,
        IOfficeTextShapingProvider? textShapingProvider = null,
        string? textShapingLanguage = null,
        CancellationToken cancellationToken = default) {
        Guard.NotNull(fonts, nameof(fonts));
        return ToDrawing(cancellationToken, drawing => {
            drawing.Fonts.AddRange(fonts);
            drawing.TextShapingProvider = textShapingProvider;
            drawing.TextShapingLanguage = textShapingLanguage;
        });
    }

    internal void DemandVisualContentExtraction() => _demandContentExtraction?.Invoke("visual content");

    internal OfficeDrawing ToDrawing(CancellationToken cancellationToken, Action<OfficeDrawing>? configureDrawing = null, double functionShadingScale = 1D, long? maximumFunctionPixels = null,
        Action<IReadOnlyList<PdfRenderCapabilityDiagnostic>>? reportRenderDegradations = null, bool printing = false) {
        cancellationToken.ThrowIfCancellationRequested();
        _demandContentExtraction?.Invoke("visual content");
        return ToDisplayDrawing(cancellationToken, configureDrawing, functionShadingScale, maximumFunctionPixels,
            printing: printing, reportRenderDegradations: reportRenderDegradations);
    }

    // Used only by the raster display path; never return this drawing through a public viewing API.
    // reportScaleDependence receives whether the drawing depends on functionShadingScale; one that does not serves any scale.
    // printing paints only annotations with the Print flag, as a printed page shows them.
    // defersLargeImages is for a drawing that is rendered once. Rendering it throws PdfDeferredImageException when such an image fails.
    // reportRenderDegradations receives content skipped while drawing, such as forms nested beyond the available stack.
    internal OfficeDrawing ToDisplayDrawing(CancellationToken cancellationToken, Action<OfficeDrawing>? configureDrawing = null, double functionShadingScale = 1D, long? maximumFunctionPixels = null,
        Action<bool>? reportScaleDependence = null, bool printing = false,
        Action<IReadOnlyList<PdfRenderCapabilityDiagnostic>>? reportRenderDegradations = null, bool defersLargeImages = false) {
        cancellationToken.ThrowIfCancellationRequested();
        PrepareOutputIntentRendering(cancellationToken);
        (double Width, double Height) size = GetVisualPageSize();
        Matrix2D pageTransform = GetVisualPageTransform();
        var drawing = new OfficeDrawing(size.Width, size.Height);
        var textOutputBudget = CreateTextOutputBudget();
        var pageContentBudget = new PageContentBudget(this, configureDrawing, cancellationToken) {
            FunctionShadingScale = functionShadingScale, MaximumFunctionPixels = maximumFunctionPixels ?? OfficeImageExportOptions.DefaultMaxRasterPixels,
            FunctionPixelLimitName = maximumFunctionPixels.HasValue ? nameof(OfficeImageExportOptions.MaxRasterPixels) : PageContentBudget.FixedFunctionPixelLimitName, SkipsFormsBeyondStack = true, DrawsEveryForm = true
        };
        pageContentBudget.ColorFunctionResolutionContext.DefersLargeImages = defersLargeImages;
        var type3GlyphBudget = new Type3GlyphBudget(_limits.MaxType3GlyphInvocationsPerPage);
        var invocationTextClippingBudget = new PdfTextClippingBudget(_limits) { ClipsToGlyphOutlines = true };
        var patternTextClippingBudget = new PdfTextClippingBudget(_limits);
        cancellationToken.ThrowIfCancellationRequested();
        var registeredFonts = new Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource>();
        Dictionary<(string Family, OfficeFontStyle Style), PaintedGlyphMap> paintedGlyphMaps = pageContentBudget.PaintedGlyphMaps;
        RegisterEmbeddedFonts(drawing, ResolveDictionary(GetInheritedValue("Resources")), new HashSet<PdfStream>(), 0, registeredFonts, cancellationToken: cancellationToken);
        ConfigureDrawingFonts(drawing, registeredFonts, pageContentBudget);

        cancellationToken.ThrowIfCancellationRequested();
        var drawingScopes = new List<TextContentParser.DrawingScope>();
        List<PdfPageDrawingElement> pageElements = GetOrderedPageDrawingElements(size.Width, size.Height, pageTransform, textOutputBudget, pageContentBudget, type3GlyphBudget, invocationTextClippingBudget, patternTextClippingBudget, drawingScopes, out RenderedType3TextTracker type3Text, cancellationToken);
        cancellationToken.ThrowIfCancellationRequested();
        AddPaintedGlyphMappings(drawing, registeredFonts, pageElements, drawingScopes, paintedGlyphMaps, pageContentBudget, cancellationToken);
        IReadOnlyList<PdfPageDrawingEffectTransition> effects = GetGraphicsEffectTransitions(pageTransform, size.Height, pageContentBudget);
        var softMasks = new Dictionary<(PdfStream Group, PdfDictionary? ParentResources, OfficeSoftMaskMode Mode, OfficeColor Backdrop, Matrix2D Transform, double Width, double Height, OfficeIccRenderingIntent Intent), OfficeDrawingSoftMask>();
        var activeSoftMasks = pageContentBudget.ActiveSoftMasks;
        if (effects.Count > 0) OverlayDrawingEffects(pageElements, effects);
        bool blendsWithPaper = pageElements.Any(static element => BlendsWithPaper(element.Effect.BlendMode) ||
            element.GroupDrawing is { CompositesOverBackdrop: true } group && BlendsWithPaper(group));
        OfficeDrawing pageContent = blendsWithPaper ? TextClipReplay.CreateSurface(drawing) : drawing;
        ReplayDrawingElements(pageContent, size.Height, pageElements, drawingScopes, pageContentBudget, (destination, element) => {
            cancellationToken.ThrowIfCancellationRequested();
            bool isRootPagePrimitive = element.Kind == PdfPageDrawingElementKind.Primitive &&
                (element.ContentOrderKey == null || element.ContentOrderKey.Depth <= 1);
            int first = destination.Elements.Count;
            AddDrawingElement(destination, size.Height, pageTransform, element, softMasks, activeSoftMasks, textOutputBudget, pageContentBudget, type3GlyphBudget, invocationTextClippingBudget, patternTextClippingBudget, allowRedundantPageClipRemoval: isRootPagePrimitive, cancellationToken);
            MarkSource(destination, first, element, type3Text);
        }, cancellationToken);
        if (blendsWithPaper) {
            ApplyPaintedGlyphMappings(pageContent, registeredFonts, paintedGlyphMaps);
            drawing.AddEffectDrawing(pageContent, OfficeTransform.Identity, OfficeBlendMode.Normal);
        }

        cancellationToken.ThrowIfCancellationRequested();
        AddAnnotationAppearances(drawing, size.Height, pageTransform, textOutputBudget, pageContentBudget, type3GlyphBudget,
            invocationTextClippingBudget, patternTextClippingBudget, cancellationToken,
            registeredFonts: registeredFonts, paintedGlyphMaps: paintedGlyphMaps, printableOnly: printing);
        cancellationToken.ThrowIfCancellationRequested();
        // Replayed forms can merge older copies of the same embedded faces into the page.
        // Restore exact glyph aliases even when the page has no annotation appearances.
        ApplyPaintedGlyphMappings(drawing, registeredFonts, paintedGlyphMaps);

        if (GetOutputIntentCompositionInteraction(cancellationToken) &&
            _outputIntentColorTransform?.CreatePostCompositionTransform() is IOfficePostCompositionColorTransform proof)
            drawing.SetPostCompositionColorTransform(proof);

        reportScaleDependence?.Invoke(pageContentBudget.UsesFunctionShadingScale);
        reportRenderDegradations?.Invoke(pageContentBudget.RenderDegradations);
        return drawing;
    }

    private static void ConfigureDrawingFonts(OfficeDrawing drawing,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource> registeredFonts,
        PageContentBudget pageContentBudget) {
        OfficeFontFace[] embeddedFaces = drawing.Fonts.Faces.ToArray();
        // Visibility must use the same font and shaping profile as the final rasterizer.
        // Configure after embedded fonts so each caller retains its font precedence policy.
        pageContentBudget.ConfigureDrawing(drawing);
        // A caller may replace an embedded family/style. Its glyph map must then remain authoritative.
        foreach ((string Family, OfficeFontStyle Style) key in registeredFonts.Keys.ToArray()) {
            if (!drawing.Fonts.Faces.Any(face => embeddedFaces.Any(original =>
                    ReferenceEquals(face, original) &&
                    string.Equals(face.FamilyName, key.Family, StringComparison.OrdinalIgnoreCase) &&
                    face.Style == key.Style))) {
                registeredFonts.Remove(key);
            }
        }
    }

    // A PDF paints exact glyphs, while scene text names them by Unicode. Presentation forms restored
    // by PdfArabicPaintedForms, letters whose glyph differs from the synthesized cmap entry, letters
    // painted only inside clusters, ligature glyphs, space-coded inked glyphs and undecoded glyphs
    // are mapped to the glyph each run painted. A character already claimed by another glyph (such
    // as a font-specific contextual alternate) receives a private-use alias in this drawing's font copy.
    private static void AddPaintedGlyphMappings(OfficeDrawing drawing,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource> registeredFonts,
        List<PdfPageDrawingElement> elements,
        List<TextContentParser.DrawingScope> drawingScopes,
        Dictionary<(string Family, OfficeFontStyle Style), PaintedGlyphMap> maps,
        PageContentBudget pageContentBudget,
        CancellationToken cancellationToken,
        bool deferFontRegistration = false) {
        SplitAlternateGlyphRuns(elements, registeredFonts, pageContentBudget, cancellationToken);
        MapPaintedGlyphs(registeredFonts, elements, maps);
        RemoveUnresolvedPlaceholders(elements, drawingScopes, pageContentBudget);
        if (!deferFontRegistration) ApplyPaintedGlyphMappings(drawing, registeredFonts, maps);
    }

    private static void SplitAlternateGlyphRuns(List<PdfPageDrawingElement> elements,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource> registeredFonts,
        PageContentBudget pageContentBudget,
        CancellationToken cancellationToken) {
        List<PdfPageDrawingElement>? expanded = null;
        Action<int> chargeCharacters = pageContentBudget.ChargePositionedTextWorkCharacters;
        for (int index = 0; index < elements.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            PdfPageDrawingElement element = elements[index];
            if (element.Kind != PdfPageDrawingElementKind.Text || element.TextSpan is not PdfTextSpan span ||
                !DrawsGlyphOutlines(span) ||
                span.DrawingFontFamily == null || !registeredFonts.TryGetValue(PaintedFontKey(span), out PdfFontResource? registered) ||
                registered.DrawingProgram is not PdfDrawingFontProgram program) {
                expanded?.Add(element);
                continue;
            }
            List<PdfTextSpan>? glyphs = PdfPaintedGlyphRuns.SplitAlternateGlyphRun(span, program,
                chargeCharacters, cancellationToken);
            if (glyphs == null) {
                expanded?.Add(element);
                continue;
            }
            if (expanded == null) {
                expanded = new List<PdfPageDrawingElement>(elements.Count);
                for (int prior = 0; prior < index; prior++) expanded.Add(elements[prior]);
            }
            foreach (PdfTextSpan glyph in glyphs)
                expanded.Add(PdfPageDrawingElement.FromText(glyph, element.Sequence).WithEffect(element.Effect));
        }
        if (expanded != null) {
            elements.Clear();
            elements.AddRange(expanded);
        }
    }

    private static void MapPaintedGlyphs(
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource> registeredFonts,
        List<PdfPageDrawingElement> elements,
        Dictionary<(string Family, OfficeFontStyle Style), PaintedGlyphMap> maps) {
        for (int index = 0; index < elements.Count; index++) {
            PdfPageDrawingElement element = elements[index];
            if (element.Kind != PdfPageDrawingElementKind.Text || element.TextSpan is not PdfTextSpan span ||
                !DrawsGlyphOutlines(span) ||
                span.Text.Length == 0 || span.Text.Length == 1 && char.IsSurrogate(span.Text[0]) ||
                span.DrawingFontFamily == null ||
                span.GlyphBytes is not { Count: 1 } glyphBytes || glyphBytes[0].Length is < 1 or > 4 ||
                !registeredFonts.TryGetValue(PaintedFontKey(span), out PdfFontResource? registered) ||
                registered.DrawingProgram is not PdfDrawingFontProgram program) continue;
            byte[] code = glyphBytes[0];
            int glyph = program.GlyphForCodeBytes(code);
            if (glyph == 0 && program.IsEmptyGlyph(0)) {
                // Neither a character nor a glyph is known, and the font leaves a gap here.
                if (span.Text == "\uFFFD") {
                    PdfTextSpan gap = span.WithVisualText(" ");
                    gap.SetLogicalDrawingText(span.Text);
                    elements[index] = PdfPageDrawingElement.FromText(gap, element.Sequence).WithEffect(element.Effect);
                }
                continue;
            }
            var key = PaintedFontKey(span);
            if (!maps.TryGetValue(key, out PaintedGlyphMap? map)) {
                maps.Add(key, map = new PaintedGlyphMap(program));
            }
            if (span.Text.Length > 1 && !(span.Text.Length == 2 && char.IsSurrogatePair(span.Text, 0))) {
                if (string.IsNullOrWhiteSpace(span.Text) && program.IsEmptyGlyph(glyph)) continue;
                // One glyph decoded to several letters (a ligature): a Unicode cmap cannot select it.
                int ligature = map.Alias(glyph);
                PdfTextSpan visual = span.WithVisualGlyph(ligature);
                visual.MarkPaintedGlyphProjection();
                elements[index] = PdfPageDrawingElement.FromText(visual, element.Sequence).WithEffect(element.Effect);
                continue;
            }
            int scalar = span.Text.Length == 2 ? char.ConvertToUtf32(span.Text, 0) : span.Text[0];
            int resolved = map.Resolve(scalar, glyph);
            if (resolved != scalar) {
                PdfTextSpan visual = span.WithVisualGlyph(resolved);
                visual.MarkPaintedGlyphProjection();
                elements[index] = PdfPageDrawingElement.FromText(visual, element.Sequence).WithEffect(element.Effect);
            } else {
                span.MarkPaintedGlyphProjection();
            }
        }
    }

    private static void ApplyPaintedGlyphMappings(OfficeDrawing drawing,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource> registeredFonts,
        Dictionary<(string Family, OfficeFontStyle Style), PaintedGlyphMap> maps) {
        foreach (KeyValuePair<(string Family, OfficeFontStyle Style), PaintedGlyphMap> map in maps) {
            if (!map.Value.NeedsApply(drawing)) continue;
            if (!registeredFonts.TryGetValue(map.Key, out PdfFontResource? registered)) continue;
            byte[]? program = PdfTrueTypeUnicodeCmap.TryAddMappings(registered.DrawingProgram!, map.Value.Additions);
            if (program == null || !drawing.Fonts.TryAdd(map.Key.Family, program, OfficeFontFaceDescriptor.FromStyle(map.Key.Style)))
                throw new InvalidDataException("The embedded font could not register its painted glyph mapping.");
            map.Value.MarkApplied(drawing, map.Key);
        }
    }

    private PdfFontResource? FindFontResource(PdfDictionary? resources, string name) =>
        resources != null && _fontResourceCache.GetOrCreate(resources, _objects).Fonts.TryGetValue(name, out PdfFontResource? font) ? font : null;

    // Clipping text needs its painted glyphs even when nothing fills or strokes them.
    private static bool DrawsGlyphOutlines(PdfTextSpan span) =>
        span.IsVisible && span.Color?.A != 0 || span.TextRenderingMode >= 4;

    private static (string Family, OfficeFontStyle Style) PaintedFontKey(PdfTextSpan span) =>
        (span.DrawingFontFamily!, ToOfficeFontInfo(span.BaseFont, span.FontSize, span.DrawingFontFamily, span.Bold, span.Italic).Style);

    // A placeholder for an undecoded glyph that no embedded program could name must not be drawn.
    private static void RemoveUnresolvedPlaceholders(List<PdfPageDrawingElement> elements, List<TextContentParser.DrawingScope> drawingScopes,
        PageContentBudget pageContentBudget) {
        HashSet<PdfContentOrderKey>? incompleteClips = null;
        for (int index = elements.Count - 1; index >= 0; index--) {
            if (elements[index].Kind != PdfPageDrawingElementKind.Text || elements[index].TextSpan is not PdfTextSpan span ||
                span.Text.IndexOf(PdfPaintedGlyphRuns.UndecodedGlyph) < 0) continue;
            // The control codes of a simple font paint nothing in any viewer; a CID names a glyph that is now missing.
            if (span.DrawingFontFamily == null && DrawsGlyphOutlines(span) && span.HasCompositeDrawingFont)
                pageContentBudget.RecordRenderDegradation(PdfRenderCapabilities.UnresolvedGlyphId, span.FontResource);
            if (span is { TextRenderingMode: >= 4, TextObjectOrderKey: { } textObject }) (incompleteClips ??= new()).Add(textObject);
            string text = span.Text.Replace(PdfPaintedGlyphRuns.UndecodedGlyphText, string.Empty);
            if (string.IsNullOrWhiteSpace(text)) elements.RemoveAt(index);
            else {
                PdfTextSpan visual = span.WithVisualText(span.Text.Replace(PdfPaintedGlyphRuns.UndecodedGlyph, ' '));
                visual.SetLogicalDrawingText(text);
                // Glyph-aware runs were split at painted positions. When that geometry is absent,
                // keep a blank slot instead of stretching visible text across the missing advance.
                elements[index] = PdfPageDrawingElement.FromText(visual, elements[index].Sequence)
                    .WithEffect(elements[index].Effect);
            }
        }
        if (incompleteClips == null) return;
        foreach (TextContentParser.DrawingScope scope in drawingScopes) {
            if (scope is TextContentParser.DrawingTextClipScope clip && incompleteClips.Contains(clip.TextObject)) clip.HasUnnamedGlyph = true;
        }
    }

    internal sealed class PaintedGlyphMap {
        private const int FirstAlias = 0xE000;
        private const int LastBmpAlias = 0xF8FF;
        private const int FirstSupplementaryAlias = 0xF0000;
        private const int LastSupplementaryAlias = 0xFFFFD;
        private const int SecondSupplementaryAlias = 0x100000;
        private const int LastAlias = 0x10FFFD;
        private readonly PdfDrawingFontProgram _program;
        private readonly Dictionary<int, int> _aliases = new();
        private readonly Dictionary<OfficeDrawing, (int Count, OfficeFontFace? Face)> _applied = new();
        private int _nextAlias = FirstAlias;

        internal PaintedGlyphMap(PdfDrawingFontProgram program) => _program = program;

        internal Dictionary<int, int> Additions { get; } = new();

        internal bool NeedsApply(OfficeDrawing drawing) => Additions.Count > 0 &&
            (!_applied.TryGetValue(drawing, out var applied) || applied.Count != Additions.Count ||
             applied.Face is not null && !drawing.Fonts.Faces.Any(face => ReferenceEquals(face, applied.Face)));

        internal void MarkApplied(OfficeDrawing drawing, (string Family, OfficeFontStyle Style) key) =>
            _applied[drawing] = (Additions.Count, drawing.Fonts.Faces.LastOrDefault(face =>
                string.Equals(face.FamilyName, key.Family, StringComparison.OrdinalIgnoreCase) && face.Style == key.Style));

        internal int Resolve(int scalar, int glyph) {
            if (scalar == PdfPaintedGlyphRuns.UndecodedGlyph || scalar <= char.MaxValue && char.IsWhiteSpace((char)scalar)) {
                // Producers map colour-font layers and other inked glyphs to a space.
                return _program.IsEmptyGlyph(glyph) ? scalar : Alias(glyph);
            }
            // A code without a decoded text can equal a format character, which text layout leaves blank.
            if (scalar <= char.MaxValue && char.GetUnicodeCategory((char)scalar) == System.Globalization.UnicodeCategory.Format &&
                !_program.IsEmptyGlyph(glyph)) return Alias(glyph);
            if (TryGetGlyph(scalar, out int mapped)) {
                if (mapped == glyph) return scalar;
            } else {
                // A letter painted only inside clusters has no cmap entry; name its painted glyph.
                Additions.Add(scalar, glyph);
                return scalar;
            }
            return Alias(glyph);
        }

        internal int Alias(int glyph) {
            if (_aliases.TryGetValue(glyph, out int alias)) return alias;
            while (true) {
                if (_nextAlias > LastBmpAlias && _nextAlias < FirstSupplementaryAlias)
                    _nextAlias = FirstSupplementaryAlias;
                if (_nextAlias > LastSupplementaryAlias && _nextAlias < SecondSupplementaryAlias)
                    _nextAlias = SecondSupplementaryAlias;
                if (_nextAlias > LastAlias)
                    throw new InvalidDataException("The embedded font exhausted the painted glyph alias range.");
                if (!TryGetGlyph(_nextAlias, out _)) break;
                _nextAlias++;
            }
            alias = _nextAlias++;
            _aliases.Add(glyph, alias);
            Additions.Add(alias, glyph);
            return alias;
        }

        private bool TryGetGlyph(int scalar, out int glyph) =>
            Additions.TryGetValue(scalar, out glyph) || _program.UnicodeGlyphs.TryGetValue(scalar, out glyph);
    }

    // visitedForms is never unwound: a form's fonts are registered once, however many resource dictionaries list it.
    // Some producers share one XObject dictionary across every form, so unwinding the set walked
    // the same forms along every path, exponentially.
    private void RegisterEmbeddedFonts(OfficeDrawing drawing, PdfDictionary? resources, HashSet<PdfStream> visitedForms, int depth,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource>? registeredFonts = null,
        bool preserveExistingFaces = false, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        EnsureContentNestingBudget(depth);
        if (resources == null) return;

        foreach (PdfFontResource font in _fontResourceCache.GetFonts(resources, _objects, forDrawing: true, cancellationToken).Values)
            RegisterEmbeddedFont(drawing, font, registeredFonts, preserveExistingFaces);
        foreach (PdfFontResource font in GetGraphicsStateFonts(resources, cancellationToken))
            RegisterEmbeddedFont(drawing, font, registeredFonts, preserveExistingFaces);

        PdfDictionary? xObjects = ResolveDictionary(resources.Items.TryGetValue("XObject", out PdfObject? xObjectValue) ? xObjectValue : null);
        if (xObjects == null) return;
        foreach (PdfObject value in xObjects.Items.Values) {
            if (ResolveObject(value) is not PdfStream form ||
                !string.Equals(form.Dictionary.Get<PdfName>("Subtype")?.Name, "Form", StringComparison.Ordinal) ||
                !visitedForms.Add(form)) continue;
            PdfDictionary? formResources = ResolveDictionary(form.Dictionary.Items.TryGetValue("Resources", out PdfObject? formResourceValue) ? formResourceValue : null) ?? resources;
            try {
                RegisterEmbeddedFonts(drawing, formResources, visitedForms, depth + 1, registeredFonts, preserveExistingFaces, cancellationToken);
            } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsCallStackExhaustion(exception)) {
                // The drawing walkers skip forms nested this deep. A shallower reference to the same form still
                // registers its fonts, so it is not left marked as visited.
                visitedForms.Remove(form);
            }
        }
    }

    // A graphics state can select a font that the font resources do not list (ISO 32000-1, 8.4.5).
    private IEnumerable<PdfFontResource> GetGraphicsStateFonts(PdfDictionary resources, CancellationToken cancellationToken) {
        if (ResolveDictionary(resources.Items.TryGetValue("ExtGState", out PdfObject? states) ? states : null) is not PdfDictionary declared) {
            return Array.Empty<PdfFontResource>();
        }
        var fonts = new PdfDictionary();
        foreach (PdfObject value in declared.Items.Values) {
            if (ResolveDictionary(value) is PdfDictionary state && state.Items.TryGetValue("Font", out PdfObject? selection) &&
                ResolveEffectObject(selection) is PdfArray { Items.Count: 2 } font && ResolveEffectObject(font.Items[0]) is PdfDictionary) {
                fonts.Items["F" + fonts.Items.Count.ToString(System.Globalization.CultureInfo.InvariantCulture)] = font.Items[0];
            }
        }
        if (fonts.Items.Count == 0) return Array.Empty<PdfFontResource>();
        var selected = new PdfDictionary();
        selected.Items["Font"] = fonts;
        return _fontResourceCache.GetFonts(selected, _objects, forDrawing: true, cancellationToken).Values;
    }

    private static void RegisterEmbeddedFont(OfficeDrawing drawing, PdfFontResource font,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource>? registeredFonts, bool preserveExistingFaces = false) {
        if (font.EmbeddedTrueTypeFont == null) return;
        OfficeFontInfo info = ToOfficeFontInfo(
            font.BaseFont,
            12D,
            font.DrawingFontFamily,
            font.IsBold,
            font.IsItalic);
        if (preserveExistingFaces && drawing.Fonts.Faces.Any(face =>
                string.Equals(face.FamilyName, info.FamilyName, StringComparison.OrdinalIgnoreCase) &&
                face.Style == info.Style)) return;
        if (drawing.Fonts.TryAddImmutable(info.FamilyName, font.EmbeddedTrueTypeFont, info.Style) && registeredFonts != null) {
            registeredFonts[(info.FamilyName, info.Style)] = font;
        }
    }

    private List<PdfPageDrawingElement> GetOrderedPageDrawingElements(
        double pageWidth,
        double pageHeight,
        Matrix2D pageTransform,
        TextContentParser.TextOutputBudget textOutputBudget,
        PageContentBudget pageContentBudget,
        Type3GlyphBudget type3GlyphBudget,
        PdfTextClippingBudget invocationTextClippingBudget,
        PdfTextClippingBudget patternTextClippingBudget,
        List<TextContentParser.DrawingScope> drawingScopes,
        out RenderedType3TextTracker renderedType3PaintOrders,
        CancellationToken cancellationToken = default) {
        pageContentBudget.ResolvesImageMaskPatterns = true;
        var elements = new List<PdfPageDrawingElement>();
        renderedType3PaintOrders = new RenderedType3TextTracker();
        IReadOnlyList<PdfPageVisualPrimitive> primitives = GetVisualPrimitives(
            pageWidth,
            pageHeight,
            pageTransform,
            textOutputBudget,
            pageContentBudget,
            renderedType3PaintOrders,
            type3GlyphBudget,
            invocationTextClippingBudget,
            patternTextClippingBudget,
            (placement, image, effect) => elements.Add(PdfPageDrawingElement.FromImage(placement, image, elements.Count).WithEffect(effect)),
            (primitive, effect) => elements.Add(PdfPageDrawingElement.FromPrimitive(primitive, elements.Count).WithEffect(effect)),
            (group, transform, paintOrder, contentOrderKey, effect) => elements.Add(
                PdfPageDrawingElement.FromGroup(group, transform, paintOrder, contentOrderKey, elements.Count).WithEffect(effect)),
            scaleStrokeWidthWithTransform: true,
            cancellationToken: cancellationToken,
            outlineStrokes: true);
        elements.Capacity = Math.Max(elements.Capacity, elements.Count + primitives.Count);
        for (int i = 0; i < primitives.Count; i++) {
            elements.Add(PdfPageDrawingElement.FromPrimitive(primitives[i], elements.Count));
        }

        IReadOnlyList<PdfTextSpan> spans = GetVisualTextSpans(pageHeight, pageTransform, textOutputBudget, pageContentBudget,
            cancellationCheck: cancellationToken.ThrowIfCancellationRequested, onCompletedDrawingScope: drawingScopes.Add);
        elements.Capacity = Math.Max(elements.Capacity, elements.Count + spans.Count);
        for (int i = 0; i < spans.Count; i++) {
            if (renderedType3PaintOrders.Contains(spans[i].PaintOrder, spans[i].ContentOrderKey)) continue;
            elements.Add(PdfPageDrawingElement.FromText(spans[i], elements.Count));
        }

        IReadOnlyList<PdfImagePlacement> placements = GetVisualImagePlacements(pageHeight, pageTransform, pageContentBudget,
            new PdfTextClippingBudget(_limits) { ClipsToGlyphOutlines = invocationTextClippingBudget.ClipsToGlyphOutlines });
        if (placements.Count > 0) {
            var images = new ExtractedImageLookup(GetImages(0, placements, colorizeImageMasks: true, pageContentBudget, cancellationToken: cancellationToken));
            for (int i = 0; i < placements.Count; i++) {
                PdfImagePlacement placement = placements[i];
                PdfExtractedImage? image = images.Find(placement);
                if (image != null) {
                    elements.Add(PdfPageDrawingElement.FromImage(placement, image, elements.Count));
                }
            }
        }

        SortDrawingElements(elements);
        return elements;
    }

    private static void SortDrawingElements(List<PdfPageDrawingElement> elements) {
        elements.Sort(static (left, right) => {
            if (left.ContentOrderKey != null && right.ContentOrderKey != null) {
                int contentOrder = left.ContentOrderKey.CompareTo(right.ContentOrderKey);
                if (contentOrder != 0) return contentOrder;
            }
            int order = left.PaintOrder.CompareTo(right.PaintOrder);
            return order != 0 ? order : left.Sequence.CompareTo(right.Sequence);
        });
    }

    private void AddDrawingElement(
        OfficeDrawing drawing,
        double pageHeight,
        Matrix2D pageTransform,
        PdfPageDrawingElement element,
        Dictionary<(PdfStream Group, PdfDictionary? ParentResources, OfficeSoftMaskMode Mode, OfficeColor Backdrop, Matrix2D Transform, double Width, double Height, OfficeIccRenderingIntent Intent), OfficeDrawingSoftMask> softMasks,
        HashSet<PdfStream> activeSoftMasks,
        TextContentParser.TextOutputBudget textOutputBudget,
        PageContentBudget pageContentBudget,
        Type3GlyphBudget type3GlyphBudget,
        PdfTextClippingBudget invocationTextClippingBudget,
        PdfTextClippingBudget patternTextClippingBudget,
        bool allowRedundantPageClipRemoval = false,
        CancellationToken cancellationToken = default) {
        if (element.Effect.IsDefault && element.TextClip != null) {
            OfficeDrawing clipped = TextClipReplay.CreateSurface(drawing);
            AddDrawingElementCore(clipped, pageHeight, element, invocationTextClippingBudget, pageContentBudget, allowRedundantPageClipRemoval: false, cancellationToken);
            if (clipped.Elements.Count > 0) drawing.AddClippedDrawing(clipped, 0D, 0D, element.TextClip);
            return;
        }
        if (element.Effect.IsDefault) {
            AddDrawingElementCore(drawing, pageHeight, element, invocationTextClippingBudget, pageContentBudget, allowRedundantPageClipRemoval, cancellationToken);
            return;
        }

        if (element.TextClip == null && element.Kind == PdfPageDrawingElementKind.Group &&
            element.GroupDrawing != null &&
            element.GroupTransform.TryInvert(out OfficeTransform inverseGroupTransform)) {
            OfficeDrawingSoftMask? groupSoftMask = null;
            if (element.Effect.SoftMask != null) {
                Matrix2D softMaskTransform = element.Effect.SoftMaskTransform ?? pageTransform;
                var inverseGroupMatrix = new Matrix2D(
                    inverseGroupTransform.M11,
                    inverseGroupTransform.M12,
                    inverseGroupTransform.M21,
                    inverseGroupTransform.M22,
                    inverseGroupTransform.OffsetX,
                    inverseGroupTransform.OffsetY);
                var parentDrawingFlip = new Matrix2D(1D, 0D, 0D, -1D, 0D, drawing.Height);
                var groupDrawingFlip = new Matrix2D(1D, 0D, 0D, -1D, 0D, element.GroupDrawing.Height);
                Matrix2D localSoftMaskTransform = Matrix2D.Multiply(
                    groupDrawingFlip,
                    Matrix2D.Multiply(
                        inverseGroupMatrix,
                        Matrix2D.Multiply(parentDrawingFlip, softMaskTransform)));
                groupSoftMask = GetOrCreateSoftMask(
                    element.Effect.SoftMask,
                    element.Effect.RenderingIntent,
                    element.GroupDrawing.Width,
                    element.GroupDrawing.Height,
                    localSoftMaskTransform,
                    softMasks,
                    activeSoftMasks,
                    textOutputBudget,
                    pageContentBudget,
                    type3GlyphBudget,
                    invocationTextClippingBudget,
                    patternTextClippingBudget,
                    cancellationToken);
            }
            drawing.AddEffectDrawing(
                element.GroupDrawing,
                element.GroupTransform,
                element.Effect.BlendMode,
                groupSoftMask);
            return;
        }

        // A lone non-isolated group keeps its view of the page through the surface that carries its effect.
        bool overBackdrop = element.GroupDrawing?.CompositesOverBackdrop == true;
        var isolated = new OfficeDrawing(drawing.Width, drawing.Height) {
            TextShapingProvider = drawing.TextShapingProvider,
            TextShapingLanguage = drawing.TextShapingLanguage,
            CompositesOverBackdrop = overBackdrop
        };
        isolated.Fonts.AddRange(drawing.Fonts);
        AddDrawingElementCore(isolated, pageHeight, element, invocationTextClippingBudget, pageContentBudget, allowRedundantPageClipRemoval: false, cancellationToken);
        if (isolated.Elements.Count == 0) return;
        if (element.TextClip != null) {
            OfficeDrawing content = isolated;
            isolated = new OfficeDrawing(drawing.Width, drawing.Height) {
                TextShapingProvider = drawing.TextShapingProvider,
                TextShapingLanguage = drawing.TextShapingLanguage,
                CompositesOverBackdrop = overBackdrop
            };
            isolated.AddClippedDrawing(content, 0D, 0D, element.TextClip);
        }
        OfficeDrawingSoftMask? softMask = element.Effect.SoftMask == null
            ? null
            : GetOrCreateSoftMask(
                element.Effect.SoftMask,
                element.Effect.RenderingIntent,
                drawing.Width,
                drawing.Height,
                element.Effect.SoftMaskTransform ?? pageTransform,
                softMasks,
                activeSoftMasks,
                textOutputBudget,
                pageContentBudget,
                type3GlyphBudget,
                invocationTextClippingBudget,
                patternTextClippingBudget,
                cancellationToken);
        drawing.AddEffectDrawing(isolated, OfficeTransform.Identity, element.Effect.BlendMode, softMask);
    }

    private static void AddDrawingElementCore(
        OfficeDrawing drawing,
        double pageHeight,
        PdfPageDrawingElement element,
        PdfTextClippingBudget textClippingBudget,
        PageContentBudget pageContentBudget,
        bool allowRedundantPageClipRemoval,
        CancellationToken cancellationToken) {
        switch (element.Kind) {
            case PdfPageDrawingElementKind.Primitive:
                pageContentBudget.ChargeNestedTilingPatterns(element.Primitive);
                AddVisualPrimitive(drawing, element.Primitive, textClippingBudget, allowRedundantPageClipRemoval);
                break;
            case PdfPageDrawingElementKind.Text:
                AddTextSpan(drawing, pageHeight, element.TextSpan!, pageContentBudget, cancellationToken);
                break;
            case PdfPageDrawingElementKind.Image:
                if (element.Image!.IsImageMask) pageContentBudget.ChargeNestedTilingPatterns(element.ImagePlacement!.FillPattern?.TilingPattern?.NestedPatternCount ?? 0L);
                AddImagePlacement(drawing, pageHeight, element.ImagePlacement!, element.Image!, cancellationToken);
                break;
            case PdfPageDrawingElementKind.Group:
                if (IsPlacedSharedForm(element.GroupDrawing!)) drawing.AddDrawing(element.GroupDrawing!, 0D, 0D);
                else drawing.AddEffectDrawing(element.GroupDrawing!, element.GroupTransform);
                break;
        }
    }

    private static void AddVisualPrimitive(
        OfficeDrawing drawing,
        PdfPageVisualPrimitive primitive,
        PdfTextClippingBudget textClippingBudget,
        bool allowRedundantPageClipRemoval) {
        if (primitive.CompoundStroke is PdfPageCompoundStroke compound) {
            AddCompoundPrimitive(drawing, primitive with { CompoundStroke = null }, compound.Primitive, textClippingBudget);
            return;
        }
        if (primitive.FunctionPaint != null) AddFunctionShading(drawing, primitive, textClippingBudget);
        if (primitive.FillTilingPattern != null) {
            AddTilingPatternFill(drawing, primitive, textClippingBudget);
        }

        bool hasOrdinaryFill = primitive.FillColor.HasValue || primitive.FillGradient != null || primitive.FillRadialGradient != null;
        bool hasOrdinaryStroke = primitive.StrokeWidth > 0D &&
            (primitive.StrokeColor.HasValue || primitive.StrokeGradient != null || primitive.StrokeRadialGradient != null);
        if (hasOrdinaryFill || hasOrdinaryStroke) {
            if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
                AddRectangle(drawing, primitive, allowRedundantPageClipRemoval);
            } else if (primitive.Kind == PdfPageVisualPrimitiveKind.Line) {
                AddLine(drawing, primitive, allowRedundantPageClipRemoval);
            } else if (primitive.Kind == PdfPageVisualPrimitiveKind.Path) {
                AddPath(drawing, primitive, allowRedundantPageClipRemoval);
            }
        }

        if (primitive.StrokeTilingPattern != null && primitive.StrokeWidth > 0D) {
            AddTilingPatternStroke(drawing, primitive, textClippingBudget);
        }
    }

    /// <summary>
    /// Draws the fill and the translucent stroke of one operator on a surface of their own, where the stroke takes the
    /// place of the fill it covers.
    /// </summary>
    private static void AddCompoundPrimitive(OfficeDrawing drawing, PdfPageVisualPrimitive fill, PdfPageVisualPrimitive stroke,
        PdfTextClippingBudget textClippingBudget) {
        double padding = stroke.HasStrokePaint ? GetTilingPatternStrokePadding(stroke) + 1D : 1D;
        double left = Math.Max(0D, Math.Floor(Math.Min(fill.X, stroke.X - padding)));
        double top = Math.Max(0D, Math.Floor(Math.Min(fill.Y, stroke.Y - padding)));
        double right = Math.Min(drawing.Width, Math.Max(fill.X + fill.Width, stroke.X + stroke.Width + padding));
        double bottom = Math.Min(drawing.Height, Math.Max(fill.Y + fill.Height, stroke.Y + stroke.Height + padding));
        double width = ExtentEndingAt(left, right), height = ExtentEndingAt(top, bottom);
        if (!(width > 0D) || !(height > 0D)) return;
        var group = new OfficeDrawing(width, height) { KnocksOutEarlierElements = true };
        foreach (PdfPageVisualPrimitive part in new[] { fill, stroke }) {
            var content = new OfficeDrawing(drawing.Width, drawing.Height);
            AddVisualPrimitive(content, part, textClippingBudget, allowRedundantPageClipRemoval: false);
            if (content.Elements.Count == 0) continue;
            var element = new OfficeDrawing(width, height);
            element.AddDrawingForClippedRendering(content, -left, -top, null);
            group.AddEffectDrawing(element, OfficeTransform.Identity);
        }
        if (group.Elements.Count > 0) drawing.AddEffectDrawing(group, OfficeTransform.Translate(left, top));
    }

    private void AddVisualPrimitives(OfficeDrawing drawing, double pageWidth, double pageHeight, Matrix2D pageTransform) {
        IReadOnlyList<PdfPageVisualPrimitive> primitives = GetVisualPrimitives(pageWidth, pageHeight, pageTransform);
        for (int i = 0; i < primitives.Count; i++) {
            PdfPageVisualPrimitive primitive = primitives[i];
            if (primitive.Kind == PdfPageVisualPrimitiveKind.Rectangle) {
                AddRectangle(drawing, primitive);
            } else if (primitive.Kind == PdfPageVisualPrimitiveKind.Line) {
                AddLine(drawing, primitive);
            } else if (primitive.Kind == PdfPageVisualPrimitiveKind.Path) {
                AddPath(drawing, primitive);
            }
        }
    }

    private static void AddRectangle(OfficeDrawing drawing, PdfPageVisualPrimitive primitive, bool allowRedundantPageClipRemoval = true) {
        if (!HasVisibleOverlap(primitive.X, primitive.Y, primitive.Width, primitive.Height, drawing.Width, drawing.Height)) {
            return;
        }

        OfficeShape shape = OfficeShape.Rectangle(primitive.Width, primitive.Height);
        shape.FillColor = primitive.FillColor;
        shape.FillGradient = primitive.FillGradient;
        shape.FillRadialGradient = primitive.FillRadialGradient;
        shape.StrokeColor = primitive.StrokeColor;
        shape.StrokeGradient = primitive.StrokeGradient;
        shape.StrokeRadialGradient = primitive.StrokeRadialGradient;
        shape.StrokeWidth = primitive.StrokeWidth;
        shape.StrokeDashStyle = primitive.StrokeDashStyle;
        ApplyExactStrokeDash(shape, primitive);
        shape.StrokeLineCap = primitive.StrokeLineCap;
        shape.StrokeLineJoin = primitive.StrokeLineJoin;
        ApplyStrokeStyle(shape, primitive);
        shape.FillOpacity = primitive.FillOpacity;
        shape.StrokeOpacity = primitive.StrokeOpacity;
        shape.FillRule = primitive.FillRule;
        PdfPageClipPath? clipPath = GetEffectivePageClip(primitive.ClipPath, primitive.X, primitive.Y, primitive.Width, primitive.Height, drawing.Width, drawing.Height);
        if (TryAddClippedShape(drawing, shape, primitive.X, primitive.Y, clipPath, allowRedundantPageClipRemoval)) {
            return;
        }

        if (HasPositiveArea(primitive.X, primitive.Y, primitive.Width, primitive.Height, drawing.Width, drawing.Height)) {
            drawing.AddShape(shape, primitive.X, primitive.Y);
        }
    }

    private static void ApplyStrokeStyle(OfficeShape shape, PdfPageVisualPrimitive primitive) {
        double miterLimit = primitive.StrokeMiterLimit;
        if (miterLimit >= 1D && !double.IsInfinity(miterLimit)) shape.StrokeMiterLimit = miterLimit;
        shape.StrokeHairline = primitive.IsHairlineStroke;
    }

    private static void AddLine(OfficeDrawing drawing, PdfPageVisualPrimitive primitive, bool allowRedundantPageClipRemoval = true) {
        double left = Math.Min(primitive.X1, primitive.X2);
        double top = Math.Min(primitive.Y1, primitive.Y2);
        double right = Math.Max(primitive.X1, primitive.X2);
        double bottom = Math.Max(primitive.Y1, primitive.Y2);
        double strokeHalf = Math.Max(primitive.StrokeWidth, 1D) / 2D;
        if ((NearlyEqual(left, right) && NearlyEqual(top, bottom)) ||
            !HasVisibleOverlap(left - strokeHalf, top - strokeHalf, right - left + (strokeHalf * 2D), bottom - top + (strokeHalf * 2D), drawing.Width, drawing.Height)) {
            return;
        }

        OfficeShape shape = OfficeShape.Line(primitive.X1 - left, primitive.Y1 - top, primitive.X2 - left, primitive.Y2 - top);
        shape.StrokeColor = primitive.StrokeColor;
        shape.StrokeGradient = primitive.StrokeGradient;
        shape.StrokeRadialGradient = primitive.StrokeRadialGradient;
        shape.StrokeWidth = primitive.StrokeWidth;
        shape.StrokeDashStyle = primitive.StrokeDashStyle;
        ApplyExactStrokeDash(shape, primitive);
        shape.StrokeLineCap = primitive.StrokeLineCap;
        shape.StrokeLineJoin = primitive.StrokeLineJoin;
        ApplyStrokeStyle(shape, primitive);
        shape.StrokeOpacity = primitive.StrokeOpacity;
        PdfPageClipPath? clipPath = GetEffectivePageClip(primitive.ClipPath, left - strokeHalf, top - strokeHalf, right - left + (strokeHalf * 2D), bottom - top + (strokeHalf * 2D), drawing.Width, drawing.Height);
        if (TryAddClippedShape(drawing, shape, left, top, clipPath, allowRedundantPageClipRemoval)) {
            return;
        }

        if (HasVisibleOverlap(left - strokeHalf, top - strokeHalf, right - left + (strokeHalf * 2D), bottom - top + (strokeHalf * 2D), drawing.Width, drawing.Height)) {
            drawing.AddShape(shape, left, top);
        }
    }

    private static void AddPath(OfficeDrawing drawing, PdfPageVisualPrimitive primitive, bool allowRedundantPageClipRemoval = true) {
        if (!HasVisibleOverlap(primitive.X, primitive.Y, primitive.Width, primitive.Height, drawing.Width, drawing.Height)) {
            return;
        }

        OfficeShape shape = OfficeShape.Path(primitive.PathCommands);
        shape.FillColor = primitive.FillColor;
        shape.FillGradient = primitive.FillGradient;
        shape.FillRadialGradient = primitive.FillRadialGradient;
        shape.StrokeColor = primitive.StrokeColor;
        shape.StrokeGradient = primitive.StrokeGradient;
        shape.StrokeRadialGradient = primitive.StrokeRadialGradient;
        shape.StrokeWidth = primitive.StrokeWidth;
        shape.StrokeDashStyle = primitive.StrokeDashStyle;
        ApplyExactStrokeDash(shape, primitive);
        shape.StrokeLineCap = primitive.StrokeLineCap;
        shape.StrokeLineJoin = primitive.StrokeLineJoin;
        ApplyStrokeStyle(shape, primitive);
        shape.FillOpacity = primitive.FillOpacity;
        shape.StrokeOpacity = primitive.StrokeOpacity;
        shape.FillRule = primitive.FillRule;
        PdfPageClipPath? clipPath = GetEffectivePageClip(primitive.ClipPath, primitive.X, primitive.Y, primitive.Width, primitive.Height, drawing.Width, drawing.Height);
        if (TryAddClippedShape(drawing, shape, primitive.X, primitive.Y, clipPath, allowRedundantPageClipRemoval)) {
            return;
        }

        if (HasPositiveArea(primitive.X, primitive.Y, primitive.Width, primitive.Height, drawing.Width, drawing.Height)) {
            drawing.AddShape(shape, primitive.X, primitive.Y);
        }
    }

    private static void ApplyExactStrokeDash(OfficeShape shape, PdfPageVisualPrimitive primitive) {
        if (primitive.StrokeDashPattern.HasValue && primitive.StrokeDashPattern.Value.Array.Count > 0) {
            shape.StrokeDashArray(primitive.StrokeDashPattern.Value.Array, primitive.StrokeDashPattern.Value.Phase);
        }
    }

    private static PdfPageClipPath? GetEffectivePageClip(PdfPageClipPath? clipPath, double x, double y, double width, double height, double drawingWidth, double drawingHeight) {
        PdfPageClipPath pageClip = PdfPageClipPath.Rectangle(0D, 0D, drawingWidth, drawingHeight);
        if (!clipPath.HasValue) {
            return HasPositiveArea(x, y, width, height, drawingWidth, drawingHeight) ? null : pageClip;
        }

        if (!clipPath.Value.IsRectangle) {
            return clipPath;
        }

        return IntersectClipBounds(clipPath.Value, pageClip, out PdfPageClipPath intersection)
            ? intersection
            : PdfPageClipPath.Rectangle(0D, 0D, 0D, 0D);
    }

    private static bool IntersectClipBounds(PdfPageClipPath first, PdfPageClipPath second, out PdfPageClipPath intersection) {
        double left = Math.Max(first.X, second.X);
        double top = Math.Max(first.Y, second.Y);
        double right = Math.Min(first.X + first.Width, second.X + second.Width);
        double bottom = Math.Min(first.Y + first.Height, second.Y + second.Height);
        double width = ExtentEndingAt(left, right);
        double height = ExtentEndingAt(top, bottom);
        if (width <= 0D || height <= 0D) {
            intersection = default;
            return false;
        }

        intersection = PdfPageClipPath.Rectangle(left, top, width, height);
        return true;
    }

    // right - left can round so that left + extent exceeds right by one ulp, which would place a clip fitted to the
    // drawing just outside its bounds. Shrink the extent until it ends at or before right.
    private static double ExtentEndingAt(double start, double end) {
        double extent = end - start;
        for (int attempt = 0; attempt < 8 && extent > 0D && start + extent > end; attempt++) {
            extent -= Math.Max(start + extent - end, Math.Abs(end) * 1E-16);
        }
        return extent;
    }

    private static bool TryAddClippedShape(
        OfficeDrawing drawing,
        OfficeShape shape,
        double x,
        double y,
        PdfPageClipPath? clipPath,
        bool allowRedundantPageClipRemoval) {
        if (!clipPath.HasValue) {
            return false;
        }

        PdfPageClipPath clip = clipPath.Value;
        if (clip.Width <= 0D || clip.Height <= 0D) {
            return true;
        }

        if (!TryFitClipToDrawing(clip, drawing.Width, drawing.Height, out PdfPageClipPath drawingClip)) {
            return true;
        }

        clip = drawingClip;
        if (allowRedundantPageClipRemoval &&
            clip.IsRectangle &&
            CanDropRedundantClipForEditableShape(shape) &&
            ContainsShapeBounds(clip, shape, x, y) &&
            (shape.Kind == OfficeShapeKind.Line ||
                HasPositiveArea(x, y, shape.Width, shape.Height, drawing.Width, drawing.Height))) {
            // An enclosing rectangular clip adds no visible constraint to this
            // top-level ordinary shape. Keeping it would force the shape into a
            // clipped group and prevent editable-format recovery.
            // Filled geometry must also satisfy its insertion bounds: tolerance
            // at a rounded page edge must not remove the clip that retains it.
            return false;
        }

        OfficeClipPath? localClip = clip.ToOfficeClipPath(x, y);
        if (localClip != null && HasPositiveArea(x, y, shape.Width, shape.Height, drawing.Width, drawing.Height)) {
            shape.ClipPath = localClip;
            return false;
        }

        OfficeClipPath? groupClip = clip.ToOfficeClipPath(clip.X, clip.Y);
        if (groupClip == null) {
            return false;
        }

        double localX = x - clip.X;
        double localY = y - clip.Y;
        double shapeX = localX;
        double shapeY = localY;
        if (shapeX < 0D || shapeY < 0D) {
            double translatedX = Math.Max(0D, shapeX);
            double translatedY = Math.Max(0D, shapeY);
            double offsetX = shapeX - translatedX;
            double offsetY = shapeY - translatedY;
            shape = shape.Clone();
            OfficeTransform offsetTransform = OfficeTransform.Translate(offsetX, offsetY);
            shape.Transform = shape.Transform.HasValue ? offsetTransform.Then(shape.Transform.Value) : offsetTransform;
            shapeX = translatedX;
            shapeY = translatedY;
        }

        double innerWidth = Math.Max(clip.Width, shapeX + shape.Width);
        double innerHeight = Math.Max(clip.Height, shapeY + shape.Height);
        var innerDrawing = new OfficeDrawing(innerWidth, innerHeight);
        innerDrawing.AddShape(shape, shapeX, shapeY);
        drawing.AddClippedDrawing(innerDrawing, clip.X, clip.Y, groupClip);
        return true;
    }

    private static bool CanDropRedundantClipForEditableShape(OfficeShape shape) =>
        (shape.Kind is OfficeShapeKind.Rectangle or
            OfficeShapeKind.RoundedRectangle or
            OfficeShapeKind.Ellipse or
            OfficeShapeKind.Line) &&
        shape.FillGradient == null &&
        shape.FillRadialGradient == null &&
        shape.StrokeGradient == null &&
        shape.StrokeRadialGradient == null;

    private static bool ContainsShapeBounds(
        PdfPageClipPath clip,
        OfficeShape shape,
        double x,
        double y) {
        const double tolerance = 0.001D;
        bool hasStroke = shape.StrokeColor.HasValue ||
            shape.StrokeGradient != null ||
            shape.StrokeRadialGradient != null;
        double strokePadding = hasStroke ? Math.Max(1D, shape.StrokeWidth) / 2D : 0D;
        return shape.Width >= 0D &&
            shape.Height >= 0D &&
            x - strokePadding >= clip.X - tolerance &&
            y - strokePadding >= clip.Y - tolerance &&
            x + shape.Width + strokePadding <= clip.X + clip.Width + tolerance &&
            y + shape.Height + strokePadding <= clip.Y + clip.Height + tolerance;
    }

    private IReadOnlyList<PdfPageVisualPrimitive> GetVisualPrimitives(
        double pageWidth,
        double pageHeight,
        Matrix2D pageTransform,
        TextContentParser.TextOutputBudget? textOutputBudget = null,
        PageContentBudget? pageContentBudget = null,
        RenderedType3TextTracker? renderedType3PaintOrders = null,
        Type3GlyphBudget? type3GlyphBudget = null,
        PdfTextClippingBudget? invocationTextClippingBudget = null,
        PdfTextClippingBudget? patternTextClippingBudget = null,
        Action<PdfImagePlacement, PdfExtractedImage, PdfPageDrawingEffect>? type3ImageVisitor = null,
        Action<PdfPageVisualPrimitive, PdfPageDrawingEffect>? type3PrimitiveVisitor = null,
        Action<OfficeDrawing, OfficeTransform, double, PdfContentOrderKey?, PdfPageDrawingEffect>? type3GroupVisitor = null,
        bool scaleStrokeWidthWithTransform = false,
        bool outlineStrokes = false,
        bool skipType3Text = false,
        CancellationToken cancellationToken = default) {
        var primitives = new PdfChunkedList<PdfPageVisualPrimitive>();
        VisitVisualPrimitives(primitives.Add, pageWidth, pageHeight, pageTransform, textOutputBudget, pageContentBudget,
            renderedType3PaintOrders, type3GlyphBudget, invocationTextClippingBudget, patternTextClippingBudget,
            type3ImageVisitor, type3PrimitiveVisitor, type3GroupVisitor, scaleStrokeWidthWithTransform, outlineStrokes, skipType3Text, cancellationToken);
        return primitives.Count == 0 ? Array.Empty<PdfPageVisualPrimitive>() : primitives;
    }

    /// <summary>Visits, in paint order, the primitives <see cref="GetVisualPrimitives"/> would return, without keeping them.</summary>
    private void VisitVisualPrimitives(
        Action<PdfPageVisualPrimitive> visitor,
        double pageWidth,
        double pageHeight,
        Matrix2D pageTransform,
        TextContentParser.TextOutputBudget? textOutputBudget,
        PageContentBudget? pageContentBudget,
        RenderedType3TextTracker? renderedType3PaintOrders,
        Type3GlyphBudget? type3GlyphBudget,
        PdfTextClippingBudget? invocationTextClippingBudget,
        PdfTextClippingBudget? patternTextClippingBudget,
        Action<PdfImagePlacement, PdfExtractedImage, PdfPageDrawingEffect>? type3ImageVisitor,
        Action<PdfPageVisualPrimitive, PdfPageDrawingEffect>? type3PrimitiveVisitor,
        Action<OfficeDrawing, OfficeTransform, double, PdfContentOrderKey?, PdfPageDrawingEffect>? type3GroupVisitor,
        bool scaleStrokeWidthWithTransform,
        bool outlineStrokes,
        bool skipType3Text,
        CancellationToken cancellationToken) {
        textOutputBudget ??= CreateTextOutputBudget();
        pageContentBudget ??= new PageContentBudget(this, cancellationToken);
        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        var activeForms = new HashSet<PdfStream>();
        var activeType3Glyphs = new HashSet<PdfStream>();
        renderedType3PaintOrders ??= new RenderedType3TextTracker();
        type3GlyphBudget ??= new Type3GlyphBudget(_limits.MaxType3GlyphInvocationsPerPage);
        var tilingPatternResourceCache = new TilingPatternResourceCache(cancellationToken);
        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        if (content.Length > 0) {
            CollectVisualPrimitivesAndForms(
                content,
                pageResources,
                pageTransform,
                pageWidth,
                pageHeight,
                visitor,
                activeForms,
                activeType3Glyphs: activeType3Glyphs,
                renderedType3PaintOrders: renderedType3PaintOrders,
                type3GlyphBudget: type3GlyphBudget,
                skipType3Text: skipType3Text,
                type3ImageVisitor: type3ImageVisitor,
                type3PrimitiveVisitor: type3PrimitiveVisitor,
                type3GroupVisitor: type3GroupVisitor,
                tilingPatternResourceCache: tilingPatternResourceCache,
                textOutputBudget: textOutputBudget,
                invocationTextClippingBudget: invocationTextClippingBudget,
                patternTextClippingBudget: patternTextClippingBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                // The page's own content shares the cached root analysis with text, image and count reads.
                invokedResourceNames: GetRootInvokedResourceNames(content, pageResources,
                    pageContentBudget.CancellationToken.ThrowIfCancellationRequested),
                scaleStrokeWidthWithTransform: scaleStrokeWidthWithTransform,
                outlineStrokes: outlineStrokes);
        }
    }

    /// <summary>
    /// Visits the identity-transform primitives an <see cref="GetIdentityVisualPrimitives(CancellationToken)"/> would return, under the
    /// same limits, without the letters of Type 3 fonts and without keeping them: for readers that need a few properties
    /// of some primitives.
    /// </summary>
    internal void VisitIdentityVisualPrimitives(Action<PdfPageVisualPrimitive> visitor, CancellationToken cancellationToken) {
        (double width, double height) = GetVisualPageSize();
        VisitVisualPrimitives(visitor, width, height, GetVisualPageTransform(), textOutputBudget: null, pageContentBudget: null,
            renderedType3PaintOrders: null, new Type3GlyphBudget(_limits.MaxType3GlyphInvocationsPerPage),
            invocationTextClippingBudget: null, patternTextClippingBudget: null, type3ImageVisitor: null,
            type3PrimitiveVisitor: null, type3GroupVisitor: null, scaleStrokeWidthWithTransform: false,
            outlineStrokes: false, skipType3Text: true, cancellationToken);
    }

    internal IReadOnlyList<PdfPageVisualPrimitive> GetIdentityVisualPrimitives(CancellationToken cancellationToken = default) =>
        GetIdentityVisualPrimitives(scaleStrokeWidthWithTransform: false, cancellationToken: cancellationToken);

    /// <param name="scaleStrokeWidthWithTransform">Whether stroke widths follow the page's transform.</param>
    /// <param name="skipType3Text">Whether to leave out what the glyphs of Type 3 fonts paint, which is text to a reader.</param>
    /// <param name="cancellationToken">Stops the pass.</param>
    internal IReadOnlyList<PdfPageVisualPrimitive> GetIdentityVisualPrimitives(bool scaleStrokeWidthWithTransform,
        bool skipType3Text = false, CancellationToken cancellationToken = default) {
        (double width, double height) = GetVisualPageSize();
        return GetVisualPrimitives(width, height, GetVisualPageTransform(), cancellationToken: cancellationToken,
            scaleStrokeWidthWithTransform: scaleStrokeWidthWithTransform, skipType3Text: skipType3Text);
    }

    private void CollectVisualPrimitivesAndForms(
        PdfContentSource content,
        PdfDictionary? resources,
        Matrix2D baseTransform,
        double pageWidth,
        double pageHeight,
        Action<PdfPageVisualPrimitive> primitiveVisitor,
        HashSet<PdfStream> activeForms,
        HashSet<PdfStream>? activeType3Glyphs = null,
        RenderedType3TextTracker? renderedType3PaintOrders = null,
        Type3GlyphBudget? type3GlyphBudget = null,
        double paintOrderBase = 0D,
        double paintOrderScale = 1D,
        double paintOrderOffset = 0D,
        PdfPageClipPath? initialClipPath = null,
        OfficeColor? initialFillColor = null,
        PdfPageColorSpace initialFillColorSpace = default,
        PdfPagePatternSelection? initialFillPattern = null,
        PdfPageColorSpace? initialFillPatternBaseColorSpace = null,
        double? initialFillOpacity = null,
        OfficeColor? initialStrokeColor = null,
        PdfPageColorSpace initialStrokeColorSpace = default,
        PdfPagePatternSelection? initialStrokePattern = null,
        PdfPageColorSpace? initialStrokePatternBaseColorSpace = null,
        double? initialStrokeOpacity = null,
        double? initialStrokeWidth = null,
        OfficeStrokeDashStyle? initialStrokeDashStyle = null,
        OfficeStrokeLineCap? initialStrokeLineCap = null,
        OfficeStrokeLineJoin? initialStrokeLineJoin = null,
        int contentNestingDepth = 0,
        bool includeTilingPatterns = true,
        bool retainPrimitiveData = true,
        bool requireSupportedType3Content = false,
        bool allowSupportedType3Patterns = false,
        bool allowSupportedType3TransparencyGroups = false,
        bool requireNestedType3Uncolored = false,
        bool skipType3Text = false,
        Action<string>? unrenderedPatternVisitor = null,
        Action<PdfImagePlacement, PdfExtractedImage, PdfPageDrawingEffect>? type3ImageVisitor = null,
        Action<PdfPageVisualPrimitive, PdfPageDrawingEffect>? type3PrimitiveVisitor = null,
        Action<OfficeDrawing, OfficeTransform, double, PdfContentOrderKey?, PdfPageDrawingEffect>? type3GroupVisitor = null,
        Action<PdfPageGraphicsStateResource, Matrix2D, OfficeColor, OfficeColor, bool, bool, int>? graphicsStateVisitor = null,
        TilingPatternResourceCache? tilingPatternResourceCache = null,
        TextContentParser.TextOutputBudget? textOutputBudget = null,
        PdfTextClippingBudget? invocationTextClippingBudget = null,
        PdfTextClippingBudget? patternTextClippingBudget = null,
        PageContentBudget? pageContentBudget = null,
        PdfContentOrderKey? contentOrderPrefix = null,
        OfficeIccRenderingIntent initialRenderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PdfPaintColorSelection? initialFillColorSelection = null,
        PdfPaintColorSelection? initialStrokeColorSelection = null,
        PdfStrokeDashPattern? initialStrokeDashPattern = null,
        PdfPageInvokedResourceNames? invokedResourceNames = null,
        bool scaleStrokeWidthWithTransform = false,
        bool outlineStrokes = false,
        double? initialStrokeMiterLimit = null,
        PdfTextStateSnapshot? initialTextState = null, PdfFontResourceSet? inheritedFontResources = null) {
        EnsureContentNestingBudget(contentNestingDepth);
        pageContentBudget ??= new PageContentBudget(this);
        invocationTextClippingBudget ??= new PdfTextClippingBudget(_limits);
        patternTextClippingBudget ??= new PdfTextClippingBudget(_limits);
        activeType3Glyphs ??= new HashSet<PdfStream>();
        renderedType3PaintOrders ??= new RenderedType3TextTracker();
        type3GlyphBudget ??= new Type3GlyphBudget(_limits.MaxType3GlyphInvocationsPerPage);
        PdfPageInvokedResourceNames invokedResources = invokedResourceNames ?? GetInvokedResourceNames(
            content, resources, pageContentBudget.CancellationToken.ThrowIfCancellationRequested);
        // Unpacking embedded fonts is the largest part of reading a small page. Paths need none, so only a page
        // whose text can matter to one of the passes below asks for them.
        PdfFontResourceSet LoadFonts(bool forDrawing) => _fontResourceCache.GetOrCreate(resources, _objects, forDrawing,
            cancellationToken: pageContentBudget.CancellationToken);
        bool fontsForDrawing = requireSupportedType3Content || unrenderedPatternVisitor != null || graphicsStateVisitor != null ||
            NeedsFontsBesideText(resources, invokedResources);
        PdfFontResourceSet fontResources = inheritedFontResources ?? LoadFonts(fontsForDrawing);
        // Text without a CID in a predefined CMap is refused on pages that paint images or forms.
        bool checksPredefinedText = invokedResources.HasObjectPaint && fontResources.Fonts.Values.Any(static font => font.PredefinedCMap != null);
        if (checksPredefinedText && !fontsForDrawing && inheritedFontResources == null) fontResources = LoadFonts(forDrawing: true);
        Dictionary<string, PdfFontResource> fonts = fontResources.Fonts;
        Dictionary<string, Func<byte[], double>> widthProviders = fontResources.WidthProviders;
        Dictionary<string, PdfPageGraphicsStateResource> graphicsStateResources =
            GetGraphicsStateResources(resources, pageContentBudget, fontResources.Decoders, widthProviders, fonts);
        PdfPageOptionalContentVisibility? optionalContentVisibility = GetOptionalContentVisibility(resources);
        Dictionary<string, PdfPageColorSpace> colorSpaceResources = GetColorSpaceResources(resources, invokedResources.ColorSpaces, pageContentBudget);
        Dictionary<string, PdfPageColorSpace> patternBaseColorSpaces = GetPatternBaseColorSpaceResources(resources, invokedResources.ColorSpaces, pageContentBudget);
        var invokedPatternNames = new HashSet<string>(StringComparer.Ordinal);
        var invokedPatternIntents = new HashSet<(string Name, OfficeIccRenderingIntent Intent)>();
        var invokedShadingNames = new HashSet<string>(StringComparer.Ordinal);
        var invokedShadingIntents = new HashSet<(string Name, OfficeIccRenderingIntent Intent)>();
        var type3PaintChannelCache = new Type3PaintChannelCache();
        var activeType3PaintChannelStreams = new HashSet<PdfStream>();
        bool hasType3Fonts = fonts.Values.Any(static font => font.Type3 != null);
        // Discovery collects the names of the patterns and shadings to prepare from the resources, and checks predefined text.
        bool declaresPatternsOrShadings = resources?.Items.ContainsKey("Pattern") == true || resources?.Items.ContainsKey("Shading") == true;
        if (declaresPatternsOrShadings || checksPredefinedText) _ = PdfPageXObjectInvocationParser.Parse(
                content,
                baseTransform,
                pageHeight,
                graphicsStateResources,
                colorSpaceResources,
                optionalContentVisibility,
                paintOrderBase: paintOrderBase,
                paintOrderScale: paintOrderScale,
                paintOrderOffset: paintOrderOffset,
                initialClipPath: initialClipPath,
                initialFillColor: initialFillColor,
                initialFillColorSpace: initialFillColorSpace,
                initialFillOpacity: initialFillOpacity,
                initialStrokeColor: initialStrokeColor,
                initialStrokeColorSpace: initialStrokeColorSpace,
                initialStrokeOpacity: initialStrokeOpacity,
                initialStrokeWidth: initialStrokeWidth,
                initialStrokeDashStyle: initialStrokeDashStyle,
                initialStrokeLineCap: initialStrokeLineCap,
                initialStrokeLineJoin: initialStrokeLineJoin,
                maxOperations: _limits.MaxContentOperations,
                maxNestingDepth: _limits.MaxContentNestingDepth,
                maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
                maxOperands: _limits.MaxContentOperands,
                fonts: fonts,
                fontWidthProviders: widthProviders,
                patternInvocationVisitor: includeTilingPatterns ? name => invokedPatternNames.Add(name) : null,
                patternInvocationWithIntentVisitor: includeTilingPatterns ? (name, intent) => invokedPatternIntents.Add((name, intent)) : null,
                visibleShadingVisitor: name => invokedShadingNames.Add(name),
                visibleShadingWithIntentVisitor: (name, intent) => invokedShadingIntents.Add((name, intent)),
                patternBaseColorSpaces: patternBaseColorSpaces,
                initialFillPattern: initialFillPattern,
                initialFillPatternBaseColorSpace: initialFillPatternBaseColorSpace,
                initialStrokePattern: initialStrokePattern,
                initialStrokePatternBaseColorSpace: initialStrokePatternBaseColorSpace,
                // Skipped letters matter here only for the pattern they are painted with.
                type3PaintChannelResolver: glyph => skipType3Text && glyph.FillPattern == null && glyph.StrokePattern == null
                    ? PdfType3PaintChannels.Both
                    : ResolveType3PaintChannels(
                    glyph,
                    type3PaintChannelCache,
                    activeType3PaintChannelStreams,
                    pageContentBudget,
                    type3GlyphBudget),
                xObjectPaintChannelResolver: (name, paintState) => ResolveXObjectPaintChannels(
                    resources,
                    name,
                    paintState,
                    pageWidth,
                    pageHeight,
                    type3PaintChannelCache,
                    activeType3PaintChannelStreams,
                    pageContentBudget,
                    type3GlyphBudget),
                pageWidth: pageWidth,
                textClippingBudget: patternTextClippingBudget,
                initialRenderingIntent: initialRenderingIntent,
                initialFillColorSelection: initialFillColorSelection,
                initialStrokeColorSelection: initialStrokeColorSelection,
                outputIntentColorTransform: EffectiveOutputIntentColorTransform,
                operationCheck: pageContentBudget.CancellationToken.ThrowIfCancellationRequested,
                initialTextState: initialTextState,
                collectInvocations: false);
        Dictionary<string, PdfPageShadingPatternResource> shadingPatternResources = GetShadingPatternResources(
            resources,
            invokedPatternNames,
            invokedPatternIntents,
            pageContentBudget);
        Dictionary<string, PdfPageShadingResource> shadingResources = GetShadingResources(
            resources,
            invokedShadingNames,
            invokedShadingIntents,
            pageContentBudget);
        Dictionary<string, PdfPageTilingPatternResource>? tilingPatternResources = includeTilingPatterns
            ? GetTilingPatternResources(
                resources,
                invokedPatternNames,
                tilingPatternResourceCache,
                textOutputBudget,
                pageContentBudget,
                type3GlyphBudget,
                requireSupportedType3Content,
                contentNestingDepth,
                allowNestedPatternContent: allowSupportedType3Patterns || !requireSupportedType3Content,
                invocationTextClippingBudget: invocationTextClippingBudget,
                patternTextClippingBudget: patternTextClippingBudget,
                invokedPatternIntents: invokedPatternIntents,
                paintTransform: baseTransform)
            : null;
        PdfContentSource transformedContent = WrapReusedContentWithTransform(content, baseTransform, out int transformedContentOffset);
        Action<PdfPageVisualPrimitive> currentPrimitiveVisitor = contentOrderPrefix == null
            ? primitiveVisitor
            : primitive => primitiveVisitor(primitive.WithContentOrderKey(contentOrderPrefix.Append(primitive.SourceOperatorIndex - transformedContentOffset)));
        _ = PdfPageContentVisualParser.Parse(
            transformedContent,
            pageWidth,
            pageHeight,
            graphicsStateResources,
            colorSpaceResources,
            shadingResources,
            shadingPatternResources,
            tilingPatternResources,
            optionalContentVisibility,
            paintOrderBase,
            paintOrderScale,
            paintOrderOffset - transformedContentOffset,
            initialClipPath,
            initialFillColor,
            initialFillColorSpace,
            initialFillOpacity,
            initialStrokeColor,
            initialStrokeColorSpace,
            initialStrokeOpacity,
            initialStrokeWidth,
            initialStrokeDashStyle,
            initialStrokeLineCap,
            initialStrokeLineJoin,
            maxOperations: _limits.MaxContentOperations,
            patternBaseColorSpaces: patternBaseColorSpaces,
            maxNestingDepth: _limits.MaxContentNestingDepth,
            maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
            maxOperands: _limits.MaxContentOperands,
            strokeDashProjectionConsumer: pageContentBudget.ChargeStrokeDashProjection,
            primitiveVisitor: currentPrimitiveVisitor,
            retainPrimitiveData: retainPrimitiveData,
            scaleStrokeWidthWithTransform: requireSupportedType3Content || scaleStrokeWidthWithTransform,
            unsupportedShadingTransformVisitor: requireSupportedType3Content
                ? type3GlyphBudget.RecordFailure
                : null,
            requireExactType3ShadingProjection: requireSupportedType3Content,
            authoredShadingInvocationVisitor: requireSupportedType3Content
                ? name => {
                    if (requireNestedType3Uncolored ||
                        !shadingResources.TryGetValue(name, out PdfPageShadingResource shading) ||
                        !shading.SupportsExactType3Projection) {
                        type3GlyphBudget.RecordFailure();
                    }
                }
                : null,
            unrenderedShadingVisitor: requireSupportedType3Content
                ? _ => type3GlyphBudget.RecordFailure()
                : null,
            // A word that is no operator paints nothing; it does not make the rest of the glyph unusable.
            unsupportedOperatorVisitor: requireSupportedType3Content
                ? name => {
                    if (PdfContentOperators.IsStandard(name)) type3GlyphBudget.RecordFailure();
                }
                : null,
            initialFillPattern: initialFillPattern,
            initialStrokePattern: initialStrokePattern,
            textClippingBudget: invocationTextClippingBudget,
            initialRenderingIntent: initialRenderingIntent,
            initialFillColorSelection: initialFillColorSelection,
            initialStrokeColorSelection: initialStrokeColorSelection,
            outputIntentColorTransform: EffectiveOutputIntentColorTransform,
            inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
            initialStrokeDashPattern: initialStrokeDashPattern,
            operationCheck: pageContentBudget.CancellationToken.ThrowIfCancellationRequested,
            contentTransform: baseTransform,
            initialMiterLimit: initialStrokeMiterLimit,
            outlineStrokes: outlineStrokes,
            strokeOutlineBudget: pageContentBudget.StrokeOutlineBudget);

        // Primitive extraction already applied the graphics state and clipping.
        // Without invoked forms, Type 3 paint or observers this pass has no output.
        if (!(invokedResources.HasObjectPaint && HasFormXObjects(resources)) && !hasType3Fonts && !requireSupportedType3Content &&
            unrenderedPatternVisitor == null && graphicsStateVisitor == null) return;

        foreach (PdfPageXObjectInvocation invocation in PdfPageXObjectInvocationParser.Parse(
                     content,
                     baseTransform,
                     pageHeight,
                     graphicsStateResources,
                     colorSpaceResources,
                      optionalContentVisibility,
                      paintOrderBase: paintOrderBase,
                      paintOrderScale: paintOrderScale,
                      paintOrderOffset: paintOrderOffset,
                      initialClipPath: initialClipPath,
                      initialFillColor: initialFillColor,
                      initialFillColorSpace: initialFillColorSpace,
                      initialFillOpacity: initialFillOpacity,
                      initialStrokeColor: initialStrokeColor,
                      initialStrokeColorSpace: initialStrokeColorSpace,
                      initialStrokeOpacity: initialStrokeOpacity,
                      initialStrokeWidth: initialStrokeWidth,
                      initialStrokeDashStyle: initialStrokeDashStyle,
                      initialStrokeLineCap: initialStrokeLineCap,
                      initialStrokeLineJoin: initialStrokeLineJoin,
                      initialStrokeMiterLimit: initialStrokeMiterLimit,
                      initialRenderingIntent: initialRenderingIntent,
                      initialFillColorSelection: initialFillColorSelection,
                      initialStrokeColorSelection: initialStrokeColorSelection,
                      outputIntentColorTransform: EffectiveOutputIntentColorTransform,
                      maxOperations: _limits.MaxContentOperations,
                      maxNestingDepth: _limits.MaxContentNestingDepth,
                      isForm: name => TryGetFormStream(resources, name, out _),
                      maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
                      maxOperands: _limits.MaxContentOperands,
                      fonts: fonts,
                      fontWidthProviders: widthProviders,
                      type3TextVisitor: invocation => {
                          if (skipType3Text) return true;
                          if (requireNestedType3Uncolored) {
                              for (int glyphIndex = 0; glyphIndex < invocation.Glyphs.Count; glyphIndex++) {
                                  if (invocation.Glyphs[glyphIndex].Font.Type3 is not PdfType3FontResource nestedType3 ||
                                      !nestedType3.IsUncolored) {
                                      type3GlyphBudget.RecordFailure();
                                      return false;
                                  }
                              }
                          }
                          int glyphContentNestingDepth = activeType3Glyphs.Count == 0
                              ? contentNestingDepth + 1
                              : contentNestingDepth;
                          bool rendered = RenderType3TextInvocation(
                              invocation,
                              pageWidth,
                              pageHeight,
                              primitiveVisitor,
                              activeForms,
                              activeType3Glyphs,
                              type3GlyphBudget,
                              paintOrderScale,
                              includeTilingPatterns,
                              retainPrimitiveData,
                              tilingPatternResourceCache,
                              textOutputBudget,
                              invocationTextClippingBudget,
                              patternTextClippingBudget,
                              pageContentBudget,
                              glyphContentNestingDepth,
                              type3ImageVisitor,
                              type3PrimitiveVisitor,
                              type3GroupVisitor,
                              contentOrderPrefix?.Append(invocation.SourceOperatorIndex));
                          if (!rendered && !requireSupportedType3Content) {
                              rendered = TryRenderType3GlyphDrawings(
                                  invocation, pageWidth, pageHeight, paintOrderScale, type3GlyphBudget, tilingPatternResourceCache,
                                  textOutputBudget, pageContentBudget, contentNestingDepth, type3GroupVisitor,
                                  contentOrderPrefix?.Append(invocation.SourceOperatorIndex));
                          }
                          if (!rendered) type3GlyphBudget.RecordFailure();
                          return rendered;
                      },
                      renderedType3PaintOrders: renderedType3PaintOrders,
                      type3GlyphBudgetConsumer: type3GlyphBudget.Consume,
                      unsupportedTextVisitor: requireSupportedType3Content ? type3GlyphBudget.RecordFailure : null,
                      unsupportedGraphicsEffectVisitor: requireSupportedType3Content ? type3GlyphBudget.RecordFailure : null,
                      unsupportedColorVisitor: requireSupportedType3Content ? type3GlyphBudget.RecordFailure : null,
                      patternInvocationVisitor: requireSupportedType3Content || unrenderedPatternVisitor != null
                          ? name => {
                              unrenderedPatternVisitor?.Invoke(name);
                              if ((initialFillPattern.HasValue && string.Equals(initialFillPattern.Value.Name, name, StringComparison.Ordinal)) ||
                                  (initialStrokePattern.HasValue && string.Equals(initialStrokePattern.Value.Name, name, StringComparison.Ordinal))) {
                                  return;
                              }
                              if (!allowSupportedType3Patterns ||
                                  !(shadingPatternResources.ContainsKey(name) || tilingPatternResources?.ContainsKey(name) == true)) {
                                  if (requireSupportedType3Content) type3GlyphBudget.RecordFailure();
                              }
                          }
                          : null,
                      authoredPatternInvocationVisitor: requireNestedType3Uncolored
                          ? _ => type3GlyphBudget.RecordFailure()
                          : null,
                      graphicsStateVisitor: graphicsStateVisitor == null
                          ? null
                          : (state, stateTransform, fillColor, strokeColor, hasFillPattern, hasStrokePattern) =>
                              graphicsStateVisitor(
                                  state,
                                  stateTransform,
                                  fillColor,
                                  strokeColor,
                                  hasFillPattern,
                                  hasStrokePattern,
                                  contentNestingDepth),
                      allowSupportedGraphicsEffects: requireSupportedType3Content,
                      patternBaseColorSpaces: patternBaseColorSpaces,
                      initialFillPattern: initialFillPattern,
                      initialFillPatternBaseColorSpace: initialFillPatternBaseColorSpace,
                      initialStrokePattern: initialStrokePattern,
                      initialStrokePatternBaseColorSpace: initialStrokePatternBaseColorSpace,
                      tilingPatterns: tilingPatternResources,
                      shadingPatterns: shadingPatternResources,
                      // What a glyph program paints with matters only to the observers and the drawn glyphs.
                      type3PaintChannelResolver: skipType3Text && !requireSupportedType3Content &&
                          unrenderedPatternVisitor == null && graphicsStateVisitor == null ? null : glyph => ResolveType3PaintChannels(
                          glyph,
                          type3PaintChannelCache,
                          activeType3PaintChannelStreams,
                          pageContentBudget,
                          type3GlyphBudget),
                      xObjectPaintChannelResolver: (name, paintState) => ResolveXObjectPaintChannels(
                          resources,
                          name,
                          paintState,
                          pageWidth,
                          pageHeight,
                          type3PaintChannelCache,
                          activeType3PaintChannelStreams,
                          pageContentBudget,
                          type3GlyphBudget),
                      softMaskVisibilityResolver: (softMask, transform, fillColor, strokeColor, hasFillPattern, hasStrokePattern) =>
                          LuminositySoftMaskDependsOnInheritedPaint(softMask, fillColor, strokeColor, hasFillPattern, hasStrokePattern, pageContentBudget) ||
                          !IsSoftMaskEntirelyTransparent(
                              softMask,
                              transform,
                              resources,
                              pageWidth,
                              pageHeight,
                              type3PaintChannelCache,
                              activeType3PaintChannelStreams,
                              pageContentBudget,
                              type3GlyphBudget,
                              contentNestingDepth + 1),
                      invalidPatternSelectionVisitor: requireSupportedType3Content
                          ? type3GlyphBudget.RecordFailure
                          : null,
                      pageWidth: pageWidth,
                      contentOrderPrefix: contentOrderPrefix,
                      textClippingBudget: invocationTextClippingBudget,
                      initialStrokeDashPattern: initialStrokeDashPattern,
                      operationCheck: pageContentBudget.CancellationToken.ThrowIfCancellationRequested,
                      initialTextState: initialTextState)) {
            if (!TryGetFormStream(resources, invocation.Name, out PdfStream formStream)) {
                if (requireSupportedType3Content && invocation.InlineImage == null && !TryGetImageXObject(resources, invocation.Name, out _, out _)) {
                    type3GlyphBudget.RecordFailure();
                }
                continue;
            }

            if (optionalContentVisibility != null &&
                formStream.Dictionary.Items.TryGetValue("OC", out PdfObject? optionalContent) &&
                optionalContentVisibility.IsHidden(optionalContent)) continue;

            if (requireSupportedType3Content &&
                ResolveXObjectPaintChannels(
                    resources,
                    invocation.Name,
                    invocation.PaintState,
                    pageWidth,
                    pageHeight,
                    type3PaintChannelCache,
                    activeType3PaintChannelStreams,
                    pageContentBudget,
                    type3GlyphBudget) == PdfType3PaintChannels.None) {
                continue;
            }

            if (requireSupportedType3Content &&
                formStream.Dictionary.Items.TryGetValue("OC", out PdfObject? formOptionalContentObject) &&
                ResolveEffectObject(formOptionalContentObject) is not PdfNull) {
                type3GlyphBudget.RecordFailure();
                continue;
            }

            if (requireSupportedType3Content &&
                ResolveEffectObject(formStream.Dictionary.Items.TryGetValue("Type", out PdfObject? formTypeObject) ? formTypeObject : null) is not PdfName { Name: "XObject" }) {
                type3GlyphBudget.RecordFailure();
                continue;
            }

            if (!activeForms.Add(formStream)) {
                if (requireSupportedType3Content) type3GlyphBudget.RecordFailure();
                continue;
            }

            try {
                PdfDictionary formDictionary = formStream.Dictionary;
                bool isType3TransparencyGroup = false;
                if (requireSupportedType3Content &&
                    !TryClassifyType3TransparencyGroup(formDictionary, out isType3TransparencyGroup)) {
                    type3GlyphBudget.RecordFailure();
                    continue;
                }
                if (requireSupportedType3Content &&
                    !isType3TransparencyGroup &&
                    !TryReadExactType3FormBox(formDictionary, out _)) {
                    type3GlyphBudget.RecordFailure();
                    continue;
                }
                PdfDictionary? formResources;
                if (requireSupportedType3Content) {
                    if (!TryResolveStrictResources(formDictionary, resources, out formResources)) {
                        type3GlyphBudget.RecordFailure();
                        continue;
                    }
                } else {
                    formResources = ResolveDictionary(formDictionary.Items.TryGetValue("Resources", out PdfObject? resourcesObject) ? resourcesObject : null) ?? resources;
                }
                Matrix2D formTransform;
                if (requireSupportedType3Content) {
                    if (!TryReadFormMatrix(formDictionary, out Matrix2D authoredFormMatrix)) {
                        type3GlyphBudget.RecordFailure();
                        continue;
                    }
                    formTransform = Matrix2D.Multiply(invocation.Transform, authoredFormMatrix);
                } else {
                    formTransform = ApplyFormMatrix(invocation.Transform, formDictionary);
                }
                PdfContentOrderKey? formOrderPrefix = contentOrderPrefix?.Append(invocation.SourceOperatorIndex);
                bool projectsType3TransparencyGroup = requireSupportedType3Content && isType3TransparencyGroup;
                if (projectsType3TransparencyGroup) {
                    if ((invocation.FillOpacity ?? 1D) <= 0D) {
                        continue;
                    }
                    Type3TransparencyGroupDrawingResult boundsResult = TryGetVisibleType3TransparencyGroupBounds(
                        formDictionary,
                        formTransform,
                        invocation.ClipPath,
                        pageWidth,
                        pageHeight,
                        type3GlyphBudget.VisibilityGeometryBudget,
                        out _);
                    if (boundsResult == Type3TransparencyGroupDrawingResult.Invisible) {
                        continue;
                    }
                    if (boundsResult == Type3TransparencyGroupDrawingResult.Unsupported ||
                        !allowSupportedType3TransparencyGroups ||
                        type3GroupVisitor == null ||
                        !IsSupportedType3TransparencyGroup(formDictionary)) {
                        type3GlyphBudget.RecordFailure();
                        continue;
                    }
                }
                // A draw is charged before it can be skipped, so repeats multiplied through other forms still reach the content limit.
                PdfContentSource formContent = pageContentBudget.ReadForm(formStream, contentNestingDepth);
                if (!requireSupportedType3Content && graphicsStateVisitor == null && unrenderedPatternVisitor == null &&
                    IsRepeatedFormWithoutVisiblePaint(formStream, formResources, formTransform, pageWidth, pageHeight, pageContentBudget)) continue;
                if (!requireSupportedType3Content && graphicsStateVisitor == null && unrenderedPatternVisitor == null &&
                    type3GroupVisitor != null && formOrderPrefix != null && scaleStrokeWidthWithTransform && outlineStrokes &&
                    TryPlaceSharedForm(formStream, formResources, formContent, formTransform, pageWidth, pageHeight, invocation, activeForms,
                        type3GlyphBudget, invocationTextClippingBudget, patternTextClippingBudget, contentNestingDepth, formOrderPrefix, pageContentBudget,
                        out OfficeDrawing? placedForm)) {
                    if (placedForm != null) type3GroupVisitor(placedForm, OfficeTransform.Identity, invocation.PaintOrder, formOrderPrefix, PdfPageDrawingEffect.Default);
                    continue;
                }
                // Only a transparency group is looked at as text.
                string decodedFormContent = formDictionary.Items.ContainsKey("Group") && pageContentBudget.TryGetDecoded(formStream, out byte[] decodedForm)
                    ? PdfEncoding.Latin1GetString(decodedForm)
                    : string.Empty;
                PdfFontResourceSet formFonts = CreateInheritedFormFontResources(fontResources, formResources,
                    invocation.TextState, out PdfTextStateSnapshot formTextState, pageContentBudget.CancellationToken);
                if (!requireSupportedType3Content && type3GroupVisitor != null &&
                    formOrderPrefix != null && IsSupportedOrdinaryTransparencyGroup(formDictionary, formResources, decodedFormContent, invocation,
                        pageContentBudget.InsideKnockoutGroup, out bool overBackdrop, out bool knocksOut)) {
                    OfficeDrawing group = CreateOrdinaryTransparencyGroupDrawing(formContent, formResources, formTransform,
                        pageWidth, pageHeight, invocation, activeForms, activeType3Glyphs, renderedType3PaintOrders,
                        type3GlyphBudget, paintOrderScale, textOutputBudget, pageContentBudget,
                        invocationTextClippingBudget, patternTextClippingBudget, contentNestingDepth, formOrderPrefix, formFonts, formTextState,
                        overBackdrop, knocksOut, pageContentBudget.GetFormResourceNames(formStream, formResources, formContent));
                    pageContentBudget.RecordProjectedTransparencyGroup(formOrderPrefix);
                    type3GroupVisitor(group, OfficeTransform.Identity, invocation.PaintOrder, formOrderPrefix, PdfPageDrawingEffect.Default);
                    continue;
                }
                if (projectsType3TransparencyGroup) {
                    Type3TransparencyGroupDrawingResult groupResult = TryCreateType3TransparencyGroupDrawing(
                            decodedFormContent,
                            formDictionary,
                            formResources,
                            formTransform,
                            pageWidth,
                            pageHeight,
                            invocation,
                            activeForms,
                            activeType3Glyphs,
                            renderedType3PaintOrders,
                              type3GlyphBudget,
                              paintOrderScale,
                              includeTilingPatterns,
                              retainPrimitiveData,
                              requireNestedType3Uncolored,
                            tilingPatternResourceCache,
                            textOutputBudget,
                            pageContentBudget,
                            invocationTextClippingBudget,
                            patternTextClippingBudget,
                            contentNestingDepth,
                            formOrderPrefix,
                            out OfficeDrawing? groupDrawing,
                            out OfficeTransform groupTransform);
                    if (groupResult == Type3TransparencyGroupDrawingResult.Unsupported) {
                        type3GlyphBudget.RecordFailure();
                        continue;
                    }
                    if (groupResult == Type3TransparencyGroupDrawingResult.Invisible) continue;
                    type3GroupVisitor!(groupDrawing, groupTransform, invocation.PaintOrder, formOrderPrefix, PdfPageDrawingEffect.Default);
                    continue;
                }
                CollectVisualPrimitivesAndForms(
                    formContent,
                    formResources,
                    formTransform,
                    pageWidth,
                    pageHeight,
                    primitiveVisitor,
                    activeForms,
                    activeType3Glyphs,
                    renderedType3PaintOrders,
                    type3GlyphBudget,
                    invocation.PaintOrder,
                    paintOrderScale * 0.000000001D,
                    initialClipPath: invocation.ClipPath,
                    initialFillColor: invocation.FillColor,
                    initialFillColorSpace: invocation.FillColorSpace,
                    initialFillPattern: invocation.FillPattern,
                    initialFillPatternBaseColorSpace: invocation.FillPatternBaseColorSpace,
                    initialFillOpacity: invocation.FillOpacity,
                    initialStrokeColor: invocation.StrokeColor,
                    initialStrokeColorSpace: invocation.StrokeColorSpace,
                    initialStrokePattern: invocation.StrokePattern,
                    initialStrokePatternBaseColorSpace: invocation.StrokePatternBaseColorSpace,
                    initialStrokeOpacity: GetFormStrokeOpacity(formDictionary, invocation.FillOpacity, invocation.StrokeOpacity),
                    initialStrokeWidth: invocation.StrokeWidth,
                    initialStrokeDashStyle: invocation.StrokeDashStyle,
                    initialStrokeDashPattern: invocation.StrokeDashPattern,
                    initialStrokeLineCap: invocation.StrokeLineCap,
                    initialStrokeLineJoin: invocation.StrokeLineJoin,
                    contentNestingDepth: contentNestingDepth + 1,
                    includeTilingPatterns: includeTilingPatterns,
                    retainPrimitiveData: retainPrimitiveData,
                    requireSupportedType3Content: requireSupportedType3Content,
                    allowSupportedType3Patterns: allowSupportedType3Patterns,
                    allowSupportedType3TransparencyGroups: allowSupportedType3TransparencyGroups,
                    requireNestedType3Uncolored: requireNestedType3Uncolored,
                    skipType3Text: skipType3Text,
                    unrenderedPatternVisitor: unrenderedPatternVisitor,
                    type3ImageVisitor: type3ImageVisitor,
                    type3PrimitiveVisitor: type3PrimitiveVisitor,
                    type3GroupVisitor: type3GroupVisitor,
                    graphicsStateVisitor: graphicsStateVisitor,
                    tilingPatternResourceCache: tilingPatternResourceCache,
                    textOutputBudget: textOutputBudget,
                    invocationTextClippingBudget: invocationTextClippingBudget,
                    patternTextClippingBudget: patternTextClippingBudget,
                    pageContentBudget: pageContentBudget,
                    contentOrderPrefix: formOrderPrefix,
                    initialRenderingIntent: invocation.RenderingIntent,
                    initialFillColorSelection: invocation.FillColorSelection,
                    initialStrokeColorSelection: invocation.StrokeColorSelection,
                    scaleStrokeWidthWithTransform: scaleStrokeWidthWithTransform,
                    outlineStrokes: outlineStrokes,
                    initialStrokeMiterLimit: invocation.StrokeMiterLimit,
                    invokedResourceNames: pageContentBudget.GetFormResourceNames(formStream, formResources, formContent),
                    initialTextState: formTextState, inheritedFontResources: formFonts);
            } catch (OfficeLimitExceededException exception) when (PdfReadLimit.IsCallStackExhaustion(exception) && pageContentBudget.SkipsFormsBeyondStack) {
                // A form nested deeper than this thread's stack allows is skipped; the rest of the page is kept.
                if (requireSupportedType3Content) type3GlyphBudget.RecordFailure();
                pageContentBudget.RecordRenderDegradation(PdfRenderCapabilities.FormNestingStackId, invocation.Name);
            } finally {
                activeForms.Remove(formStream);
            }
        }
    }

    private Dictionary<string, PdfPageShadingResource> GetShadingResources(
        PdfDictionary? resources,
        HashSet<string>? invokedNames = null,
        HashSet<(string Name, OfficeIccRenderingIntent Intent)>? invokedIntents = null,
        PageContentBudget? pageContentBudget = null) {
        var result = new Dictionary<string, PdfPageShadingResource>(StringComparer.Ordinal);
        if (resources == null ||
            !resources.Items.TryGetValue("Shading", out PdfObject? shadingObject)) {
            return result;
        }

        PdfDictionary? shadings = ResolveDictionary(shadingObject);
        if (shadings == null) {
            return result;
        }

        foreach (KeyValuePair<string, PdfObject> entry in shadings.Items) {
            if (invokedNames != null && !invokedNames.Contains(entry.Key)) continue;
            IEnumerable<OfficeIccRenderingIntent> renderingIntents = invokedIntents == null
                ? PdfRenderingIntentResolver.All
                : PdfRenderingIntentResolver.All.Where(intent => invokedIntents.Contains((entry.Key, intent)));
            foreach (OfficeIccRenderingIntent renderingIntent in renderingIntents) {
                if (TryReadShading(entry.Value, out PdfPageShadingResource shading, renderingIntent, pageContentBudget)) {
                    result[PdfRenderingIntentResolver.BuildResourceKey(entry.Key, renderingIntent)] = shading;
                    if (renderingIntent == OfficeIccRenderingIntent.RelativeColorimetric) result[entry.Key] = shading;
                }
            }
        }

        return result;
    }

    private Dictionary<string, PdfPageShadingPatternResource> GetShadingPatternResources(
        PdfDictionary? resources,
        HashSet<string>? invokedNames = null,
        HashSet<(string Name, OfficeIccRenderingIntent Intent)>? invokedIntents = null,
        PageContentBudget? pageContentBudget = null) {
        var result = new Dictionary<string, PdfPageShadingPatternResource>(StringComparer.Ordinal);
        if (resources == null ||
            !resources.Items.TryGetValue("Pattern", out PdfObject? patternObject)) {
            return result;
        }

        PdfDictionary? patterns = ResolveDictionary(patternObject);
        if (patterns == null) {
            return result;
        }

        foreach (KeyValuePair<string, PdfObject> entry in patterns.Items) {
            if (invokedNames != null && !invokedNames.Contains(entry.Key)) continue;
            bool added = false;
            IEnumerable<OfficeIccRenderingIntent> renderingIntents = invokedIntents == null
                ? PdfRenderingIntentResolver.All
                : PdfRenderingIntentResolver.All.Where(intent => invokedIntents.Contains((entry.Key, intent)));
            foreach (OfficeIccRenderingIntent renderingIntent in renderingIntents) {
                if (!TryReadShadingPattern(entry.Value, out PdfPageShadingPatternResource pattern, renderingIntent, pageContentBudget)) continue;
                result[PdfRenderingIntentResolver.BuildResourceKey(entry.Key, renderingIntent)] = pattern;
                if (renderingIntent == OfficeIccRenderingIntent.RelativeColorimetric) result[entry.Key] = pattern;
                added = true;
            }
            if (!added && TryReadInteger(
                ResolveDictionary(entry.Value)?.Items.TryGetValue("PatternType", out PdfObject? patternTypeObject) == true
                    ? patternTypeObject
                    : null) == 2) {
                result[entry.Key] = PdfPageShadingPatternResource.Unsupported;
            }
        }

        return result;
    }

    private bool TryReadShadingPattern(
        PdfObject? value,
        out PdfPageShadingPatternResource pattern,
        OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PageContentBudget? pageContentBudget = null) {
        pattern = default;
        PdfDictionary? dictionary = ResolveDictionary(value);
        if (dictionary == null ||
            !HasSupportedOptionalPatternType(dictionary) ||
            TryReadInteger(dictionary.Items.TryGetValue("PatternType", out PdfObject? patternTypeObject) ? patternTypeObject : null) != 2 ||
            HasUnsupportedShadingPatternGraphicsState(dictionary) ||
            !dictionary.Items.TryGetValue("Shading", out PdfObject? shadingObject) ||
            !TryReadShading(shadingObject, out PdfPageShadingResource shading, renderingIntent, pageContentBudget)) {
            return false;
        }

        bool hasExactMatrix = true;
        Matrix2D matrix;
        if (dictionary.Items.TryGetValue("Matrix", out PdfObject? matrixObject)) {
            matrix = ReadPatternMatrix(matrixObject);
            hasExactMatrix = TryReadStrictPatternMatrix(matrixObject, out _);
        } else {
            matrix = Matrix2D.Identity;
        }
        pattern = new PdfPageShadingPatternResource(shading, matrix, hasExactMatrix);
        return true;
    }

    private bool HasUnsupportedShadingPatternGraphicsState(PdfDictionary pattern) {
        if (!pattern.Items.TryGetValue("ExtGState", out PdfObject? value)) return false;
        PdfObject? resolved = ResolveEffectObject(value);
        return resolved is not PdfNull && resolved is not PdfDictionary { Items.Count: 0 };
    }

    private Matrix2D ReadPatternMatrix(PdfObject? matrixObject) {
        PdfArray? matrix = ResolveArray(matrixObject);
        if (matrix == null || matrix.Items.Count < 6) {
            return Matrix2D.Identity;
        }

        return new Matrix2D(
            ReadMatrixNumber(matrix, 0, 1D),
            ReadMatrixNumber(matrix, 1, 0D),
            ReadMatrixNumber(matrix, 2, 0D),
            ReadMatrixNumber(matrix, 3, 1D),
            ReadMatrixNumber(matrix, 4, 0D),
            ReadMatrixNumber(matrix, 5, 0D));
    }

    private bool TryReadStrictPatternMatrix(PdfObject? matrixObject, out Matrix2D matrix) {
        matrix = Matrix2D.Identity;
        if (ResolveEffectObject(matrixObject) is PdfNull) return true;
        PdfArray? values = ResolveArray(matrixObject);
        if (values == null || values.Items.Count != 6) return false;
        var components = new double[6];
        for (int index = 0; index < components.Length; index++) {
            if (ResolveObject(values.Items[index]) is not PdfNumber number || !IsFinite(number.Value)) return false;
            components[index] = number.Value;
        }
        matrix = new Matrix2D(components[0], components[1], components[2], components[3], components[4], components[5]);
        return IsUsableTilingPatternMatrix(matrix);
    }

    private bool TryReadShading(
        PdfObject? value,
        out PdfPageShadingResource shading,
        OfficeIccRenderingIntent renderingIntent = OfficeIccRenderingIntent.RelativeColorimetric,
        PageContentBudget? pageContentBudget = null) {
        shading = default;
        // Mesh shadings (types 4 to 7) are streams; their dictionary carries the shading entries.
        PdfDictionary? dictionary = ResolveDictionary(value) ?? (ResolveObject(value) as PdfStream)?.Dictionary;
        int? declaredType = dictionary == null ? null : TryReadInteger(dictionary.Items.TryGetValue("ShadingType", out var type) ? type : null);
        if (dictionary != null && declaredType == 1)
            return TryReadFunctionShading(dictionary, renderingIntent, pageContentBudget ?? new PageContentBudget(this), out shading);
        if (dictionary != null && declaredType is >= 4 and <= 7) {
            pageContentBudget ??= new PageContentBudget(this);
            return dictionary.Items.TryGetValue("ColorSpace", out PdfObject? meshColorSpaceObject) &&
                TryReadColorSpaceResource(meshColorSpaceObject, pageContentBudget.TryConsumeColorFunctionEvaluation,
                    pageContentBudget.ColorFunctionResolutionContext, out PdfPageColorSpace meshColorSpace) &&
                TryReadShadingField(dictionary, ResolveObject(value) as PdfStream, declaredType.Value, meshColorSpace, null,
                    MeshParameterDomain, false, false, renderingIntent, pageContentBudget, out shading);
        }
        if (dictionary == null ||
            !dictionary.Items.TryGetValue("Coords", out PdfObject? coordsObject)) {
            return false;
        }

        int? shadingType = TryReadInteger(dictionary.Items.TryGetValue("ShadingType", out PdfObject? shadingTypeObject) ? shadingTypeObject : null);
        IReadOnlyList<double> coords = ReadNumberArray(coordsObject);
        bool hasExactCoordinates = TryReadExactFiniteNumberArray(
            coordsObject,
            shadingType == 2 ? 4 : shadingType == 3 ? 6 : 0,
            out _);
        if ((shadingType == 2 && coords.Count < 4) ||
            (shadingType == 3 && coords.Count < 6)) {
            return false;
        }

        if (!dictionary.Items.TryGetValue("ColorSpace", out PdfObject? colorSpaceObject) ||
            !TryReadColorSpaceResource(
                colorSpaceObject,
                pageContentBudget == null ? null : pageContentBudget.TryConsumeColorFunctionEvaluation,
                pageContentBudget?.ColorFunctionResolutionContext,
                out PdfPageColorSpace colorSpace)) return false;

        bool exactColorInterpolation = colorSpace.IsNativeDeviceGray || colorSpace.IsNativeDeviceRgb;
        bool hasShadingBoundingBox = dictionary.Items.TryGetValue("BBox", out PdfObject? shadingBoxObject) &&
            ResolveObject(shadingBoxObject) is not PdfNull;

        double[] shadingDomain = { 0D, 1D };
        if (dictionary.Items.TryGetValue("Domain", out PdfObject? shadingDomainObject) &&
            ResolveObject(shadingDomainObject) is not PdfNull &&
            (!TryReadExactFiniteNumberArray(shadingDomainObject, 2, out shadingDomain) ||
             !IsFinite(shadingDomain[0]) || !IsFinite(shadingDomain[1]) ||
             shadingDomain[0] == shadingDomain[1])) return false;

        bool extendsBothEnds = false;
        bool extendsStart = false, extendsEnd = false;
        if (dictionary.Items.TryGetValue("Extend", out PdfObject? extendObject) &&
            ResolveObject(extendObject) is not PdfNull) {
            PdfArray? extend = ResolveArray(extendObject);
            if (extend == null || extend.Items.Count != 2 ||
                ResolveObject(extend.Items[0]) is not PdfBoolean extendStart ||
                ResolveObject(extend.Items[1]) is not PdfBoolean extendEnd) return false;
            extendsStart = extendStart.Value;
            extendsEnd = extendEnd.Value;
            extendsBothEnds = extendStart.Value && extendEnd.Value;
        }


        PdfObject? functionObject = dictionary.Items.TryGetValue("Function", out PdfObject? authoredFunction) ? authoredFunction : null;
        pageContentBudget ??= new PageContentBudget(this);
        if (!TryReadShadingStops(functionObject, colorSpace, shadingDomain[0], shadingDomain[1], renderingIntent, pageContentBudget, out IReadOnlyList<OfficeGradientStop> stops)) {
            // The colours have too many steps for a list of stops: calculate them for each pixel instead.
            return shadingType is 2 or 3 && TryReadShadingField(dictionary, ResolveObject(value) as PdfStream, shadingType.Value,
                colorSpace, coords, shadingDomain, extendsStart, extendsEnd, renderingIntent, pageContentBudget, out shading);
        }
        exactColorInterpolation &= HasExactType3FunctionComponentRange(functionObject, colorSpace.ComponentCount);

        // Drawing gradients pad both ends over the whole plane. Unextended ends, a BBox, a Background,
        // or radial circles that do not nest need the exact PDF colour field.
        bool hasBackground = dictionary.Items.TryGetValue("Background", out PdfObject? backgroundObject) &&
            ResolveObject(backgroundObject) is not PdfNull;
        bool nestedCircles = shadingType != 3 || coords.Count >= 6 &&
            Math.Sqrt((coords[3] - coords[0]) * (coords[3] - coords[0]) + (coords[4] - coords[1]) * (coords[4] - coords[1])) +
            Math.Min(coords[2], coords[5]) <= Math.Max(coords[2], coords[5]) + 1e-9D;
        if ((shadingType is 2 or 3) && (!extendsBothEnds || hasShadingBoundingBox || hasBackground || !nestedCircles)) {
            if (TryReadShadingField(dictionary, ResolveObject(value) as PdfStream, shadingType.Value, colorSpace, coords,
                    shadingDomain, extendsStart, extendsEnd, renderingIntent, pageContentBudget, out shading)) return true;
        }

        if (shadingType == 2) {
            bool exactAxialFamily = hasExactCoordinates;
            shading = new PdfPageShadingResource(
                coords[0],
                coords[1],
                coords[2],
                coords[3],
                stops,
                exactColorInterpolation && exactAxialFamily && !hasShadingBoundingBox && extendsBothEnds);
            return true;
        }

        if (shadingType == 3) {
            bool exactRadialFamily = hasExactCoordinates &&
                coords[2] >= 0D &&
                coords[5] >= 0D &&
                coords[0].Equals(coords[3]) &&
                coords[1].Equals(coords[4]) &&
                coords[5] > coords[2];
            shading = new PdfPageShadingResource(
                coords[0],
                coords[1],
                Math.Max(0D, coords[2]),
                coords[3],
                coords[4],
                Math.Max(0D, coords[5]),
                stops,
                exactColorInterpolation && !hasShadingBoundingBox && extendsBothEnds && exactRadialFamily);
            return true;
        }

        return false;
    }

    private bool TryReadExactFiniteNumberArray(PdfObject? value, int expectedCount, out double[] values) {
        values = Array.Empty<double>();
        if (expectedCount <= 0 || ResolveObject(value) is not PdfArray array || array.Items.Count != expectedCount) return false;
        values = new double[expectedCount];
        for (int index = 0; index < expectedCount; index++) {
            if (ResolveObject(array.Items[index]) is not PdfNumber number || !IsFinite(number.Value)) {
                values = Array.Empty<double>();
                return false;
            }
            values[index] = number.Value;
        }
        return true;
    }

    private bool HasExactType3FunctionComponentRange(PdfObject? functionObject, int componentCount) {
        PdfObject? resolved = ResolveObject(functionObject);
        if (resolved is PdfArray functionArray) {
            if (functionArray.Items.Count != 1) return false;
            resolved = ResolveObject(functionArray.Items[0]);
        }
        if (resolved is not PdfDictionary function) return false;

        int? functionType = TryReadInteger(function.Items.TryGetValue("FunctionType", out PdfObject? typeObject) ? typeObject : null);
        if (functionType == 2) {
            return TryReadExactType2FunctionComponents(function, componentCount, reversed: false, out _, out _);
        }

        if (functionType != 3 ||
            !function.Items.TryGetValue("Functions", out PdfObject? functionsObject) ||
            ResolveArray(functionsObject) is not PdfArray functions ||
            functions.Items.Count < 2 ||
            functions.Items.Count > 32) return false;
        if (!function.Items.TryGetValue("Domain", out PdfObject? stitchedDomainObject) ||
            !TryReadExactFiniteNumberArray(stitchedDomainObject, 2, out double[] stitchedDomain) ||
            !IsCanonicalUnitIntervals(stitchedDomain, 1) ||
            !function.Items.TryGetValue("Bounds", out PdfObject? boundsObject) ||
            !TryReadExactFiniteNumberArray(boundsObject, functions.Items.Count - 1, out double[] bounds) ||
            !function.Items.TryGetValue("Encode", out PdfObject? encodeObject) ||
            !TryReadExactFiniteNumberArray(encodeObject, functions.Items.Count * 2, out double[] encode) ||
            !HasCanonicalFunctionEncode(encode, functions.Items.Count) ||
            function.Items.TryGetValue("Range", out PdfObject? stitchedRangeObject) &&
            ResolveObject(stitchedRangeObject) is not PdfNull &&
            (!TryReadExactFiniteNumberArray(stitchedRangeObject, componentCount * 2, out double[] stitchedRange) ||
             !IsCanonicalUnitIntervals(stitchedRange, componentCount))) return false;
        if (bounds.Any(value => value <= stitchedDomain[0] || value >= stitchedDomain[1])) return false;
        for (int index = 1; index < bounds.Length; index++) if (bounds[index] <= bounds[index - 1]) return false;
        double[]? previousEnd = null;
        for (int index = 0; index < functions.Items.Count; index++) {
            PdfDictionary? child = ResolveFunctionDictionary(functions.Items[index]);
            if (child == null ||
                !TryReadExactType2FunctionComponents(
                    child,
                    componentCount,
                    IsFunctionReversed(encode, index),
                    out double[] start,
                    out double[] end) ||
                previousEnd != null && !previousEnd.SequenceEqual(start)) return false;
            previousEnd = end;
        }
        return true;
    }

    private bool TryReadExactType2FunctionComponents(
        PdfDictionary function,
        int componentCount,
        bool reversed,
        out double[] start,
        out double[] end) {
        start = Array.Empty<double>();
        end = Array.Empty<double>();
        if (TryReadInteger(function.Items.TryGetValue("FunctionType", out PdfObject? typeObject) ? typeObject : null) != 2 ||
            !function.Items.TryGetValue("Domain", out PdfObject? domainObject) ||
            !TryReadExactFiniteNumberArray(domainObject, 2, out double[] domain) ||
            !IsCanonicalUnitIntervals(domain, 1) ||
            !function.Items.TryGetValue("N", out PdfObject? exponentObject) ||
            ResolveObject(exponentObject) is not PdfNumber { Value: 1D } ||
            function.Items.TryGetValue("Range", out PdfObject? rangeObject) &&
            ResolveObject(rangeObject) is not PdfNull &&
            (!TryReadExactFiniteNumberArray(rangeObject, componentCount * 2, out double[] range) ||
             !IsCanonicalUnitIntervals(range, componentCount))) return false;

        double[] c0;
        if (function.Items.TryGetValue("C0", out PdfObject? c0Object) && ResolveObject(c0Object) is not PdfNull) {
            if (!TryReadExactFiniteNumberArray(c0Object, componentCount, out c0)) return false;
        } else {
            c0 = new[] { 0D };
        }
        double[] c1;
        if (function.Items.TryGetValue("C1", out PdfObject? c1Object) && ResolveObject(c1Object) is not PdfNull) {
            if (!TryReadExactFiniteNumberArray(c1Object, componentCount, out c1)) return false;
        } else {
            c1 = new[] { 1D };
        }
        if (c0.Length != componentCount || c1.Length != componentCount ||
            !c0.All(IsByteRepresentableComponent) || !c1.All(IsByteRepresentableComponent)) return false;
        start = reversed ? c1 : c0;
        end = reversed ? c0 : c1;
        return true;
    }

    private static bool IsUnitComponent(double value) => IsFinite(value) && value >= 0D && value <= 1D;

    private static bool IsByteRepresentableComponent(double value) =>
        IsUnitComponent(value) && (value * 255D) == Math.Round(value * 255D);

    private bool TryReadShadingStops(
        PdfObject? functionObject,
        PdfPageColorSpace colorSpace,
        double domainStart,
        double domainEnd,
        OfficeIccRenderingIntent renderingIntent,
        PageContentBudget pageContentBudget,
        out IReadOnlyList<OfficeGradientStop> stops) {
        stops = Array.Empty<OfficeGradientStop>();
        if (colorSpace.HasUncertifiableShadingTransform ||
            EffectiveOutputIntentColorTransform?.HasUncertifiableShadingComposition(colorSpace) == true) return false;
        if (!PdfColorSpaceFunctionResolver.TryCreateShadingFunction(
                functionObject,
                colorSpace.ComponentCount,
                _objects,
                _limits.MaxDecodedStreamBytes,
                pageContentBudget.ColorFunctionResolutionContext,
                out PdfColorFunction function)) return false;

        var inputs = new SortedSet<double> { domainStart, domainEnd };
        var discontinuities = new HashSet<double>(function.Discontinuities);
        foreach (double functionBoundary in function.Domain) {
            if (TryGetShadingOffset(functionBoundary, domainStart, domainEnd, out double offset) && offset > 0D && offset < 1D) inputs.Add(functionBoundary);
        }
        foreach (double breakpoint in function.Breakpoints) {
            if (TryGetShadingOffset(breakpoint, domainStart, domainEnd, out double offset) && offset > 0D && offset < 1D) inputs.Add(breakpoint);
        }

        var result = new List<OfficeGradientStop>(inputs.Count * 2);
        foreach ((double input, double offset) in inputs
                     .Select(input => (Input: input, Offset: PdfColorFunction.Interpolate(input, domainStart, domainEnd, 0D, 1D)))
                     .Where(static item => IsFinite(item.Offset))
                     .OrderBy(static item => item.Offset)) {
            double boundedOffset = Clamp01(offset);
            if (discontinuities.Contains(input)) {
                if (boundedOffset == 0D) {
                    if (!TryEvaluateStitchingLeftBoundaryColor(functionObject, input, colorSpace, renderingIntent, pageContentBudget, out OfficeColor endpointColor) &&
                        !TryEvaluateShadingColor(function, input, colorSpace, renderingIntent, pageContentBudget, out endpointColor)) return false;
                    AddShadingStop(result, boundedOffset, endpointColor);
                } else {
                    double previousInput = NextRepresentableToward(input, domainStart);
                    if (!TryEvaluateShadingColor(function, previousInput, colorSpace, renderingIntent, pageContentBudget, out OfficeColor previousColor)) return false;
                    AddShadingStop(result, boundedOffset, previousColor);
                }
                double followingInput = boundedOffset < 1D ? NextRepresentableToward(input, domainEnd) : input;
                if (!TryEvaluateShadingColor(function, followingInput, colorSpace, renderingIntent, pageContentBudget, out OfficeColor followingColor)) return false;
                AddShadingStop(result, boundedOffset, followingColor);
                continue;
            }
            if (!TryEvaluateShadingColor(function, input, colorSpace, renderingIntent, pageContentBudget, out OfficeColor color)) return false;
            AddShadingStop(result, boundedOffset, color);
        }

        if (result.Count < 2) return false;
        if ((colorSpace.RequiresColorManagedGradientSampling || function.RequiresAdaptiveShadingSampling) &&
            !TryRefineShadingStops(function, colorSpace, domainStart, domainEnd, renderingIntent, pageContentBudget, result, out result)) return false;
        stops = result.AsReadOnly();
        return true;
    }

    private bool TryEvaluateStitchingLeftBoundaryColor(
        PdfObject? functionObject,
        double input,
        PdfPageColorSpace colorSpace,
        OfficeIccRenderingIntent renderingIntent,
        PageContentBudget pageContentBudget,
        out OfficeColor color) {
        color = OfficeColor.Black;
        PdfDictionary? stitching = ResolveFunctionDictionary(functionObject);
        if (stitching == null ||
            TryReadInteger(stitching.Items.TryGetValue("FunctionType", out PdfObject? typeObject) ? typeObject : null) != 3 ||
            !stitching.Items.TryGetValue("Functions", out PdfObject? functionsObject) ||
            ResolveArray(functionsObject) is not PdfArray functions ||
            !stitching.Items.TryGetValue("Bounds", out PdfObject? boundsObject) ||
            !TryReadExactFiniteNumberArray(boundsObject, functions.Items.Count - 1, out double[] bounds) ||
            !stitching.Items.TryGetValue("Encode", out PdfObject? encodeObject) ||
            !TryReadExactFiniteNumberArray(encodeObject, functions.Items.Count * 2, out double[] encode)) return false;
        int boundaryIndex = Array.IndexOf(bounds, input);
        if (boundaryIndex < 0 || boundaryIndex >= functions.Items.Count) return false;
        if (!PdfColorSpaceFunctionResolver.TryCreateShadingFunction(
                functions.Items[boundaryIndex],
                colorSpace.ComponentCount,
                _objects,
                _limits.MaxDecodedStreamBytes,
                pageContentBudget.ColorFunctionResolutionContext,
                out PdfColorFunction child)) return false;
        return TryEvaluateShadingColor(
            child,
            encode[(boundaryIndex * 2) + 1],
            colorSpace,
            renderingIntent,
            pageContentBudget,
            out color);
    }

    private bool TryRefineShadingStops(
        PdfColorFunction function,
        PdfPageColorSpace colorSpace,
        double domainStart,
        double domainEnd,
        OfficeIccRenderingIntent renderingIntent,
        PageContentBudget pageContentBudget,
        List<OfficeGradientStop> source,
        out List<OfficeGradientStop> refined) {
        const int MaxDepth = 12;
        const int MaximumChannelError = 1;
        const int MaximumStops = 16384;
        var target = new List<OfficeGradientStop>(Math.Min(MaximumStops, source.Count * 2));
        refined = target;
        if (source.Count == 0) return false;
        target.Add(source[0]);

        bool IsWithinError(OfficeColor actual, OfficeColor start, OfficeColor end, double fraction) {
            int expectedRed = (int)Math.Round(start.R + (end.R - start.R) * fraction);
            int expectedGreen = (int)Math.Round(start.G + (end.G - start.G) * fraction);
            int expectedBlue = (int)Math.Round(start.B + (end.B - start.B) * fraction);
            return Math.Abs(actual.R - expectedRed) <= MaximumChannelError &&
                Math.Abs(actual.G - expectedGreen) <= MaximumChannelError &&
                Math.Abs(actual.B - expectedBlue) <= MaximumChannelError;
        }

        bool TryEvaluateOffset(double offset, out OfficeColor color) {
            double input = PdfColorFunction.Interpolate(offset, 0D, 1D, domainStart, domainEnd);
            return TryEvaluateShadingColor(function, input, colorSpace, renderingIntent, pageContentBudget, out color);
        }

        bool AppendAdaptive(double startOffset, OfficeColor startColor, double endOffset, OfficeColor endColor, int depth) {
            if (target.Count >= MaximumStops || endOffset <= startOffset) {
                if (endOffset == startOffset && target.Count < MaximumStops) {
                    target.Add(new OfficeGradientStop(endOffset, endColor));
                    return true;
                }
                return false;
            }
            double quarterOffset = startOffset + (endOffset - startOffset) * 0.25D;
            double midpointOffset = startOffset + (endOffset - startOffset) * 0.5D;
            double threeQuarterOffset = startOffset + (endOffset - startOffset) * 0.75D;
            if (!TryEvaluateOffset(quarterOffset, out OfficeColor quarterColor) ||
                !TryEvaluateOffset(midpointOffset, out OfficeColor midpointColor) ||
                !TryEvaluateOffset(threeQuarterOffset, out OfficeColor threeQuarterColor)) return false;
            if (IsWithinError(quarterColor, startColor, endColor, 0.25D) &&
                IsWithinError(midpointColor, startColor, endColor, 0.5D) &&
                IsWithinError(threeQuarterColor, startColor, endColor, 0.75D)) {
                target.Add(new OfficeGradientStop(endOffset, endColor));
                return true;
            }
            if (depth >= MaxDepth) return false;
            return AppendAdaptive(startOffset, startColor, midpointOffset, midpointColor, depth + 1) &&
                AppendAdaptive(midpointOffset, midpointColor, endOffset, endColor, depth + 1);
        }

        for (int index = 1; index < source.Count; index++) {
            OfficeGradientStop previous = source[index - 1];
            OfficeGradientStop current = source[index];
            if (!AppendAdaptive(previous.Offset, previous.Color, current.Offset, current.Color, 0)) return false;
        }
        return true;
    }

    private bool TryEvaluateShadingColor(PdfColorFunction function, double input, PdfPageColorSpace colorSpace, OfficeIccRenderingIntent renderingIntent, PageContentBudget pageContentBudget, out OfficeColor color) {
        color = OfficeColor.Black;
        if (!pageContentBudget.TryConsumeColorFunctionEvaluation(function.EvaluationCost)) return false;
        double[]? components = function.Evaluate(new[] { input });
        if (components == null) return false;
        if (EffectiveOutputIntentColorTransform != null &&
            EffectiveOutputIntentColorTransform.TryApplyDirect(colorSpace, components, renderingIntent, out color)) return true;
        if (!colorSpace.TryConvertColor(components, renderingIntent, out color)) return false;
        if (EffectiveOutputIntentColorTransform != null) color = EffectiveOutputIntentColorTransform.Apply(color, renderingIntent);
        return true;
    }

    private static bool TryGetShadingOffset(double input, double domainStart, double domainEnd, out double offset) {
        offset = PdfColorFunction.Interpolate(input, domainStart, domainEnd, 0D, 1D);
        return IsFinite(offset);
    }

    private static double NextRepresentableToward(double value, double toward) {
        if (value == toward) return value;
        if (value == 0D) return toward > 0D ? double.Epsilon : -double.Epsilon;
        long bits = BitConverter.DoubleToInt64Bits(value);
        bits += (toward > value) == (value > 0D) ? 1L : -1L;
        return BitConverter.Int64BitsToDouble(bits);
    }

    private static void AddShadingStop(List<OfficeGradientStop> stops, double offset, OfficeColor color) {
        if (stops.Count > 0 && stops[stops.Count - 1].Offset == offset && stops[stops.Count - 1].Color == color) return;
        stops.Add(new OfficeGradientStop(offset, color));
    }

    private static bool HasValidFunctionIntervals(double[] values, int count) {
        if (values.Length != count * 2) return false;
        for (int index = 0; index < count; index++) {
            double minimum = values[index * 2];
            double maximum = values[index * 2 + 1];
            if (!IsFinite(minimum) || !IsFinite(maximum) || maximum <= minimum) return false;
        }
        return true;
    }

    private static bool IsCanonicalUnitIntervals(double[] values, int count) {
        if (!HasValidFunctionIntervals(values, count)) return false;
        for (int index = 0; index < count; index++) {
            if (values[index * 2] != 0D || values[(index * 2) + 1] != 1D) return false;
        }
        return true;
    }

    private static bool HasCanonicalFunctionEncode(double[] values, int count) {
        if (!HasFiniteFunctionPairs(values, count)) return false;
        for (int index = 0; index < count; index++) {
            double first = values[index * 2];
            double second = values[(index * 2) + 1];
            bool forward = first == 0D && second == 1D;
            bool reverse = first == 1D && second == 0D;
            if (!forward && !reverse) return false;
        }
        return true;
    }

    private static bool HasFiniteFunctionPairs(double[] values, int count) {
        if (values.Length != count * 2) return false;
        for (int index = 0; index < values.Length; index++) if (!IsFinite(values[index])) return false;
        return true;
    }

    private static bool IsFunctionReversed(double[] encode, int functionIndex) {
        int offset = functionIndex * 2;
        return encode.Length > offset + 1 && encode[offset] > encode[offset + 1];
    }

    private PdfDictionary? ResolveFunctionDictionary(PdfObject? functionObject) {
        PdfObject? resolved = ResolveObject(functionObject);
        if (resolved is PdfArray array && array.Items.Count > 0) {
            resolved = ResolveObject(array.Items[0]);
        }

        return resolved is PdfDictionary dictionary ? dictionary : null;
    }

    private static byte ToColorByte(double value) =>
        (byte)Math.Round(Clamp01(value) * 255D);

    private static double Clamp01(double value) =>
        value < 0D ? 0D : value > 1D ? 1D : value;

    /// <summary>
    /// Whether text can add paths or decide what the page paints: forms and Type 3 glyphs hold content of their own,
    /// patterns and shadings can fill text, and a graphics state can select any font.
    /// </summary>
    private bool NeedsFontsBesideText(PdfDictionary? resources, PdfPageInvokedResourceNames invokedResources) {
        if (resources == null) return false;
        if (invokedResources.HasObjectPaint && HasFormXObjects(resources) || resources.Items.ContainsKey("Pattern") || resources.Items.ContainsKey("Shading")) return true;
        if (ResolveDictionary(resources.Items.TryGetValue("ExtGState", out PdfObject? states) ? states : null) is PdfDictionary graphicsStates &&
            graphicsStates.Items.Values.Any(state => ResolveDictionary(state)?.Items.ContainsKey("Font") == true)) return true;
        return ResolveDictionary(resources.Items.TryGetValue("Font", out PdfObject? fonts) ? fonts : null) is PdfDictionary declared &&
            declared.Items.Values.Any(font => ResolveObject(ResolveDictionary(font)?.Items.TryGetValue("Subtype", out PdfObject? subtype) == true ? subtype : null)
                is PdfName { Name: "Type3" });
    }

    private Dictionary<string, PdfPageGraphicsStateResource> GetGraphicsStateResources(
        PdfDictionary? resources, PageContentBudget? pageContentBudget,
        Dictionary<string, Func<byte[], int, string>>? decoders = null,
        Dictionary<string, Func<byte[], double>>? widthProviders = null,
        Dictionary<string, PdfFontResource>? fonts = null) {
        var result = new Dictionary<string, PdfPageGraphicsStateResource>(StringComparer.Ordinal);
        if (resources == null ||
            !resources.Items.TryGetValue("ExtGState", out PdfObject? extGStateObject)) {
            return result;
        }

        PdfDictionary? extGStates = ResolveDictionary(extGStateObject);
        if (extGStates == null) {
            return result;
        }

        // Each Type 3 glyph asks for the states of its page, whose fonts matter only to a state that selects one.
        Dictionary<PdfDictionary, string>? declaredFontNames = null;
        int nextFontAliasSuffix = 0;

        foreach (KeyValuePair<string, PdfObject> entry in extGStates.Items) {
            PdfDictionary? state = ResolveDictionary(entry.Value);
            if (state == null) {
                continue;
            }

            double? fillOpacity = ReadOpacity(state, "ca");
            double? strokeOpacity = ReadOpacity(state, "CA");
            double? strokeWidth = ReadStrokeWidth(state);
            OfficeStrokeDashStyle? strokeDashStyle = ReadStrokeDashStyle(state);
            PdfStrokeDashPattern? strokeDashPattern = ReadStrokeDashPattern(state);
            OfficeStrokeLineCap? strokeLineCap = ReadStrokeLineCap(state);
            OfficeStrokeLineJoin? strokeLineJoin = ReadStrokeLineJoin(state);
            string? fontResource = null;
            double? fontSize = null;
            bool hasInvalidFont = state.Items.ContainsKey("Font") &&
                !TryReadExtGStateFont(state, declaredFontNames ??= GetDeclaredFontNames(resources), decoders, widthProviders, fonts,
                    ref nextFontAliasSuffix, out fontResource, out fontSize);
            OfficeBlendMode? blendMode = ReadBlendMode(state);
            bool hasInvalidRenderingIntent = !TryReadSupportedExtGStateRenderingIntent(
                state,
                out OfficeIccRenderingIntent? renderingIntent);
            bool hasUnsupportedBlendMode = state.Items.TryGetValue("BM", out PdfObject? blendModeObject) &&
                ResolveEffectObject(blendModeObject) is not PdfNull &&
                !blendMode.HasValue;
            bool hasUnsupportedType = state.Items.TryGetValue("Type", out PdfObject? typeObject) &&
                ResolveEffectObject(typeObject) is not PdfNull and not PdfName { Name: "ExtGState" };
            bool hasUnsupportedEntries = state.Items.Keys.Any(static key => key is not (
                "Type" or "ca" or "CA" or "LW" or "D" or "LC" or "LJ" or "ML" or "BM" or "SMask" or "RI" or "Font")) ||
                hasUnsupportedType ||
                hasInvalidRenderingIntent ||
                hasInvalidFont ||
                HasInvalidStrictNumber(state, "ca", static value => value >= 0D && value <= 1D) ||
                HasInvalidStrictNumber(state, "CA", static value => value >= 0D && value <= 1D) ||
                HasInvalidStrictNumber(state, "LW", static value => value >= 0D) ||
                HasInvalidStrictInteger(state, "LC", 0, 2) ||
                HasInvalidStrictInteger(state, "LJ", 0, 2) ||
                HasInvalidStrictNumber(state, "ML", static value => value >= 1D) ||
                !HasExactlyRepresentableStrokeDash(state);
            bool? softMaskEnabled = ReadSoftMaskEnabled(state);
            PdfPageSoftMaskResource? softMask = softMaskEnabled == true ? ReadSoftMask(state, resources, pageContentBudget) : null;
            bool unsupportedSoftMask = softMaskEnabled == true && softMask == null;
            bool unsupportedTextRestampEffect = hasInvalidRenderingIntent || hasInvalidFont || HasUnsupportedTextRestampEffect(state);
            PdfPageImagePaintEffectOverrides imagePaintEffectOverrides = ReadImagePaintEffectOverrides(state);
            result[entry.Key] = new PdfPageGraphicsStateResource(
                fillOpacity,
                strokeOpacity,
                strokeWidth,
                strokeDashStyle,
                strokeLineCap,
                strokeLineJoin,
                renderingIntent: renderingIntent,
                blendMode: blendMode,
                softMaskEnabled: softMaskEnabled,
                softMask: softMask,
                hasUnsupportedSoftMask: unsupportedSoftMask,
                hasUnsupportedBlendMode: hasUnsupportedBlendMode,
                hasUnsupportedEntries: hasUnsupportedEntries,
                hasUnsupportedTextRestampEffect: unsupportedTextRestampEffect,
                strokeDashPattern: strokeDashPattern,
                fontResource: fontResource,
                fontSize: fontSize,
                imagePaintEffectOverrides: imagePaintEffectOverrides,
                strokeMiterLimit: ReadStrokeMiterLimit(state));
        }

        return result;
    }

    private bool HasInvalidStrictNumber(PdfDictionary dictionary, string key, Func<double, bool> isValid) {
        if (!dictionary.Items.TryGetValue(key, out PdfObject? value)) return false;
        PdfObject? resolved = ResolveEffectObject(value);
        if (resolved is PdfNull) return false;
        return resolved is not PdfNumber number || !IsFinite(number.Value) || !isValid(number.Value);
    }

    private bool HasInvalidStrictInteger(PdfDictionary dictionary, string key, int minimum, int maximum) {
        if (!dictionary.Items.TryGetValue(key, out PdfObject? value)) return false;
        PdfObject? resolved = ResolveEffectObject(value);
        if (resolved is PdfNull) return false;
        if (resolved is not PdfNumber number ||
            !IsFinite(number.Value) ||
            number.Value != Math.Truncate(number.Value)) return true;
        return number.Value < minimum || number.Value > maximum;
    }

    private bool HasExactlyRepresentableStrokeDash(PdfDictionary dictionary) {
        if (!dictionary.Items.TryGetValue("D", out PdfObject? value)) return true;
        PdfObject? resolved = ResolveEffectObject(value);
        if (resolved is PdfNull) return true;
        if (resolved is not PdfArray dash || dash.Items.Count != 2 ||
            ResolveEffectObject(dash.Items[0]) is not PdfArray dashArray ||
            ResolveEffectObject(dash.Items[1]) is not PdfNumber phase ||
            !IsFinite(phase.Value) || phase.Value != 0D) return false;

        IReadOnlyList<double> values = ReadNumberArray(dashArray);
        if (values.Count != dashArray.Items.Count || values.Any(static item => !IsFinite(item) || item < 0D)) return false;
        return values.Count == 0;
    }

    private Dictionary<PdfDictionary, string> GetDeclaredFontNames(PdfDictionary? resources) {
        var names = new Dictionary<PdfDictionary, string>();
        PdfDictionary? declaredFonts = ResolveDictionary(resources?.Items.TryGetValue("Font", out PdfObject? fontObjects) == true
            ? fontObjects : null);
        if (declaredFonts == null) return names;
        foreach (KeyValuePair<string, PdfObject> entry in declaredFonts.Items) {
            if (ResolveEffectObject(entry.Value) is PdfDictionary font && !names.ContainsKey(font)) names.Add(font, entry.Key);
        }
        return names;
    }

    private bool TryReadExtGStateFont(
        PdfDictionary state,
        Dictionary<PdfDictionary, string> declaredFontNames,
        Dictionary<string, Func<byte[], int, string>>? decoders,
        Dictionary<string, Func<byte[], double>>? widthProviders,
        Dictionary<string, PdfFontResource>? fonts,
        out string? fontResource,
        out double? fontSize) {
        int nextFontAliasSuffix = 0;
        return TryReadExtGStateFont(state, declaredFontNames, decoders, widthProviders, fonts,
            ref nextFontAliasSuffix, out fontResource, out fontSize);
    }

    private bool TryReadExtGStateFont(
        PdfDictionary state,
        Dictionary<PdfDictionary, string> declaredFontNames,
        Dictionary<string, Func<byte[], int, string>>? decoders,
        Dictionary<string, Func<byte[], double>>? widthProviders,
        Dictionary<string, PdfFontResource>? fonts,
        ref int nextFontAliasSuffix,
        out string? fontResource,
        out double? fontSize) {
        fontResource = null;
        fontSize = null;
        if (!state.Items.TryGetValue("Font", out PdfObject? value)) return true;
        PdfObject? resolved = ResolveEffectObject(value);
        if (resolved is PdfNull) return true;
        if (resolved is not PdfArray font || font.Items.Count != 2 ||
            ResolveEffectObject(font.Items[1]) is not PdfNumber size ||
            !IsFinite(size.Value) || size.Value < 0D) return false;
        PdfObject? resolvedFont = ResolveEffectObject(font.Items[0]);
        if (resolvedFont is PdfName name) {
            fontResource = name.Name;
        } else if (resolvedFont is PdfDictionary fontDictionary) {
            declaredFontNames.TryGetValue(fontDictionary, out fontResource);
            if (fontResource == null) {
                if (decoders == null || widthProviders == null || fonts == null) return false;
                const string aliasPrefix = "__OfficeIMOExtGStateFont";
                string alias;
                do {
                    alias = aliasPrefix + nextFontAliasSuffix.ToString(System.Globalization.CultureInfo.InvariantCulture);
                    nextFontAliasSuffix++;
                } while (fonts.ContainsKey(alias) || decoders.ContainsKey(alias) || widthProviders.ContainsKey(alias));
                var fontEntries = new PdfDictionary();
                fontEntries.Items[alias] = font.Items[0];
                var syntheticResources = new PdfDictionary();
                syntheticResources.Items["Font"] = fontEntries;
                PdfFontResourceSet set = _fontResourceCache.GetOrCreate(syntheticResources, _objects);
                if (!set.Fonts.TryGetValue(alias, out PdfFontResource? parsedFont)) return false;
                fonts[alias] = parsedFont;
                if (set.Decoders.TryGetValue(alias, out Func<byte[], int, string>? decoder)) decoders[alias] = decoder;
                if (set.WidthProviders.TryGetValue(alias, out Func<byte[], double>? width)) widthProviders[alias] = width;
                declaredFontNames[fontDictionary] = alias;
                fontResource = alias;
            }
        } else {
            return false;
        }
        fontSize = size.Value;
        return true;
    }

    private static bool HasUnsupportedTextRestampEffect(PdfDictionary state) {
        string[] keys = { "op", "OPM", "BG", "BG2", "UCR", "UCR2", "TR", "TR2", "HT", "FL", "SM", "SA", "AIS", "TK" };
        for (int index = 0; index < keys.Length; index++) if (state.Items.ContainsKey(keys[index])) return true;
        return false;
    }

    private PdfPageImagePaintEffectOverrides ReadImagePaintEffectOverrides(PdfDictionary state) {
        return new PdfPageImagePaintEffectOverrides(
            ReadUnsupportedNamedResetEffect(state, "BG2", "BG", allowIdentity: false),
            ReadUnsupportedNamedResetEffect(state, "UCR2", "UCR", allowIdentity: false),
            ReadUnsupportedNamedResetEffect(state, "TR2", "TR", allowIdentity: true),
            ReadUnsupportedNamedResetEffect(state, "HT", legacyKey: null, allowIdentity: false),
            state.Items.ContainsKey("op")
                ? ReadUnsupportedBooleanEffect(state, "op")
                : ReadUnsupportedBooleanEffect(state, "OP"),
            ReadUnsupportedZeroNumberEffect(state, "OPM"),
            ReadUnsupportedBooleanEffect(state, "AIS"));
    }

    private bool? ReadUnsupportedNamedResetEffect(
        PdfDictionary state,
        string key,
        string? legacyKey,
        bool allowIdentity) {
        PdfObject? resolved = null;
        if (state.Items.TryGetValue(key, out PdfObject? value)) {
            resolved = ResolveEffectObject(value);
        }
        if ((resolved is null or PdfNull) && legacyKey != null &&
            state.Items.TryGetValue(legacyKey, out value)) {
            resolved = ResolveEffectObject(value);
        }
        if (resolved is null or PdfNull) return null;
        if (resolved is PdfName { Name: "Default" }) return false;
        if (allowIdentity && resolved is PdfName { Name: "Identity" }) return false;
        return true;
    }

    private bool? ReadUnsupportedBooleanEffect(PdfDictionary state, string key) {
        if (!state.Items.TryGetValue(key, out PdfObject? value)) return null;
        PdfObject? resolved = ResolveEffectObject(value);
        return resolved switch {
            PdfBoolean boolean => boolean.Value,
            PdfNull => null,
            _ => true
        };
    }

    private bool? ReadUnsupportedZeroNumberEffect(PdfDictionary state, string key) {
        if (!state.Items.TryGetValue(key, out PdfObject? value)) return null;
        PdfObject? resolved = ResolveEffectObject(value);
        return resolved switch {
            PdfNumber number => number.Value != 0D,
            PdfNull => null,
            _ => true
        };
    }

    private bool TryReadSupportedExtGStateRenderingIntent(
        PdfDictionary state,
        out OfficeIccRenderingIntent? renderingIntent) {
        renderingIntent = null;
        if (!state.Items.TryGetValue("RI", out PdfObject? value)) return true;
        PdfObject? resolved = ResolveEffectObject(value);
        if (resolved is PdfNull) return true;
        if (resolved is not PdfName name) return false;
        renderingIntent = PdfRenderingIntentResolver.FromName(name.Name);
        return true;
    }

    private Dictionary<string, PdfPageColorSpace> GetColorSpaceResources(
        PdfDictionary? resources,
        HashSet<string>? invokedNames = null,
        PageContentBudget? pageContentBudget = null) {
        var result = new Dictionary<string, PdfPageColorSpace>(StringComparer.Ordinal);
        if (resources == null ||
            !resources.Items.TryGetValue("ColorSpace", out PdfObject? colorSpacesObject)) {
            return result;
        }

        PdfDictionary? colorSpaces = ResolveDictionary(colorSpacesObject);
        if (colorSpaces == null) {
            return result;
        }
        if (colorSpaces.Items.Count > _limits.MaxColorSpaceResourcesPerPage) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxColorSpaceResourcesPerPage", _limits.MaxColorSpaceResourcesPerPage, message: $"The page declares more than {_limits.MaxColorSpaceResourcesPerPage} color-space resources.");
        }

        foreach (KeyValuePair<string, PdfObject> entry in colorSpaces.Items) {
            if (invokedNames != null && !invokedNames.Contains(entry.Key)) continue;
            if (TryReadColorSpaceResource(
                    entry.Value,
                    pageContentBudget == null ? null : pageContentBudget.TryConsumeColorFunctionEvaluation,
                    pageContentBudget?.ColorFunctionResolutionContext,
                    out PdfPageColorSpace colorSpace)) {
                result[entry.Key] = colorSpace;
            }
        }

        return result;
    }

    private Dictionary<string, PdfPageColorSpace> GetPatternBaseColorSpaceResources(
        PdfDictionary? resources,
        HashSet<string>? invokedNames = null,
        PageContentBudget? pageContentBudget = null) {
        var result = new Dictionary<string, PdfPageColorSpace>(StringComparer.Ordinal);
        if (resources == null ||
            !resources.Items.TryGetValue("ColorSpace", out PdfObject? colorSpacesObject) ||
            ResolveDictionary(colorSpacesObject) is not PdfDictionary colorSpaces) {
            return result;
        }
        if (colorSpaces.Items.Count > _limits.MaxColorSpaceResourcesPerPage) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxColorSpaceResourcesPerPage", _limits.MaxColorSpaceResourcesPerPage, message: $"The page declares more than {_limits.MaxColorSpaceResourcesPerPage} color-space resources.");
        }

        foreach (KeyValuePair<string, PdfObject> entry in colorSpaces.Items) {
            if (invokedNames != null && !invokedNames.Contains(entry.Key) ||
                ResolveObject(entry.Value) is not PdfArray array ||
                array.Items.Count < 2 ||
                ResolveObject(array.Items[0]) is not PdfName { Name: "Pattern" } ||
                !TryReadColorSpaceResource(
                    array.Items[1],
                    pageContentBudget == null ? null : pageContentBudget.TryConsumeColorFunctionEvaluation,
                    pageContentBudget?.ColorFunctionResolutionContext,
                    out PdfPageColorSpace baseColorSpace) ||
                baseColorSpace == PdfPageColorSpaceKind.Pattern) {
                continue;
            }
            result[entry.Key] = baseColorSpace;
        }
        return result;
    }

    /// <summary>The fonts a form, appearance or pattern declares itself, through the document's font cache.</summary>
    private PdfFontResourceSet GetOwnFontResources(PdfDictionary content, CancellationToken cancellationToken) =>
        _fontResourceCache.GetOrCreate(
            ResolveDictionary(content.Items.TryGetValue("Resources", out PdfObject? resources) ? resources : null), _objects,
            cancellationToken: cancellationToken);

    private PdfPageInvokedResourceNames GetInvokedResourceNames(
        PdfContentSource content,
        PdfDictionary? resources,
        Action? operationCheck = null,
        bool stopWhenColorSpacesKnown = false,
        Matrix2D? pageTransform = null,
        PdfPageClipPath? initialClipPath = null,
        PdfPageXObjectPaintState? inheritedPaint = null,
        PdfPageColorSpace initialFillSpace = default,
        PdfPageColorSpace initialStrokeSpace = default,
        Dictionary<string, string>? inheritedDefaults = null) {
        var names = new PdfPageInvokedResourceNames();
        Dictionary<string, PdfPageColorSpace> placeholders = GetColorSpaceResourcePlaceholders(resources);
        // Device defaults can also become visible through a device color operator. Once every
        // declared name the content mentions has been seen visibly the color-space answer cannot change, so a
        // caller that needs only that answer stops the pass there.
        HashSet<string>? referencedColorSpaces = stopWhenColorSpacesKnown
            ? GetReferencedResourceNames(content, placeholders)
            : null;
        int unseenColorSpaces = referencedColorSpaces?.Count ?? placeholders.Count;
        Func<bool>? stopRequested = referencedColorSpaces != null
            ? () => unseenColorSpaces == 0
            : null;
        (double Width, double Height) pageSize = GetVisualPageSize();
        PdfDictionary? colorSpaces = ResolveDictionary(resources?.Items.TryGetValue("ColorSpace", out var spaces) == true ? spaces : null);
        PdfPageOptionalContentVisibility? visibility = GetOptionalContentVisibility(resources);
        VisualGeometryBudget? imageVisibilityBudget = null;
        string? InitialName(PdfPageColorSpace space) =>
            space.DefaultResourceName is string key && (placeholders.ContainsKey(key) || inheritedDefaults?.ContainsKey(key) == true)
                ? key : null;

        bool IsHiddenImage(string name, PdfPageXObjectPaintState paint) {
            if (paint.FillOpacity <= 0D) return true;
            // Local form scans can check their own clip, but page bounds require a known placement.
            if (!pageTransform.HasValue && !paint.ClipPath.HasValue) return false;
            var placement = BuildImagePlacement(0, name, 0, 0, paint.Transform, paint.ClipPath,
                OfficeColor.Black, paint.FillOpacity);
            return IsInvisibleImagePlacement(placement, pageSize.Height, pageSize.Width, pageSize.Height,
                imageVisibilityBudget ??= new VisualGeometryBudget(), checkPageBounds: pageTransform.HasValue);
        }

        void Register(string name, bool painted) {
            if (painted && name is "DefaultGray" or "DefaultRGB" or "DefaultCMYK") names.RecordPaintedDefault(name);
            if (names.ColorSpaces.Add(name) && referencedColorSpaces?.Contains(name) == true) unseenColorSpaces--;
        }

        void RegisterDefault(PdfObject? selection, bool painted, PdfPageXObjectPaintState? image = null) {
            PdfObject? space = ResolveObject(selection);
            if (space is PdfArray { Items.Count: 1 } array) space = ResolveObject(array.Items[0]);
            if (space is not PdfName selected) return;
            if (ResourceResolver.ResolveNamedColorSpace(selected, colorSpaces, _objects) is not PdfName device) return;
            string? key = PdfPageColorSpace.DefaultForDevice(device.Name);
            if (key == null || !placeholders.ContainsKey(key) || names.IsPaintedDefault(key)) return;
            if (image is { } paint && IsHiddenImage(selected.Name, paint)) return;
            Register(key, painted);
        }

        void RegisterSelection(string name, bool painted) {
            Register(name, painted);
            if (colorSpaces?.Items.TryGetValue(name, out var selection) != true) return;
            if (ResolveObject(selection) is PdfArray pattern && pattern.Items.Count == 2 &&
                ResolveObject(pattern.Items[0]) is PdfName { Name: "Pattern" }) RegisterDefault(pattern.Items[1], painted);
            else RegisterDefault(selection, painted);
        }

        _ = PdfPageXObjectInvocationParser.Parse(
            content,
            pageTransform ?? Matrix2D.Identity,
            pageSize.Height,
            GetGraphicsStateResources(resources, pageContentBudget: null),
            placeholders,
            visibility,
            initialFillOpacity: inheritedPaint?.FillOpacity,
            initialStrokeOpacity: inheritedPaint?.StrokeOpacity,
            initialClipPath: initialClipPath,
            maxOperations: _limits.MaxContentOperations,
            maxNestingDepth: _limits.MaxContentNestingDepth,
            isForm: name => TryGetFormStream(resources, name, out _),
            maxGraphicsStateDepth: _limits.MaxGraphicsStateDepth,
            maxOperands: _limits.MaxContentOperands,
            // A form read without its placement can lie anywhere, so only its own clips can hide what it paints.
            pageWidth: pageTransform.HasValue ? pageSize.Width : null,
            xObjectPaintChannelResolver: (name, paintState) => {
                if (!TryGetXObjectStream(resources, name, out PdfStream? xObject) || xObject == null)
                    return PdfType3PaintChannels.None;
                if (visibility != null && xObject.Dictionary.Items.TryGetValue("OC", out var layer) &&
                    visibility.IsHidden(layer)) return PdfType3PaintChannels.None;
                if (xObject.Dictionary.Get<PdfName>("Subtype")?.Name != "Image") return PdfType3PaintChannels.Both;
                if (PdfImageMaskNormalizer.IsImageMask(xObject, _objects))
                    return IsHiddenImage(name, paintState) ? PdfType3PaintChannels.None : PdfType3PaintChannels.Fill;
                if (xObject.Dictionary.Items.TryGetValue("ColorSpace", out var selection)) RegisterDefault(selection, true, paintState);
                return PdfType3PaintChannels.Visible;
            },
            inlineImageArrayComponentCount: array => GetDeclaredColorSpaceComponentCount(array),
            initialFillColorSpace: initialFillSpace,
            initialStrokeColorSpace: initialStrokeSpace,
            initialFillResourceName: InitialName(initialFillSpace),
            initialStrokeResourceName: InitialName(initialStrokeSpace),
            visibleColorSpaceVisitor: name => RegisterSelection(name, painted: true),
            formColorSpaceVisitor: name => RegisterSelection(name, painted: false),
            hiddenXObjectVisitor: names.RecordHiddenXObject,
            clipFontResolver: name => FindFontResource(resources, name),
            operatorVisitor: names.ObserveOperator,
            operationCheck: operationCheck,
            textClippingBudget: new PdfTextClippingBudget(_limits),
            stopRequested: stopRequested,
            collectInvocations: false);
        names.IsComplete = stopRequested == null || unseenColorSpaces > 0;
        return names;
    }

    /// <summary>
    /// Returns the declared names that occur as a name token in the content. Plain ASCII names are found by their
    /// literal spelling; names written with <c>#</c> escapes are decoded first. A declared name that is not plain
    /// ASCII, or content with too many escaped names to check cheaply, counts as referenced.
    /// </summary>
    private static HashSet<string> GetReferencedResourceNames<TValue>(PdfContentSource content, Dictionary<string, TValue> declared) {
        var referenced = new HashSet<string>(StringComparer.Ordinal);
        foreach (string name in declared.Keys) {
            if (name is "DefaultGray" or "DefaultRGB" or "DefaultCMYK" || !IsPlainAsciiName(name) || content.IndexOf("/" + name) >= 0) referenced.Add(name);
        }
        if (referenced.Count == declared.Count) return referenced;

        return content.Text is string text
            ? AddEscapedNameReferences(new PdfStringContentText(text), declared, referenced)
            : AddEscapedNameReferences(new PdfByteContentText(content.Bytes!), declared, referenced);
    }

    private static HashSet<string> AddEscapedNameReferences<TText, TValue>(TText text, Dictionary<string, TValue> declared,
        HashSet<string> referenced) where TText : struct, IPdfContentText {
        int escapedNames = 0;
        for (int hash = text.IndexOf("#", 0, text.Length); hash >= 0;
             hash = hash + 1 < text.Length ? text.IndexOf("#", hash + 1, text.Length - hash - 1) : -1) {
            int start = hash;
            while (start > 0 && hash - start < MaximumNameScanLength && !IsContentDelimiter(text[start - 1])) start--;
            if (start > 0 && !IsContentDelimiter(text[start - 1])) {
                // The token is longer than the scan reaches, so it may be an escaped name; count every declared name.
                referenced.UnionWith(declared.Keys);
                return referenced;
            }
            if (start == 0 || text[start - 1] != '/') continue;
            if (++escapedNames > MaximumEscapedNameChecks) {
                referenced.UnionWith(declared.Keys);
                return referenced;
            }
            int end = hash + 1;
            while (end < text.Length && !IsContentDelimiter(text[end])) end++;
            string decoded = PdfSyntax.DecodeName(text.Substring(start, end - start));
            if (declared.ContainsKey(decoded)) referenced.Add(decoded);
        }
        return referenced;
    }

    private const int MaximumNameScanLength = 256;
    private const int MaximumEscapedNameChecks = 64;

    private static bool IsPlainAsciiName(string name) {
        foreach (char character in name) {
            if (character <= ' ' || character >= 0x7F || character == '#' || IsContentDelimiter(character)) return false;
        }
        return name.Length > 0;
    }

    private static bool IsContentDelimiter(char value) =>
        char.IsWhiteSpace(value) || value is '/' or '[' or ']' or '(' or ')' or '<' or '>' or '%';

    /// <summary>Declared color-space names that the content visibly invokes, which is all text interpretation needs.</summary>
    private HashSet<string> GetVisibleColorSpaceNames(
        PdfContentSource content,
        PdfDictionary? resources,
        Action? operationCheck = null) =>
        GetInvokedResourceNames(content, resources, operationCheck, stopWhenColorSpacesKnown: true).ColorSpaces;

    private HashSet<string> GetRootVisibleColorSpaceNames(
        PdfContentSource content,
        PdfDictionary? resources,
        Action? operationCheck = null) {
        lock (RootInvokedResourceNamesSync) {
            if (_rootInvokedResourceNamesInitialized) return _rootInvokedResourceNames!.ColorSpaces;
            if (_rootVisibleColorSpaceNames != null) return _rootVisibleColorSpaceNames;
            PdfPageInvokedResourceNames names = GetInvokedResourceNames(content, resources, operationCheck, stopWhenColorSpacesKnown: true, pageTransform: GetVisualPageTransform());
            if (names.IsComplete) {
                _rootInvokedResourceNames = names;
                _rootInvokedResourceNamesInitialized = true;
            }
            _rootVisibleColorSpaceNames = names.ColorSpaces;
            return names.ColorSpaces;
        }
    }

    private PdfPageInvokedResourceNames GetRootInvokedResourceNames(
        PdfContentSource content,
        PdfDictionary? resources,
        Action? operationCheck = null) {
        lock (RootInvokedResourceNamesSync) {
            if (!_rootInvokedResourceNamesInitialized) {
                _rootInvokedResourceNames = GetInvokedResourceNames(content, resources, operationCheck, pageTransform: GetVisualPageTransform());
                _rootInvokedResourceNamesInitialized = true;
            }

            return _rootInvokedResourceNames!;
        }
    }

    private Dictionary<string, PdfPageColorSpace> GetColorSpaceResourcePlaceholders(PdfDictionary? resources) {
        var result = new Dictionary<string, PdfPageColorSpace>(StringComparer.Ordinal);
        if (resources == null ||
            !resources.Items.TryGetValue("ColorSpace", out PdfObject? colorSpacesObject) ||
            ResolveDictionary(colorSpacesObject) is not PdfDictionary colorSpaces) return result;
        if (colorSpaces.Items.Count > _limits.MaxColorSpaceResourcesPerPage) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Pdf, "MaxColorSpaceResourcesPerPage", _limits.MaxColorSpaceResourcesPerPage, message: $"The page declares more than {_limits.MaxColorSpaceResourcesPerPage} color-space resources.");
        }
        foreach (KeyValuePair<string, PdfObject> entry in colorSpaces.Items) {
            PdfObject? resolved = ResolveObject(entry.Value);
            bool isPattern = resolved is PdfName { Name: "Pattern" } ||
                resolved is PdfArray { Items.Count: > 0 } array &&
                ResolveObject(array.Items[0]) is PdfName { Name: "Pattern" };
            result[entry.Key] = isPattern
                ? new PdfPageColorSpace(PdfPageColorSpaceKind.Pattern)
                : PdfPageColorSpace.Placeholder(GetDeclaredColorSpaceComponentCount(resources, entry.Key));
        }
        return result;
    }

    private int GetDeclaredColorSpaceComponentCount(PdfDictionary? resources, string name) {
        if (name is "DeviceRGB" or "RGB" or "CalRGB" or "Lab") return 3;
        if (name is "DeviceCMYK" or "CMYK") return 4;
        if (name is "DeviceGray" or "G") return 1;
        PdfDictionary? colorSpaces = ResolveDictionary(
            resources?.Items.TryGetValue("ColorSpace", out PdfObject? declaration) == true ? declaration : null);
        if (colorSpaces == null || !colorSpaces.Items.TryGetValue(name, out PdfObject? value)) return 1;
        PdfObject? resolved = ResolveObject(value);
        if (resolved is PdfName directName) return GetDeclaredColorSpaceComponentCount(null, directName.Name);
        if (resolved is not PdfArray { Items.Count: > 0 } array) return 1;
        return GetDeclaredColorSpaceComponentCount(array, fallback: 1);
    }

    private int GetDeclaredColorSpaceComponentCount(PdfArray array, int fallback = 0) {
        if (array.Items.Count == 0 || ResolveObject(array.Items[0]) is not PdfName kind) return fallback;
        if (kind.Name is "DeviceRGB" or "RGB" or "CalRGB" or "Lab") return 3;
        if (kind.Name is "DeviceCMYK" or "CMYK") return 4;
        if (kind.Name is "Indexed" or "I" or "Separation") return 1;
        if (kind.Name is "DeviceN" or "NChannel") {
            return array.Items.Count > 1 && ResolveObject(array.Items[1]) is PdfArray colorants && colorants.Items.Count > 0
                ? colorants.Items.Count
                : fallback;
        }
        if (kind.Name is "ICCBased" or "ICC" && array.Items.Count > 1) {
            PdfObject? profile = ResolveObject(array.Items[1]);
            PdfDictionary? dictionary = profile switch {
                PdfStream stream => stream.Dictionary,
                PdfDictionary direct => direct,
                _ => null
            };
            PdfObject? componentCount = dictionary?.Items.TryGetValue("N", out PdfObject? declaredCount) == true
                ? ResolveObject(declaredCount)
                : null;
            int? count = componentCount is PdfNumber number &&
                number.Value >= int.MinValue && number.Value <= int.MaxValue &&
                number.Value == Math.Truncate(number.Value)
                    ? (int)number.Value
                    : null;
            return count is >= 1 and <= 4 ? count.Value : fallback;
        }
        return fallback;
    }

    internal sealed class PdfPageInvokedResourceNames {
        private HashSet<string>? _paintedDefaults;
        private HashSet<string>? _hiddenXObjects;
        internal void RecordPaintedDefault(string name) => (_paintedDefaults ??= new(StringComparer.Ordinal)).Add(name);
        internal bool IsPaintedDefault(string name) => _paintedDefaults?.Contains(name) == true;
        internal void RecordHiddenXObject(string name) => (_hiddenXObjects ??= new(StringComparer.Ordinal)).Add(name);
        internal bool HasHiddenInvocation(string name) => _hiddenXObjects?.Contains(name) == true;
        internal HashSet<string> ColorSpaces { get; } = new HashSet<string>(StringComparer.Ordinal);
        /// <summary>False when the pass stopped once the color-space answer was known, so the paint flags may be incomplete.</summary>
        internal bool IsComplete { get; set; } = true;
        internal bool HasObjectPaint { get; private set; }
        internal bool HasVectorPaint { get; private set; }

        /// <summary>The fewest straight sides that can draw a grid of two by two cells.</summary>
        private const int MinimumGridSegments = 6;

        /// <summary>Straight sides the content constructs (a rectangle has four), capped once a grid is possible.</summary>
        private int StraightSegments { get; set; }

        /// <summary>Paths begun, capped at two. A box takes one, however many sides it has.</summary>
        private int StartedPaths { get; set; }

        /// <summary>Whether lines are drawn; a filled box alone is a background.</summary>
        private bool HasStroke { get; set; }

        internal bool CanDrawGrid => StraightSegments >= MinimumGridSegments;

        /// <summary>Whether the page draws two lines, a box and a line, or the outline of a box, which can bound a table without dividers.</summary>
        internal bool CanDrawFrame => (StartedPaths > 1 || HasStroke && StraightSegments >= 4) && StraightSegments > 1;

        /// <summary>
        /// The same answer without object paint, for a pass that reads only the page's own paths: image and
        /// inline-image invocations add nothing to it, so walking them would only cost content passes.
        /// </summary>
        internal PdfPageInvokedResourceNames WithoutObjectPaint() {
            var copy = new PdfPageInvokedResourceNames { IsComplete = IsComplete, HasVectorPaint = HasVectorPaint, StraightSegments = StraightSegments, StartedPaths = StartedPaths, HasStroke = HasStroke };
            copy.ColorSpaces.UnionWith(ColorSpaces);
            return copy;
        }

        /// <summary>The paint flags of a page that draws no object, with the color spaces it visibly uses.</summary>
        internal PdfPageInvokedResourceNames WithColorSpaces(HashSet<string> names) {
            PdfPageInvokedResourceNames copy = WithoutObjectPaint();
            copy.ColorSpaces.UnionWith(names);
            return copy;
        }

        internal void ObserveOperator(string op) {
            if (op == "re") StraightSegments = Math.Min(MinimumGridSegments, StraightSegments + 4);
            // A closing operator may draw the last side (m l l l h is a frame of four).
            else if (op is "l" or "h" or "s" or "b" or "b*" && StraightSegments < MinimumGridSegments) StraightSegments++;
            if (op is "m" or "re" && StartedPaths < 2) StartedPaths++;
            if (op is "S" or "s" or "B" or "B*" or "b" or "b*") HasStroke = true;
            if (op is "Do" or "BI") HasObjectPaint = true;
            if (op is "S" or "s" or "f" or "F" or "f*" or "B" or "B*" or "b" or "b*" or "sh") HasVectorPaint = true;
        }
    }

    // Type 3 charprocs, patterns and graphics-state masks can paint nested
    // content even when the page has no direct image or path paint operator.
    private bool HasIndirectPaintResources(
        PdfDictionary? resources,
        Action? operationCheck = null,
        CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        if (resources == null) return false;
        if (resources.Items.ContainsKey("Pattern") || resources.Items.ContainsKey("ExtGState")) return true;
        if (!resources.Items.TryGetValue("Font", out PdfObject? fontsObject)) return false;
        if (ResolveDictionary(fontsObject) is not PdfDictionary fonts) return true;
        foreach (PdfObject fontObject in fonts.Items.Values) {
            cancellationToken.ThrowIfCancellationRequested();
            operationCheck?.Invoke();
            // Inspect only the declaration. Creating a font resource would decode
            // unused CMaps and embedded programs just to decide whether to scan.
            if (ResolveDictionary(fontObject) is not PdfDictionary font ||
                !font.Items.TryGetValue("Subtype", out PdfObject? subtypeObject) ||
                ResolveObject(subtypeObject) is not PdfName subtype || subtype.Name == "Type3") return true;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return false;
    }

    private bool TryReadColorSpaceResource(PdfObject? value, out PdfPageColorSpace colorSpace) =>
        TryReadColorSpaceResource(value, evaluationBudget: null, functionResolutionContext: null, out colorSpace);

    private bool TryReadColorSpaceResource(
        PdfObject? value,
        Func<int, bool>? evaluationBudget,
        PdfColorFunctionResolutionContext? functionResolutionContext,
        out PdfPageColorSpace colorSpace) =>
        TryReadExtendedColorSpaceResource(value, 0, evaluationBudget, functionResolutionContext, out colorSpace);

    private bool TryReadCalRgbColorSpace(PdfDictionary calibration, out PdfPageColorSpace colorSpace) {
        colorSpace = PdfPageColorSpaceKind.DeviceGray;
        if (!PdfCalibratedColorSpaceSemantics.HasSupportedBlackPoint(calibration, _objects) ||
            !calibration.Items.TryGetValue("WhitePoint", out PdfObject? whitePointObject)) return false;
        double[] whitePoint = ReadColorSpaceNumberArray(whitePointObject);
        if (!PdfCalibratedColorSpaceSemantics.IsValidWhitePoint(whitePoint)) return false;

        if (!TryResolveOptionalColorSpaceEntry(calibration, "Gamma", out PdfObject? gammaObject, out bool hasGamma)) return false;
        double[]? gamma = null;
        if (hasGamma) {
            gamma = ReadColorSpaceNumberArray(gammaObject);
            if (gamma.Length != 3 || gamma.Any(static value => !IsFinite(value) || value <= 0D)) return false;
        }

        if (!TryResolveOptionalColorSpaceEntry(calibration, "Matrix", out PdfObject? matrixObject, out bool hasMatrix)) return false;
        double[]? matrix = null;
        if (hasMatrix) {
            matrix = ReadColorSpaceNumberArray(matrixObject);
            if (matrix.Length != 9 || matrix.Any(static value => !IsFinite(value))) return false;
        }

        colorSpace = PdfPageColorSpace.CalRgb(whitePoint[0], whitePoint[1], whitePoint[2], gamma, matrix);
        return true;
    }

    private static bool TryReadStandardColorSpaceName(string name, out PdfPageColorSpace colorSpace) {
        switch (name) {
            case "DeviceRGB":
            case "RGB":
                colorSpace = PdfPageColorSpaceKind.DeviceRgb;
                return true;
            case "DeviceCMYK":
            case "CMYK":
                colorSpace = PdfPageColorSpaceKind.DeviceCmyk;
                return true;
            case "DeviceGray":
            case "G":
                colorSpace = PdfPageColorSpaceKind.DeviceGray;
                return true;
            case "CalGray":
                colorSpace = PdfPageColorSpaceKind.CalGray;
                return true;
            case "CalRGB":
                colorSpace = PdfPageColorSpaceKind.CalRgb;
                return true;
            case "Lab":
                colorSpace = PdfPageColorSpaceKind.Lab;
                return true;
            case "Pattern":
                colorSpace = PdfPageColorSpaceKind.Pattern;
                return true;
            default:
                colorSpace = PdfPageColorSpaceKind.DeviceGray;
                return false;
        }
    }

    private double? ReadOpacity(PdfDictionary dictionary, string key) {
        if (!dictionary.Items.TryGetValue(key, out PdfObject? value) ||
            ResolveObject(value) is not PdfNumber number) {
            return null;
        }

        if (number.Value < 0D) {
            return 0D;
        }

        return number.Value > 1D ? 1D : number.Value;
    }

    private double? ReadStrokeWidth(PdfDictionary dictionary) {
        if (!dictionary.Items.TryGetValue("LW", out PdfObject? value) ||
            ResolveObject(value) is not PdfNumber number) {
            return null;
        }

        return Math.Max(0D, number.Value);
    }

    private OfficeStrokeDashStyle? ReadStrokeDashStyle(PdfDictionary dictionary) {
        if (!dictionary.Items.TryGetValue("D", out PdfObject? value) ||
            ResolveObject(value) is not PdfArray dash ||
            dash.Items.Count == 0 ||
            ResolveObject(dash.Items[0]) is not PdfArray dashArray) {
            return null;
        }

        IReadOnlyList<double> values = ReadNumberArray(dashArray);
        if (values.Count == 0) {
            return OfficeStrokeDashStyle.Solid;
        }

        if (values.Count >= 6) {
            return OfficeStrokeDashStyle.DashDotDot;
        }

        if (values.Count >= 4) {
            return OfficeStrokeDashStyle.DashDot;
        }

        if (values.Count >= 2) {
            return values[0] <= values[1] ? OfficeStrokeDashStyle.Dot : OfficeStrokeDashStyle.Dash;
        }

        return OfficeStrokeDashStyle.Solid;
    }

    private PdfStrokeDashPattern? ReadStrokeDashPattern(PdfDictionary dictionary) {
        if (!dictionary.Items.TryGetValue("D", out PdfObject? value) ||
            ResolveObject(value) is not PdfArray dash ||
            dash.Items.Count != 2 ||
            ResolveObject(dash.Items[0]) is not PdfArray dashArray ||
            ResolveObject(dash.Items[1]) is not PdfNumber phase ||
            !IsFinite(phase.Value)) return null;

        IReadOnlyList<double> values = ReadNumberArray(dashArray);
        if (values.Count != dashArray.Items.Count || values.Any(static item => !IsFinite(item) || item < 0D)) return null;
        return new PdfStrokeDashPattern(values, phase.Value);
    }

    private OfficeStrokeLineCap? ReadStrokeLineCap(PdfDictionary dictionary) {
        int? lineCap = TryReadInteger(dictionary.Items.TryGetValue("LC", out PdfObject? value) ? value : null);
        switch (lineCap) {
            case 0:
                return OfficeStrokeLineCap.Butt;
            case 1:
                return OfficeStrokeLineCap.Round;
            case 2:
                return OfficeStrokeLineCap.Square;
            default:
                return null;
        }
    }

    private double? ReadStrokeMiterLimit(PdfDictionary dictionary) =>
        dictionary.Items.TryGetValue("ML", out PdfObject? value) &&
        ResolveEffectObject(value) is PdfNumber number && IsFinite(number.Value) && number.Value >= 1D
            ? number.Value
            : null;

    private OfficeStrokeLineJoin? ReadStrokeLineJoin(PdfDictionary dictionary) {
        int? lineJoin = TryReadInteger(dictionary.Items.TryGetValue("LJ", out PdfObject? value) ? value : null);
        switch (lineJoin) {
            case 0:
                return OfficeStrokeLineJoin.Miter;
            case 1:
                return OfficeStrokeLineJoin.Round;
            case 2:
                return OfficeStrokeLineJoin.Bevel;
            default:
                return null;
        }
    }

    private void AddAnnotationAppearances(
        OfficeDrawing drawing,
        double pageHeight,
        Matrix2D pageTransform,
        TextContentParser.TextOutputBudget textOutputBudget,
        PageContentBudget pageContentBudget,
        Type3GlyphBudget type3GlyphBudget,
        PdfTextClippingBudget invocationTextClippingBudget,
        PdfTextClippingBudget patternTextClippingBudget,
        CancellationToken cancellationToken,
        PdfArray? selectedAnnotations = null,
        Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource>? registeredFonts = null,
        Dictionary<(string Family, OfficeFontStyle Style), PaintedGlyphMap>? paintedGlyphMaps = null,
        bool printableOnly = false) {
        cancellationToken.ThrowIfCancellationRequested();
        PdfArray? annotations = selectedAnnotations;
        if (annotations == null && PageDictionary.Items.TryGetValue("Annots", out PdfObject? annotationsObject))
            annotations = ResolveArray(annotationsObject);
        if (annotations == null) {
            return;
        }
        EnsureAnnotationBudget(annotations);

        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        registeredFonts ??= new Dictionary<(string Family, OfficeFontStyle Style), PdfFontResource>();
        paintedGlyphMaps ??= pageContentBudget.PaintedGlyphMaps;
        PdfFontResourceSet pageFontResources = _fontResourceCache.GetOrCreate(pageResources, _objects, cancellationToken: cancellationToken);
        Dictionary<string, Func<byte[], int, string>> pageDecoders = pageFontResources.Decoders;
        Dictionary<string, Func<byte[], double>> pageWidthProviders = pageFontResources.WidthProviders;
        Dictionary<string, PdfFontResource> pageFonts = _fontResourceCache.GetFonts(pageResources, _objects, forDrawing: true, cancellationToken);
        var activeForms = new HashSet<PdfStream>();
        // Collect all appearance aliases before rebuilding the root font. Otherwise a page with
        // many distinct annotation glyphs rebuilds the entire cmap once per appearance.
        var appearanceBatches = new List<(List<PdfPageDrawingElement> Elements, Matrix2D Transform,
            List<TextContentParser.DrawingScope> DrawingScopes)>();
        for (int i = 0; i < annotations.Items.Count; i++) {
            using IDisposable projectionScope = pageContentBudget.BeginTransparencyGroupProjectionScope();
            cancellationToken.ThrowIfCancellationRequested();
            PdfDictionary? annotation = ResolveDictionary(annotations.Items[i]);
            if (annotation == null ||
                !TryReadRectangle(annotation.Items.TryGetValue("Rect", out PdfObject? rectangleObject) ? rectangleObject : null, out (double X1, double Y1, double X2, double Y2) rectangle) ||
                IsHiddenAnnotation(annotation, printing: printableOnly) ||
                (printableOnly && !IsPrintableAnnotation(annotation)) ||
                !TryGetRenderableAnnotationAppearanceStream(annotation, out PdfStream appearanceStream, out _, cancellationToken)) {
                continue;
            }

            PdfDictionary? appearanceResources = ResolveDictionary(appearanceStream.Dictionary.Items.TryGetValue("Resources", out PdfObject? resourcesObject) ? resourcesObject : null) ?? pageResources;
            RegisterEmbeddedFonts(drawing, appearanceResources, new HashSet<PdfStream>(), 0, registeredFonts,
                preserveExistingFaces: true, cancellationToken: cancellationToken);
            cancellationToken.ThrowIfCancellationRequested();
            PdfContentSource appearanceContent = WrapFormForReading(PdfEncoding.Latin1GetString(pageContentBudget.Decode(appearanceStream)), appearanceStream.Dictionary);
            if (appearanceContent.Length == 0 ||
                !TryCreateAnnotationAppearanceTransform(rectangle, appearanceStream.Dictionary, out Matrix2D placementTransform, out _)) {
                continue;
            }

            Matrix2D appearanceTransform = Matrix2D.Multiply(pageTransform, placementTransform);
            var elements = new List<PdfPageDrawingElement>();
            var primitives = new List<PdfPageVisualPrimitive>();
            var renderedType3PaintOrders = new RenderedType3TextTracker();
            CollectVisualPrimitivesAndForms(
                appearanceContent,
                appearanceResources,
                appearanceTransform,
                drawing.Width,
                pageHeight,
                primitives.Add,
                activeForms,
                renderedType3PaintOrders: renderedType3PaintOrders,
                type3GlyphBudget: type3GlyphBudget,
                allowSupportedType3TransparencyGroups: true,
                type3ImageVisitor: (placement, image, effect) => elements.Add(PdfPageDrawingElement.FromImage(placement, image, elements.Count).WithEffect(effect)),
                type3PrimitiveVisitor: (primitive, effect) => elements.Add(PdfPageDrawingElement.FromPrimitive(primitive, elements.Count).WithEffect(effect)),
                type3GroupVisitor: (group, transform, paintOrder, key, effect) => elements.Add(PdfPageDrawingElement.FromGroup(group, transform, paintOrder, key, elements.Count).WithEffect(effect)),
                tilingPatternResourceCache: new TilingPatternResourceCache(cancellationToken),
                textOutputBudget: textOutputBudget,
                invocationTextClippingBudget: invocationTextClippingBudget,
                patternTextClippingBudget: patternTextClippingBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                scaleStrokeWidthWithTransform: true,
                outlineStrokes: true);
            cancellationToken.ThrowIfCancellationRequested();
            for (int primitiveIndex = 0; primitiveIndex < primitives.Count; primitiveIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                elements.Add(PdfPageDrawingElement.FromPrimitive(primitives[primitiveIndex], elements.Count));
            }

            var textSpans = new List<PdfTextSpan>();
            var appearanceDrawingScopes = new List<TextContentParser.DrawingScope>();
            PdfFontResourceSet ownFonts = GetOwnFontResources(appearanceStream.Dictionary, cancellationToken);
            Dictionary<string, Func<byte[], int, string>> appearanceDecoders = MergeDecoders(pageDecoders, ownFonts.Decoders);
            Dictionary<string, Func<byte[], double>> appearanceWidthProviders = MergeWidthProviders(pageWidthProviders, ownFonts.WidthProviders);
            Dictionary<string, PdfFontResource> appearanceFonts = MergeFonts(pageFonts, _fontResourceCache.GetFonts(appearanceResources, _objects, forDrawing: true, cancellationToken));
            PdfContentSource transformedAppearanceContent = WrapReusedContentWithTransform(appearanceContent, appearanceTransform, out int transformedAppearanceContentOffset);
            CollectTextAndForms(
                transformedAppearanceContent,
                appearanceResources,
                appearanceDecoders,
                appearanceWidthProviders,
                appearanceFonts,
                textSpans,
                activeForms,
                pageHeight,
                paintOrderOffset: -transformedAppearanceContentOffset,
                useLogicalTextFilters: false,
                textOutputBudget: textOutputBudget,
                textClippingBudget: invocationTextClippingBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                contentOrderOffset: -transformedAppearanceContentOffset,
                cancellationCheck: cancellationToken.ThrowIfCancellationRequested,
                onCompletedDrawingScope: appearanceDrawingScopes.Add);
            PdfPaintedGlyphRuns.SplitComplexRuns(textSpans, pageContentBudget.ChargePositionedTextWorkCharacters,
                cancellationToken);
            PdfArabicPaintedForms.Apply(textSpans, cancellationToken);
            for (int textIndex = 0; textIndex < textSpans.Count; textIndex++) {
                cancellationToken.ThrowIfCancellationRequested();
                if (renderedType3PaintOrders.Contains(textSpans[textIndex].PaintOrder, textSpans[textIndex].ContentOrderKey)) continue;
                elements.Add(PdfPageDrawingElement.FromText(textSpans[textIndex].ForDrawing(), elements.Count));
            }

            var imagePlacements = new List<PdfImagePlacement>();
            CollectImagePlacementsAndForms(
                appearanceContent,
                appearanceResources,
                0,
                appearanceTransform,
                pageHeight,
                imagePlacements,
                activeForms,
                textClippingBudget: invocationTextClippingBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root);
            cancellationToken.ThrowIfCancellationRequested();
            if (imagePlacements.Count > 0) {
                var images = new ExtractedImageLookup(GetImagesForResources(
                    appearanceResources,
                    0,
                    imagePlacements,
                    colorizeImageMasks: true,
                    pageContentBudget, cancellationToken: cancellationToken));
                for (int imageIndex = 0; imageIndex < imagePlacements.Count; imageIndex++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    PdfImagePlacement placement = imagePlacements[imageIndex];
                    PdfExtractedImage? image = images.Find(placement);
                    if (image != null) {
                        elements.Add(PdfPageDrawingElement.FromImage(placement, image, elements.Count));
                    }
                }
            }
            var appearanceEffects = new List<PdfPageDrawingEffectTransition>();
            CollectGraphicsEffectTransitions(
                appearanceContent,
                appearanceResources,
                appearanceTransform,
                pageHeight,
                appearanceEffects,
                new HashSet<PdfStream>(),
                PdfPageDrawingEffect.Default,
                textClippingBudget: invocationTextClippingBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root);
            cancellationToken.ThrowIfCancellationRequested();
            SortGraphicsEffectTransitions(appearanceEffects);
            OverlayDrawingEffects(elements, appearanceEffects);

            SortDrawingElements(elements);
            AddPaintedGlyphMappings(drawing, registeredFonts, elements, appearanceDrawingScopes, paintedGlyphMaps, pageContentBudget, cancellationToken,
                deferFontRegistration: true);
            appearanceBatches.Add((elements, appearanceTransform, appearanceDrawingScopes));
        }
        ApplyPaintedGlyphMappings(drawing, registeredFonts, paintedGlyphMaps);
        foreach ((List<PdfPageDrawingElement> elements, Matrix2D appearanceTransform,
            List<TextContentParser.DrawingScope> drawingScopes) in appearanceBatches) {
            cancellationToken.ThrowIfCancellationRequested();
            var appearanceSoftMasks = new Dictionary<(PdfStream Group, PdfDictionary? ParentResources, OfficeSoftMaskMode Mode, OfficeColor Backdrop, Matrix2D Transform, double Width, double Height, OfficeIccRenderingIntent Intent), OfficeDrawingSoftMask>();
            var activeAppearanceSoftMasks = new HashSet<PdfStream>();
            ReplayDrawingElements(drawing, pageHeight, elements, drawingScopes, pageContentBudget, (destination, element) =>
                AddDrawingElement(destination, pageHeight, appearanceTransform, element, appearanceSoftMasks, activeAppearanceSoftMasks, textOutputBudget, pageContentBudget, type3GlyphBudget, invocationTextClippingBudget, patternTextClippingBudget, allowRedundantPageClipRemoval: false, cancellationToken), cancellationToken);
        }
        // A nested group may merge its own font collection into the root during replay.
        // Restore the complete alias map once after every appearance has been added.
        ApplyPaintedGlyphMappings(drawing, registeredFonts, paintedGlyphMaps);
    }

    private bool TryGetRenderableAnnotationAppearanceStream(
        PdfDictionary annotation,
        out PdfStream stream,
        out bool synthesized, CancellationToken cancellationToken,
        ICollection<PdfTextEncodingDiagnostic>? undrawnText = null) {
        bool isWidget = string.Equals(annotation.Get<PdfName>("Subtype")?.Name, "Widget", StringComparison.Ordinal);
        PdfDictionary? acroForm = isWidget ? GetAcroForm() : null;
        // NeedAppearances asks viewers to regenerate variable-text widget appearances from the field values.
        if (acroForm != null && ResolveObject(acroForm.Items.TryGetValue("NeedAppearances", out PdfObject? needAppearances) ? needAppearances : null) is PdfBoolean { Value: true } &&
            PdfFormFiller.IsVariableTextWidget(_objects, annotation, _limits.MaxFormFieldDepth) &&
            PdfFormFiller.TryCreateTransientWidgetAppearance(_objects, annotation, acroForm, out stream,
                _limits.MaxDecodedStreamBytes, _limits.MaxDecodedTextCharacters, _limits.MaxFormFieldDepth, cancellationToken)) {
            synthesized = true;
            return true;
        }

        if (TryGetNormalAppearanceStream(annotation, out stream)) {
            synthesized = false;
            return true;
        }

        // A widget whose appearance dictionary lacks the current state intentionally paints nothing.
        if (isWidget) {
            synthesized = !annotation.Items.ContainsKey("AP") &&
                PdfFormFiller.TryCreateTransientWidgetAppearance(_objects, annotation, acroForm, out stream,
                    _limits.MaxDecodedStreamBytes, _limits.MaxDecodedTextCharacters, _limits.MaxFormFieldDepth, cancellationToken);
            return synthesized;
        }

        synthesized = PdfAnnotationFlattener.TryCreateSyntheticAppearanceStream(_objects, annotation, out stream, undrawnText);
        return synthesized;
    }

    private PdfDictionary? GetAcroForm() =>
        LazyInitializer.EnsureInitialized(ref _acroForm, static () => new PdfReadCache<PdfDictionary?>())!
            .GetOrCreate(this, static (page, cancellationToken) => page.ResolveDictionary(
            PdfSyntax.FindCatalog(page._objects, cancellationToken: cancellationToken) is PdfDictionary catalog &&
            catalog.Items.TryGetValue("AcroForm", out PdfObject? acroForm) ? acroForm : null));

    private bool TryGetNormalAppearanceStream(PdfDictionary annotation, out PdfStream stream) {
        stream = null!;
        PdfDictionary? appearance = ResolveDictionary(annotation.Items.TryGetValue("AP", out PdfObject? appearanceObject) ? appearanceObject : null);
        if (appearance == null || !appearance.Items.TryGetValue("N", out PdfObject? normalAppearanceObject)) {
            return false;
        }

        PdfObject? normalAppearance = ResolveObject(normalAppearanceObject);
        if (normalAppearance is PdfStream directStream) {
            stream = directStream;
            return true;
        }

        if (normalAppearance is not PdfDictionary stateDictionary || stateDictionary.Items.Count == 0) {
            return false;
        }

        if (stateDictionary.Items.Count > _limits.MaxFormFieldAppearanceStates) {
            throw PdfReadLimit.Exceeded(
                nameof(_limits.MaxFormFieldAppearanceStates),
                _limits.MaxFormFieldAppearanceStates,
                stateDictionary.Items.Count);
        }

        if (annotation.Items.TryGetValue("AS", out PdfObject? appearanceStateObject) &&
            ResolveObject(appearanceStateObject) is PdfName appearanceState) {
            if (stateDictionary.Items.TryGetValue(appearanceState.Name, out PdfObject? stateObject) &&
                ResolveObject(stateObject) is PdfStream stateStream) {
                stream = stateStream;
                return true;
            }

            return false;
        }

        foreach (KeyValuePair<string, PdfObject> state in stateDictionary.Items) {
            if (string.Equals(state.Key, "Off", StringComparison.Ordinal)) {
                continue;
            }

            if (ResolveObject(state.Value) is PdfStream fallbackStream) {
                stream = fallbackStream;
                return true;
            }
        }

        foreach (KeyValuePair<string, PdfObject> state in stateDictionary.Items) {
            if (ResolveObject(state.Value) is PdfStream fallbackStream) {
                stream = fallbackStream;
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Returns false for an appearance that encloses no area and so paints nothing, and for one whose bounding box or
    /// matrix is missing or malformed (<paramref name="malformed"/>), which is skipped while the rest of the page renders.
    /// </summary>
    private bool TryCreateAnnotationAppearanceTransform((double X1, double Y1, double X2, double Y2) rectangle, PdfDictionary appearanceDictionary,
        out Matrix2D transform, out bool malformed) {
        transform = Matrix2D.Identity;
        malformed = false;
        Matrix2D placement, matrix;
        try {
            if (!PdfAppearancePlacement.TryRead(appearanceDictionary, value => ResolveObject(value),
                    rectangle.X1, rectangle.Y1, rectangle.X2 - rectangle.X1, rectangle.Y2 - rectangle.Y1, out placement, out matrix))
                return false;
        } catch (InvalidOperationException) {
            malformed = true;
            return false;
        }
        transform = Matrix2D.Multiply(placement, matrix);
        return true;
    }

    private double ReadMatrixNumber(PdfArray matrix, int index, double fallback) =>
        ResolveObject(matrix.Items[index]) is PdfNumber number ? number.Value : fallback;

    private bool TryReadBox(PdfObject? obj, out (double X1, double Y1, double X2, double Y2) box) =>
        TryReadRectangle(obj, out box);

    /// <summary>
    /// Whether the annotation is suppressed on screen or, when <paramref name="printing"/>, on paper. NoView only suppresses
    /// screen display, so a NoView annotation with the Print flag still prints; Invisible and Hidden suppress both.
    /// </summary>
    private bool IsHiddenAnnotation(PdfDictionary annotation, bool printing = false) {
        int? flags = TryReadInteger(annotation.Items.TryGetValue("F", out PdfObject? flagsObject) ? flagsObject : null);
        if (!flags.HasValue) {
            return false;
        }

        const int invisible = 1;
        const int hidden = 2;
        const int noView = 32;
        return (flags.Value & (printing ? invisible | hidden : invisible | hidden | noView)) != 0;
    }

    private void AddTextSpans(OfficeDrawing drawing, double pageHeight, Matrix2D pageTransform) {
        var pageContentBudget = new PageContentBudget(this);
        IReadOnlyList<PdfTextSpan> spans = GetVisualTextSpans(pageHeight, pageTransform);
        for (int i = 0; i < spans.Count; i++) {
            AddTextSpan(drawing, pageHeight, spans[i], pageContentBudget);
        }
    }

    private IReadOnlyList<PdfTextSpan> GetVisualTextSpans(
        double pageHeight,
        Matrix2D pageTransform,
        TextContentParser.TextOutputBudget? textOutputBudget = null,
        PageContentBudget? pageContentBudget = null,
        bool useLogicalTextFilters = false,
        bool includeArtifactText = false,
        Action<int>? onTextSpan = null,
        Action? cancellationCheck = null,
        Action<TextContentParser.DrawingScope>? onCompletedDrawingScope = null,
        Action<PdfUnsupportedTextMappingException, int?>? onUnmappableText = null) {
        cancellationCheck?.Invoke();
        textOutputBudget ??= CreateTextOutputBudget();
        pageContentBudget ??= new PageContentBudget(this);
        var spans = new List<PdfTextSpan>();
        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        PdfFontResourceSet pageFontResources = _fontResourceCache.GetOrCreate(pageResources, _objects);
        Dictionary<string, Func<byte[], int, string>> pageDecoders = pageFontResources.Decoders;
        Dictionary<string, Func<byte[], double>> pageWidthProviders = pageFontResources.WidthProviders;
        Dictionary<string, PdfFontResource> pageFonts = _fontResourceCache.GetFonts(pageResources, _objects);
        var activeForms = new HashSet<PdfStream>();

        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        if (content.Length > 0) {
            PdfContentSource transformedContent = WrapContentBytesWithTransform(content, pageTransform, out int transformedContentOffset);
            CollectTextAndForms(
                transformedContent,
                pageResources,
                pageDecoders,
                pageWidthProviders,
                pageFonts,
                spans,
                activeForms,
                pageHeight,
                paintOrderOffset: -transformedContentOffset,
                useLogicalTextFilters: useLogicalTextFilters,
                includeArtifactText: includeArtifactText,
                textOutputBudget: textOutputBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                contentOrderOffset: -transformedContentOffset,
                onTextSpan: onTextSpan,
                cancellationCheck: cancellationCheck,
                onCompletedDrawingScope: onCompletedDrawingScope,
                onUnmappableText: onUnmappableText);
        }

        for (int index = 0; index < spans.Count; index++) {
            spans[index] = spans[index].ForDrawing();
        }
        if (!useLogicalTextFilters) {
            PdfPaintedGlyphRuns.SplitComplexRuns(spans, pageContentBudget.ChargePositionedTextWorkCharacters,
                pageContentBudget.CancellationToken);
            PdfArabicPaintedForms.Apply(spans, pageContentBudget.CancellationToken);
        }
        return spans.Count == 0 ? Array.Empty<PdfTextSpan>() : spans.AsReadOnly();
    }

    private TextContentParser.TextOutputBudget CreateTextOutputBudget() =>
        new(_limits.MaxActualTextCharacters, _limits.MaxDecodedTextCharacters);

    private static OfficeFontInfo ToOfficeFontInfo(
        string? baseFont,
        double size,
        string? drawingFontFamily,
        bool isBold,
        bool isItalic) {
        string normalized = StripSubsetPrefix(baseFont);
        OfficeFontStyle style = OfficeFontStyle.Regular;
        if (isBold) style |= OfficeFontStyle.Bold;
        if (isItalic) style |= OfficeFontStyle.Italic;

        string family = string.IsNullOrWhiteSpace(drawingFontFamily)
            ? ResolveOfficeFontFamily(normalized)
            : drawingFontFamily!;
        // A negative Tf size mirrors the glyphs; the drawing font takes its magnitude so the run still paints.
        return new OfficeFontInfo(family, Math.Abs(size), style);
    }

    private static string ResolveOfficeFontFamily(string baseFont) {
        if (string.IsNullOrWhiteSpace(baseFont)) {
            return "Helvetica";
        }

        string normalized = baseFont.Replace('_', ' ');
        if (normalized.StartsWith("Times-", StringComparison.Ordinal) ||
            normalized.StartsWith("TimesNewRoman", StringComparison.OrdinalIgnoreCase) ||
            normalized.StartsWith("Times New Roman", StringComparison.OrdinalIgnoreCase)) {
            return "Times New Roman";
        }

        if (normalized.StartsWith("Courier", StringComparison.OrdinalIgnoreCase)) {
            return "Courier New";
        }

        if (normalized.StartsWith("Helvetica", StringComparison.OrdinalIgnoreCase)) {
            return "Helvetica";
        }

        int hyphen = normalized.IndexOf('-');
        if (hyphen > 0) {
            normalized = normalized.Substring(0, hyphen);
        }

        normalized = RemoveFontSuffix(normalized, "BoldItalic");
        normalized = RemoveFontSuffix(normalized, "BoldOblique");
        normalized = RemoveFontSuffix(normalized, "SemiBold");
        normalized = RemoveFontSuffix(normalized, "DemiBold");
        normalized = RemoveFontSuffix(normalized, "Bold");
        normalized = RemoveFontSuffix(normalized, "Italic");
        normalized = RemoveFontSuffix(normalized, "Oblique");
        normalized = RemoveFontSuffix(normalized, "Regular");
        normalized = RemoveFontSuffix(normalized, "PSMT");
        normalized = RemoveFontSuffix(normalized, "MT");
        return string.IsNullOrWhiteSpace(normalized) ? "Helvetica" : normalized.Trim();
    }

    private static string StripSubsetPrefix(string? baseFont) {
        if (string.IsNullOrWhiteSpace(baseFont)) {
            return string.Empty;
        }

        string value = baseFont!.Trim();
        if (value.Length > 7 && value[6] == '+') {
            for (int i = 0; i < 6; i++) {
                char ch = value[i];
                if (ch < 'A' || ch > 'Z') {
                    return value;
                }
            }

            return value.Substring(7);
        }

        return value;
    }

    private static string RemoveFontSuffix(string value, string suffix) =>
        value.EndsWith(suffix, StringComparison.OrdinalIgnoreCase)
            ? value.Substring(0, value.Length - suffix.Length)
            : value;

    private void AddImages(OfficeDrawing drawing, double pageHeight, Matrix2D pageTransform) {
        IReadOnlyList<PdfImagePlacement> placements = GetVisualImagePlacements(pageHeight, pageTransform);
        if (placements.Count == 0) {
            return;
        }

        IReadOnlyList<PdfExtractedImage> images = GetImages(0, placements, colorizeImageMasks: true);
        AddImagePlacements(drawing, pageHeight, placements, images);
    }

    private IReadOnlyList<PdfImagePlacement> GetVisualImagePlacements(double pageHeight, Matrix2D pageTransform, PageContentBudget? pageContentBudget = null,
        PdfTextClippingBudget? textClippingBudget = null) {
        pageContentBudget ??= new PageContentBudget(this);
        var placements = new List<PdfImagePlacement>();
        PdfDictionary? pageResources = ResolveDictionary(GetInheritedValue("Resources"));
        var activeForms = new HashSet<PdfStream>();

        PdfContentSource content = GetContentStreamSequence(pageContentBudget).Source;
        if (content.Length > 0) {
            CollectImagePlacementsAndForms(
                content,
                pageResources,
                0,
                pageTransform,
                pageHeight,
                placements,
                activeForms,
                textClippingBudget: textClippingBudget,
                pageContentBudget: pageContentBudget,
                contentOrderPrefix: PdfContentOrderKey.Root,
                invokedResourceNames: GetRootInvokedResourceNames(content, pageResources,
                    pageContentBudget.CancellationToken.ThrowIfCancellationRequested));
        }

        return placements.Count == 0 ? Array.Empty<PdfImagePlacement>() : placements.AsReadOnly();
    }

    private static void AddImagePlacements(OfficeDrawing drawing, double pageHeight, IReadOnlyList<PdfImagePlacement> placements, IReadOnlyList<PdfExtractedImage> images) {
        var lookup = new ExtractedImageLookup(images);
        for (int i = 0; i < placements.Count; i++) {
            PdfImagePlacement placement = placements[i];
            PdfExtractedImage? image = lookup.Find(placement);
            if (image == null) {
                continue;
            }

            AddImagePlacement(drawing, pageHeight, placement, image);
        }
    }

    private static void AddImagePlacement(OfficeDrawing drawing, double pageHeight, PdfImagePlacement placement, PdfExtractedImage image, CancellationToken cancellationToken = default) {
        if (placement.Width <= 0D || placement.Height <= 0D || placement.AuthoredOpacity <= 0D ||
            placement.ClipPath is { } activeClip && (activeClip.Width <= 0D || activeClip.Height <= 0D)) {
            return;
        }

        if (TryAddPatternImageMask(drawing, pageHeight, placement, image, cancellationToken) ||
            TryAddShearedImagePlacement(drawing, pageHeight, placement, image, cancellationToken)) {
            return;
        }

        if (!TryCreateImageProjection(
                placement,
                pageHeight,
                drawing.Width,
                drawing.Height,
                out OfficeImageProjection projection,
                allowAxisAlignedFallback: !placement.RequireExactProjection)) {
            return;
        }

        if (!image.IsImageFile) {
            if (image.RequiresScanDecode && !IsInvisibleImagePlacement(placement, pageHeight, drawing.Width, drawing.Height)) {
                throw new NotSupportedException("The scanned image could not be decoded or projected: " + image.Filter + ".");
            }
            return;
        }

        byte[] drawingBytes = image.GetDrawingBytes(cancellationToken);
        if (TryAddClippedImagePlacement(drawing, placement, image, projection, drawingBytes)) {
            return;
        }

        drawing.AddImageSharedWithInterpolation(drawingBytes, image.ContentType, projection, image.Interpolate, opacity: placement.AuthoredOpacity ?? 1D, softMasked: IsSoftMasked(image));
    }

    // An image projection expresses rotation and flips only. A sheared image matrix is painted as a
    // group carrying the full affine, so the image covers its parallelogram rather than the bounding box.
    private static bool TryAddShearedImagePlacement(OfficeDrawing drawing, double pageHeight, PdfImagePlacement placement,
        PdfExtractedImage image, CancellationToken cancellationToken) {
        if (!image.IsImageFile || image.Width <= 0 || image.Height <= 0 ||
            !RequiresFullMatrixImageGroup(placement, pageHeight, drawing.Width, drawing.Height, placement.RequireExactProjection)) return false;
        return TryAddFullMatrixImage(drawing, image, image.GetDrawingBytes(cancellationToken),
            CreateImageUnitSquareTransform(placement, pageHeight), placement.AuthoredOpacity ?? 1D, placement.ClipPath);
    }

    // The image unit square in drawing space: row 0 at the top, with the page's y axis flipped.
    private static OfficeTransform CreateImageUnitSquareTransform(PdfImagePlacement placement, double pageHeight) =>
        new OfficeTransform(placement.A, -placement.B, -placement.C, placement.D,
            placement.C + placement.E, pageHeight - placement.D - placement.F);

    // True for a visible, invertible image matrix that no image projection can express (a shear).
    // Such an image is drawn exactly by TryAddFullMatrixImage. In exact mode this also covers matrices
    // that are only nearly axis-aligned or orthogonal, which the group draws without rounding.
    private static bool RequiresFullMatrixImageGroup(PdfImagePlacement placement, double pageHeight, double drawingWidth, double drawingHeight, bool exact) {
        if (!IsFinite(placement.A) || !IsFinite(placement.B) || !IsFinite(placement.C) ||
            !IsFinite(placement.D) || !IsFinite(placement.E) || !IsFinite(placement.F)) return false;
        if (exact ? IsExactlyPlainAxisAlignedImagePlacement(placement) : IsPlainAxisAlignedImagePlacement(placement)) return false;
        if (TryCreateTransformedImageProjection(placement, pageHeight, drawingWidth, drawingHeight, out _, requireExactOrthogonality: exact)) return false;
        OfficeTransform unitSquare = CreateImageUnitSquareTransform(placement, pageHeight);
        if (!unitSquare.TryInvert(out _)) return false;
        (double left, double top, double right, double bottom) = GetUnitSquareBounds(unitSquare);
        return HasVisibleOverlap(left, top, right - left, bottom - top, drawingWidth, drawingHeight);
    }

    // Whether an image placement can be drawn without approximating its matrix or crop.
    private static bool CanDrawImagePlacementExactly(PdfImagePlacement placement, double pageHeight, double drawingWidth, double drawingHeight) =>
        TryCreateImageProjection(placement, pageHeight, drawingWidth, drawingHeight, out _, allowAxisAlignedFallback: false) ||
        RequiresFullMatrixImageGroup(placement, pageHeight, drawingWidth, drawingHeight, exact: true);

    private static (double Left, double Top, double Right, double Bottom) GetUnitSquareBounds(OfficeTransform unitSquare) {
        OfficePoint p0 = unitSquare.TransformPoint(new OfficePoint(0D, 0D));
        OfficePoint p1 = unitSquare.TransformPoint(new OfficePoint(1D, 0D));
        OfficePoint p2 = unitSquare.TransformPoint(new OfficePoint(1D, 1D));
        OfficePoint p3 = unitSquare.TransformPoint(new OfficePoint(0D, 1D));
        return (Math.Min(Math.Min(p0.X, p1.X), Math.Min(p2.X, p3.X)), Math.Min(Math.Min(p0.Y, p1.Y), Math.Min(p2.Y, p3.Y)),
            Math.Max(Math.Max(p0.X, p1.X), Math.Max(p2.X, p3.X)), Math.Max(Math.Max(p0.Y, p1.Y), Math.Max(p2.Y, p3.Y)));
    }

    private static bool IsSoftMasked(PdfExtractedImage image) => image.TransparencyMaskKind is "soft-mask" or "embedded-soft-mask";

    // Paints an image full-frame inside a group whose transform maps the image unit square onto
    // unitSquare in drawing space, under an optional drawing-space clip.
    private static bool TryAddFullMatrixImage(OfficeDrawing drawing, PdfExtractedImage image, byte[] drawingBytes,
        OfficeTransform unitSquare, double opacity, PdfPageClipPath? clipPath) {
        var inner = new OfficeDrawing(image.Width, image.Height);
        inner.AddImageSharedWithInterpolation(drawingBytes, image.ContentType,
            new OfficeImageProjection(new OfficeImagePlacement(0D, 0D, image.Width, image.Height)), image.Interpolate,
            opacity: opacity, softMasked: IsSoftMasked(image));
        OfficeTransform transform = OfficeTransform.Scale(1D / image.Width, 1D / image.Height).Then(unitSquare);
        if (!clipPath.HasValue) {
            drawing.AddEffectDrawing(inner, transform);
            return true;
        }

        PdfPageClipPath clip = clipPath.Value;
        if (clip.Width <= 0D || clip.Height <= 0D || !TryFitClipToDrawing(clip, drawing.Width, drawing.Height, out clip)) return true;
        OfficeClipPath? officeClip = clip.ToOfficeClipPath(clip.X, clip.Y);
        if (officeClip == null) return false;
        var host = new OfficeDrawing(Math.Max(0.01D, officeClip.Width), Math.Max(0.01D, officeClip.Height));
        host.AddEffectDrawing(inner, transform.Then(OfficeTransform.Translate(-clip.X, -clip.Y)));
        drawing.AddClippedDrawing(host, clip.X, clip.Y, officeClip);
        return true;
    }

    private static bool TryAddClippedImagePlacement(OfficeDrawing drawing, PdfImagePlacement placement, PdfExtractedImage image, OfficeImageProjection projection, byte[] drawingBytes) {
        PdfPageClipPath? activeClipPath = placement.ClipPath;
        if (!activeClipPath.HasValue && projection.HasTransform) {
            (double left, double top, double right, double bottom) = projection.GetDestinationBounds();
            if (HasPositiveArea(left, top, right - left, bottom - top, drawing.Width, drawing.Height)) {
                return false;
            }

            if (!TryCreatePageClip(left, top, right, bottom, drawing.Width, drawing.Height, out PdfPageClipPath pageClip)) {
                return true;
            }

            activeClipPath = pageClip;
        }

        if (!activeClipPath.HasValue || (activeClipPath.Value.IsRectangle && !projection.HasTransform)) {
            // Plain axis-aligned rectangle clips are converted into source crops by TryCreateImageProjection.
            return false;
        }

        PdfPageClipPath clip = activeClipPath.Value;
        if (clip.Width <= 0D || clip.Height <= 0D) {
            return true;
        }

        if (!TryFitClipToDrawing(clip, drawing.Width, drawing.Height, out PdfPageClipPath drawingClip)) {
            return true;
        }

        clip = drawingClip;
        OfficeClipPath? clipPath = clip.ToOfficeClipPath(clip.X, clip.Y);
        if (clipPath == null) {
            return false;
        }

        drawing.AddClippedImageSharedWithInterpolation(drawingBytes, image.ContentType, projection, image.Interpolate, clip.X, clip.Y, clipPath, opacity: placement.AuthoredOpacity ?? 1D, softMasked: IsSoftMasked(image));
        return true;
    }

    private static bool TryCreatePageClip(double left, double top, double right, double bottom, double drawingWidth, double drawingHeight, out PdfPageClipPath clip) {
        double visibleLeft = Math.Max(0D, left);
        double visibleTop = Math.Max(0D, top);
        double visibleRight = Math.Min(drawingWidth, right);
        double visibleBottom = Math.Min(drawingHeight, bottom);
        double visibleWidth = visibleRight - visibleLeft;
        double visibleHeight = visibleBottom - visibleTop;
        if (visibleWidth <= 0D || visibleHeight <= 0D) {
            clip = default;
            return false;
        }

        clip = PdfPageClipPath.Rectangle(visibleLeft, visibleTop, visibleWidth, visibleHeight);
        return true;
    }

    private static bool TryFitClipToDrawing(PdfPageClipPath clip, double drawingWidth, double drawingHeight, out PdfPageClipPath drawingClip) {
        if (clip.X >= 0D &&
            clip.Y >= 0D &&
            clip.X + clip.Width <= drawingWidth &&
            clip.Y + clip.Height <= drawingHeight) {
            drawingClip = clip;
            return true;
        }

        PdfPageClipPath pageClip = PdfPageClipPath.Rectangle(0D, 0D, drawingWidth, drawingHeight);
        if (!IntersectClipBounds(clip, pageClip, out PdfPageClipPath intersection)) {
            drawingClip = default;
            return false;
        }

        drawingClip = clip.WithBounds(intersection);
        return true;
    }

    private static bool TryCreateImageProjection(
        PdfImagePlacement placement,
        double pageHeight,
        double drawingWidth,
        double drawingHeight,
        out OfficeImageProjection projection,
        bool allowAxisAlignedFallback = true) {
        bool isPlainAxisAligned = allowAxisAlignedFallback
            ? IsPlainAxisAlignedImagePlacement(placement)
            : IsExactlyPlainAxisAlignedImagePlacement(placement);
        if (!isPlainAxisAligned) {
            if (TryCreateTransformedImageProjection(placement, pageHeight, drawingWidth, drawingHeight, out projection, requireExactOrthogonality: !allowAxisAlignedFallback)) {
                return true;
            }
            if (!allowAxisAlignedFallback) return false;
        }

        double imageX = placement.X;
        double imageY = pageHeight - placement.Y - placement.Height;
        projection = default;

        if (placement.Width <= 0D || placement.Height <= 0D) {
            return false;
        }

        PdfPageClipPath? clip = placement.ClipPath;
        double imageRight = imageX + placement.Width;
        double imageBottom = imageY + placement.Height;
        double visibleLeft = Math.Max(imageX, 0D);
        double visibleTop = Math.Max(imageY, 0D);
        double visibleRight = Math.Min(imageRight, drawingWidth);
        double visibleBottom = Math.Min(imageBottom, drawingHeight);

        if (!clip.HasValue || !clip.Value.IsRectangle) {
            double pageVisibleWidth = visibleRight - visibleLeft;
            double pageVisibleHeight = visibleBottom - visibleTop;
            if (pageVisibleWidth <= 0D || pageVisibleHeight <= 0D) {
                return false;
            }

            bool isEffectivelyUncropped = allowAxisAlignedFallback
                ? NearlyEqual(visibleLeft, imageX) &&
                  NearlyEqual(visibleTop, imageY) &&
                  NearlyEqual(pageVisibleWidth, placement.Width) &&
                  NearlyEqual(pageVisibleHeight, placement.Height)
                : visibleLeft == imageX &&
                  visibleTop == imageY &&
                  pageVisibleWidth == placement.Width &&
                  pageVisibleHeight == placement.Height;
            if (isEffectivelyUncropped) {
                // Normalize sub-point producer rounding at the page boundary. Keeping
                // the original near-equal coordinates can place a valid full-page
                // image microscopically outside the Drawing contract.
                projection = new OfficeImageProjection(new OfficeImagePlacement(
                    visibleLeft,
                    visibleTop,
                    pageVisibleWidth,
                    pageVisibleHeight));
                return true;
            }

            var pageCrop = OfficeImageSourceCrop.FromClampedFractions(
                (visibleLeft - imageX) / placement.Width,
                (visibleTop - imageY) / placement.Height,
                (imageRight - visibleRight) / placement.Width,
                (imageBottom - visibleBottom) / placement.Height);
            projection = new OfficeImageProjection(new OfficeImagePlacement(visibleLeft, visibleTop, pageVisibleWidth, pageVisibleHeight), pageCrop);
            return true;
        }

        double clipLeft = clip.Value.X;
        double clipTop = clip.Value.Y;
        double clipRight = clipLeft + clip.Value.Width;
        double clipBottom = clipTop + clip.Value.Height;
        visibleLeft = Math.Max(visibleLeft, clipLeft);
        visibleTop = Math.Max(visibleTop, clipTop);
        visibleRight = Math.Min(visibleRight, clipRight);
        visibleBottom = Math.Min(visibleBottom, clipBottom);
        double visibleWidth = visibleRight - visibleLeft;
        double visibleHeight = visibleBottom - visibleTop;
        if (visibleWidth <= 0D || visibleHeight <= 0D ||
            !HasPositiveArea(visibleLeft, visibleTop, visibleWidth, visibleHeight, drawingWidth, drawingHeight)) {
            return false;
        }

        var crop = OfficeImageSourceCrop.FromClampedFractions(
            (visibleLeft - imageX) / placement.Width,
            (visibleTop - imageY) / placement.Height,
            (imageRight - visibleRight) / placement.Width,
            (imageBottom - visibleBottom) / placement.Height);
        projection = new OfficeImageProjection(new OfficeImagePlacement(visibleLeft, visibleTop, visibleWidth, visibleHeight), crop);
        return true;
    }

    private static bool IsPlainAxisAlignedImagePlacement(PdfImagePlacement placement) =>
        NearlyEqual(placement.B, 0D) &&
        NearlyEqual(placement.C, 0D) &&
        placement.A >= 0D &&
        placement.D >= 0D;

    private static bool IsExactlyPlainAxisAlignedImagePlacement(PdfImagePlacement placement) =>
        placement.B == 0D &&
        placement.C == 0D &&
        placement.A >= 0D &&
        placement.D >= 0D;

    private static bool TryCreateTransformedImageProjection(PdfImagePlacement placement, double pageHeight, double drawingWidth, double drawingHeight, out OfficeImageProjection projection, bool requireExactOrthogonality = false) {
        projection = default;
        double m11 = placement.A;
        double m12 = -placement.B;
        double m21 = -placement.C;
        double m22 = placement.D;
        double offsetX = placement.C + placement.E;
        double offsetY = pageHeight - placement.D - placement.F;
        double width = Math.Sqrt((m11 * m11) + (m12 * m12));
        double height = Math.Sqrt((m21 * m21) + (m22 * m22));
        if (width <= 0D || height <= 0D) {
            return false;
        }

        double dot = (m11 * m21) + (m12 * m22);
        // Producers write rotated image matrices with a few significant digits, so the axes of a
        // large image are orthogonal only relative to its size. An absolute tolerance would drop
        // such a rotation and paint the image's axis-aligned bounds instead.
        if (requireExactOrthogonality ? dot != 0D : Math.Abs(dot) > Math.Max(0.001D, RotatedImageTolerance * width * height)) {
            return false;
        }

        double rowTolerance = requireExactOrthogonality ? 0.001D : Math.Max(0.001D, RotatedImageTolerance * height);
        return TryCreateImageProjectionCandidate(m11, m12, m21, m22, offsetX, offsetY, width, height, flipHorizontal: false, flipVertical: false, drawingWidth, drawingHeight, rowTolerance, out projection) ||
               TryCreateImageProjectionCandidate(m11, m12, m21, m22, offsetX, offsetY, width, height, flipHorizontal: true, flipVertical: false, drawingWidth, drawingHeight, rowTolerance, out projection) ||
               TryCreateImageProjectionCandidate(m11, m12, m21, m22, offsetX, offsetY, width, height, flipHorizontal: false, flipVertical: true, drawingWidth, drawingHeight, rowTolerance, out projection) ||
               TryCreateImageProjectionCandidate(m11, m12, m21, m22, offsetX, offsetY, width, height, flipHorizontal: true, flipVertical: true, drawingWidth, drawingHeight, rowTolerance, out projection);
    }

    private const double RotatedImageTolerance = 0.0001D;

    private static bool TryCreateImageProjectionCandidate(
        double m11,
        double m12,
        double m21,
        double m22,
        double offsetX,
        double offsetY,
        double width,
        double height,
        bool flipHorizontal,
        bool flipVertical,
        double drawingWidth,
        double drawingHeight,
        double rowTolerance,
        out OfficeImageProjection projection) {
        projection = default;
        double columnSign = flipHorizontal ? -1D : 1D;
        double rowSign = flipVertical ? -1D : 1D;
        double cos = m11 / (columnSign * width);
        double sin = m12 / (columnSign * width);
        double baseColumnX = width * cos;
        double baseColumnY = width * sin;
        double baseRowX = -height * sin;
        double baseRowY = height * cos;
        if (Math.Abs(m21 - rowSign * baseRowX) > rowTolerance ||
            Math.Abs(m22 - rowSign * baseRowY) > rowTolerance) {
            return false;
        }

        double unflippedOffsetX = offsetX;
        double unflippedOffsetY = offsetY;
        if (flipHorizontal) {
            unflippedOffsetX -= baseColumnX;
            unflippedOffsetY -= baseColumnY;
        }

        if (flipVertical) {
            unflippedOffsetX -= baseRowX;
            unflippedOffsetY -= baseRowY;
        }

        double x = unflippedOffsetX - (width / 2D) + (cos * width / 2D) - (sin * height / 2D);
        double y = unflippedOffsetY - (height / 2D) + (sin * width / 2D) + (cos * height / 2D);
        if (!IsFinite(x) || !IsFinite(y)) {
            return false;
        }

        double rotationDegrees = Math.Atan2(sin, cos) * 180D / Math.PI;
        projection = new OfficeImageProjection(
            new OfficeImagePlacement(x, y, width, height),
            rotationDegrees: rotationDegrees,
            flipHorizontal: flipHorizontal,
            flipVertical: flipVertical);
        (double left, double top, double right, double bottom) = projection.GetDestinationBounds();
        return HasVisibleOverlap(left, top, right - left, bottom - top, drawingWidth, drawingHeight);
    }

    /// <summary>Finds the images of many placements without searching the whole list for each one.</summary>
    private sealed class ExtractedImageLookup {
        private readonly Dictionary<string, List<PdfExtractedImage>> _byName = new(StringComparer.Ordinal);

        internal ExtractedImageLookup(IReadOnlyList<PdfExtractedImage> images) {
            for (int i = 0; i < images.Count; i++) {
                if (!_byName.TryGetValue(images[i].ResourceName, out List<PdfExtractedImage>? named)) {
                    _byName.Add(images[i].ResourceName, named = new List<PdfExtractedImage>(1));
                }
                named.Add(images[i]);
            }
        }

        internal PdfExtractedImage? Find(PdfImagePlacement placement) =>
            _byName.TryGetValue(placement.ResourceName, out List<PdfExtractedImage>? named) ? FindImage(named, placement) : null;
    }

    private static PdfExtractedImage? FindImage(IReadOnlyList<PdfExtractedImage> images, PdfImagePlacement placement) {
        PdfDictionary? context = placement.EffectiveResources ?? placement.InlineImageResources;
        for (int i = 0; i < images.Count; i++) {
            PdfExtractedImage image = images[i];
            if (string.Equals(image.ResourceName, placement.ResourceName, StringComparison.Ordinal) &&
                image.ObjectNumber == placement.ObjectNumber &&
                image.DirectStreamIdentity == placement.DirectStreamIdentity &&
                (context is null || ReferenceEquals(image.ResourceContext, context)) &&
                (image.IsImageMask || image.HasAuthoredRenderingIntent || image.RenderingIntent == placement.RenderingIntent) &&
                (!image.IsImageMask || image.ImageMaskColor.Equals(placement.ImageMaskColor))) {
                return image;
            }
        }

        return null;
    }

    private PdfExtractedImage? GetImageForPlacement(
        PdfDictionary? fallbackResources,
        PdfImagePlacement placement,
        bool colorizeImageMasks,
        PageContentBudget? pageContentBudget = null, CancellationToken cancellationToken = default) {
        PdfDictionary? resourceContext = placement.EffectiveResources ?? placement.InlineImageResources ?? fallbackResources;
        return FindImage(
            GetImagesForResources(resourceContext, 0, new[] { placement }, colorizeImageMasks, pageContentBudget, cancellationToken: cancellationToken),
            placement);
    }

    private static bool HasPositiveArea(double x, double y, double width, double height, double maxWidth, double maxHeight) =>
        width > 0D &&
        height > 0D &&
        x >= 0D &&
        y >= 0D &&
        x + width <= maxWidth &&
        y + height <= maxHeight;

    private static bool HasVisibleOverlap(double x, double y, double width, double height, double maxWidth, double maxHeight) =>
        IsFinite(x) &&
        IsFinite(y) &&
        IsFinite(width) &&
        IsFinite(height) &&
        IsFinite(maxWidth) &&
        IsFinite(maxHeight) &&
        width > 0D &&
        height > 0D &&
        x < maxWidth &&
        y < maxHeight &&
        x + width > 0D &&
        y + height > 0D;

    private static double Clamp(double value, double min, double max) {
        if (value < min) {
            return min;
        }

        return value > max ? max : value;
    }

    private static bool NearlyEqual(double left, double right) => Math.Abs(left - right) <= 0.001D;

    private enum PdfPageDrawingElementKind {
        Primitive,
        Text,
        Image,
        Group
    }

    // Elements are references, so the page's lists sort and replay without copying. The large visual primitive is held
    // apart because most elements of a page are text.
    private sealed class PdfPageDrawingElement {
        private readonly System.Runtime.CompilerServices.StrongBox<PdfPageVisualPrimitive>? _primitive;

        private PdfPageDrawingElement(
            PdfPageDrawingElementKind kind,
            double paintOrder,
            int sequence,
            System.Runtime.CompilerServices.StrongBox<PdfPageVisualPrimitive>? primitive,
            PdfTextSpan? textSpan,
            PdfImagePlacement? imagePlacement,
            PdfExtractedImage? image,
            OfficeDrawing? groupDrawing,
            OfficeTransform groupTransform,
            PdfContentOrderKey? groupContentOrderKey,
            PdfPageDrawingEffect effect,
            OfficeClipPath? textClip = null) {
            Kind = kind;
            PaintOrder = paintOrder;
            Sequence = sequence;
            _primitive = primitive;
            TextSpan = textSpan;
            ImagePlacement = imagePlacement;
            Image = image;
            GroupDrawing = groupDrawing;
            GroupTransform = groupTransform;
            GroupContentOrderKey = groupContentOrderKey;
            Effect = effect;
            TextClip = textClip;
        }

        public static PdfPageDrawingElement FromPrimitive(PdfPageVisualPrimitive primitive, int sequence) =>
            new PdfPageDrawingElement(PdfPageDrawingElementKind.Primitive, primitive.PaintOrder, sequence, new(primitive), null, null, null, null, OfficeTransform.Identity, null, PdfPageDrawingEffect.Default);

        public static PdfPageDrawingElement FromText(PdfTextSpan textSpan, int sequence) =>
            new PdfPageDrawingElement(PdfPageDrawingElementKind.Text, textSpan.PaintOrder, sequence, null, textSpan, null, null, null, OfficeTransform.Identity, null, PdfPageDrawingEffect.Default);

        public static PdfPageDrawingElement FromImage(PdfImagePlacement imagePlacement, PdfExtractedImage image, int sequence) =>
            new PdfPageDrawingElement(PdfPageDrawingElementKind.Image, imagePlacement.PaintOrder, sequence, null, null, imagePlacement, image, null, OfficeTransform.Identity, null, PdfPageDrawingEffect.Default);

        public static PdfPageDrawingElement FromGroup(OfficeDrawing groupDrawing, double paintOrder, PdfContentOrderKey? contentOrderKey, int sequence) =>
            FromGroup(groupDrawing, OfficeTransform.Identity, paintOrder, contentOrderKey, sequence);

        public static PdfPageDrawingElement FromGroup(OfficeDrawing groupDrawing, OfficeTransform transform, double paintOrder, PdfContentOrderKey? contentOrderKey, int sequence) =>
            new PdfPageDrawingElement(PdfPageDrawingElementKind.Group, paintOrder, sequence, null, null, null, null, groupDrawing, transform, contentOrderKey, PdfPageDrawingEffect.Default);

        public PdfPageDrawingElementKind Kind { get; }

        public double PaintOrder { get; }

        public int Sequence { get; }

        /// <summary>The painted shape of a primitive element.</summary>
        public PdfPageVisualPrimitive Primitive => _primitive!.Value;

        public PdfTextSpan? TextSpan { get; }

        public PdfImagePlacement? ImagePlacement { get; }

        public PdfExtractedImage? Image { get; }

        public OfficeDrawing? GroupDrawing { get; }

        public OfficeTransform GroupTransform { get; }

        private PdfContentOrderKey? GroupContentOrderKey { get; }

        public PdfPageDrawingEffect Effect { get; }

        /// <summary>Glyph outlines, in page coordinates, that clip an element painted with an effect.</summary>
        public OfficeClipPath? TextClip { get; }

        internal PdfContentOrderKey? ContentOrderKey => Kind switch {
            PdfPageDrawingElementKind.Primitive => Primitive.ContentOrderKey,
            PdfPageDrawingElementKind.Text => TextSpan?.ContentOrderKey,
            PdfPageDrawingElementKind.Image => ImagePlacement?.ContentOrderKey,
            PdfPageDrawingElementKind.Group => GroupContentOrderKey,
            _ => null
        };

        public PdfPageDrawingElement WithEffect(PdfPageDrawingEffect effect) =>
            new PdfPageDrawingElement(Kind, PaintOrder, Sequence, _primitive, TextSpan, ImagePlacement, Image, GroupDrawing, GroupTransform, GroupContentOrderKey, effect, TextClip);

        public PdfPageDrawingElement WithTextClip(OfficeClipPath textClip) =>
            new PdfPageDrawingElement(Kind, PaintOrder, Sequence, _primitive, TextSpan, ImagePlacement, Image, GroupDrawing, GroupTransform, GroupContentOrderKey, Effect, textClip);
    }

}
