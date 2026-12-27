namespace OfficeIMO.Drawing;

/// <summary>
/// Dependency-light shaping provider for bounded Arabic joining and ligatures, bidirectional text,
/// font-directed Latin, Hebrew and Arabic mark positioning, and modern Devanagari in static TrueType fonts.
/// </summary>
/// <remarks>
/// The provider deliberately declines scripts and lookup types that require shaping beyond the
/// bounded managed core. Callers then retain their normal scalar fallback and diagnostics. This
/// keeps <see cref="IOfficeTextShapingProvider"/> as the single shaping contract used by Drawing and PDF.
/// </remarks>
public sealed partial class OfficeManagedTextShapingProvider : IOfficeTextShapingProvider, IOfficeDeterministicTextShapingProvider, IOfficeTextShapingProviderMetadata {
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<object, LatinFont> LatinFonts = new();
    /// <summary>Shared stateless provider instance.</summary>
    public static OfficeManagedTextShapingProvider Instance { get; } = new OfficeManagedTextShapingProvider();

    private OfficeManagedTextShapingProvider() {
    }

    /// <inheritdoc />
    public OfficeTextShapingBackend Backend => OfficeTextShapingBackend.Managed;

    /// <inheritdoc />
    public OfficeTextShapingResult? ShapeText(OfficeTextShapingRequest request) =>
        ShapeTextCore(request, allowDiagnosedFallback: false);

    /// <summary>Retains bounded joining and mark-cluster ordering after complete shaping is declined.</summary>
    /// <remarks>Consumers retain approximation diagnostics and must not record provider success.</remarks>
    /// <param name="request">The run that complete shaping declined.</param>
    /// <param name="includeSimpleJoining">Also shape joined letters without marks or required ligatures, where nothing is approximated but the font's own alternates.</param>
    internal OfficeTextShapingResult? ShapeDiagnosedFallback(OfficeTextShapingRequest request, bool includeSimpleJoining = false) {
        ArgumentNullException.ThrowIfNull(request);
        if (request.ApplyDefaultLatinLigatures ||
            !(includeSimpleJoining && OfficeTextElements.ContainsJoiningScript(request.Text)) &&
            !OfficeTextElements.ContainsCombiningMark(request.Text) &&
            !OfficeArabicTextShaper.RequiresLamAlefLigatureShaping(request.Text, request.FeatureSettings)) return null;
        return ShapeTextCore(request, allowDiagnosedFallback: true);
    }

    private OfficeTextShapingResult? ShapeTextCore(OfficeTextShapingRequest request, bool allowDiagnosedFallback) {
        ArgumentNullException.ThrowIfNull(request);
        if (OfficeTextElements.ContainsShapingRequiredScript(request.Text))
            return allowDiagnosedFallback ? null : ShapeTypography(request, out _, cacheProfile: true);
        bool controls = OfficeManagedTextShaper.ContainsNonPaintingControl(request.Text, request.CancellationToken);
        // A resolved slice contains original visible source, not a second set
        // of embedding directives for the provider to interpret again.
        if (request.ResolvedDirectionalRun && OfficeTextElements.ContainsBidiControl(request.Text)) return null;
        bool forcedDirection = RequiresResolvedTypography(request);
        if (forcedDirection && allowDiagnosedFallback) return null;
        if (!allowDiagnosedFallback && controls && !forcedDirection) {
            OfficeTextShapingResult? variable = ShapeNominalVariableControls(request);
            if (variable != null) return variable;
        }
        // Cursive attachment moves base glyphs, so only the typography route can shape a run
        // in a font that selects it; the token route below would silently drop it.
        bool cursive = !allowDiagnosedFallback && RequiresCursiveAttachment(request);
        // Emoji modifier and flag sequences are combined by the font's ccmp/liga lookups,
        // which only the complete typography route applies to non-Latin scalars.
        bool emojiSequence = !allowDiagnosedFallback && OfficeTextElements.ContainsEmojiModifierOrRegionalIndicator(request.Text);
        if (!allowDiagnosedFallback &&
            (forcedDirection || controls || cursive || emojiSequence || OfficeTextElements.ContainsJoiningScript(request.Text) || OfficeTextElements.ContainsCombiningMark(request.Text))) {
            OfficeTextShapingResult? typography = ShapeTypography(request, out bool fontDirected);
            if (typography != null) return typography;
            // A partial font-directed run cannot turn into an undiagnosed approximation.
            // The old length-preserving joining route remains useful for simple fonts.
            if (forcedDirection || controls || cursive || fontDirected || OfficeTextElements.ContainsCombiningMark(request.Text) ||
                OfficeArabicTextShaper.RequiresLamAlefLigatureShaping(request.Text, request.FeatureSettings)) return null;
        }
        // Legacy visual tokens omit default ignorables. Their useful diagnosed
        // approximation cannot claim a complete result that drops source controls.
        if (controls) return null;
        if (!TryShapeTokens(request, out IOfficeFontProgram font, out List<OfficeOpenTypeSubstitution.GlyphToken> tokens,
            out OfficeTextDirection resolvedDirection, allowDiagnosedFallback)) return null;
        // Pair kerning is a default OpenType feature; only an explicit kern=0 disables it.
        bool kerningEnabled = !request.FeatureSettings.TryGetValue("kern", out int kerningValue) || kerningValue != 0;
        var glyphIds = new int[tokens.Count];
        var scalars = new int[tokens.Count];
        for (int index = 0; index < tokens.Count; index++) {
            glyphIds[index] = tokens[index].GlyphId;
            scalars[index] = tokens[index].Scalar;
        }
        OfficeOpenTypeGlyphPositioning[] positioning = kerningEnabled
            ? PositionGlyphRun(font, glyphIds, scalars, request.CancellationToken)
            : new OfficeOpenTypeGlyphPositioning[tokens.Count];
        if (!allowDiagnosedFallback && kerningValue > 0 &&
            !CanRepresentExplicitKerning(font, tokens, request, positioning)) return null;
        if (tokens.Count == 0) return null;
        var glyphs = new OfficeShapedGlyph[tokens.Count];
        var advanceAdjustments = new int[tokens.Count];
        for (int index = 0; index < tokens.Count; index++) {
            OfficeOpenTypeSubstitution.GlyphToken token = tokens[index];
            request.CancellationToken.ThrowIfCancellationRequested();
            glyphs[index] = token.IsUnicodeContinuation
                ? OfficeShapedGlyph.CreateUnicodeContinuation(
                    token.GlyphId,
                    token.TextIndex,
                    positioning[index].XPlacement,
                    offsetY: 0)
                : OfficeShapedGlyph.CreatePositionedUsingNominalAdvance(
                    token.GlyphId,
                    token.UnicodeText,
                    token.TextIndex,
                    positioning[index].XPlacement,
                    offsetY: 0);
            advanceAdjustments[index] = positioning[index].XAdvance;
        }

        int[]? clusterStarts = tokens.Any(token => token.ClusterStart != token.TextIndex)
            ? tokens.Select(token => token.ClusterStart).ToArray() : null;
        return OfficeTextShapingResult.FromOwnedBuffers(glyphs, advanceAdjustments, resolvedDirection, clusterStarts);
    }

    private static IReadOnlyList<VisualTextElement> MapVisualElements(
        string logical,
        string contextual,
        OfficeTextDirection direction,
        System.Threading.CancellationToken cancellationToken,
        bool reorder = true) {
        var logicalElements = new List<VisualTextElement>();
        int logicalIndex = 0;
        foreach (string contextualElement in OfficeTextElements.Enumerate(contextual)) {
            cancellationToken.ThrowIfCancellationRequested();
            int length = contextualElement.Length;
            string logicalElement = logical.Substring(logicalIndex, Math.Min(length, logical.Length - logicalIndex));
            if (!IsBidiControlElement(logicalElement)) {
                logicalElements.Add(new VisualTextElement(contextualElement, logicalElement, logicalIndex));
            }
            logicalIndex += length;
        }

        if (!reorder) return logicalElements;
        return OfficeBidiTextResolver.ToVisualOrder(
            contextual,
            logicalElements,
            direction,
            cancellationToken,
            static element => element.WithVisualText(OfficeBidiTextResolver.MirrorText(element.VisualText)));
    }

    private static bool TryAddElementGlyphs(
        IOfficeFontProgram font,
        VisualTextElement element,
        List<OfficeOpenTypeSubstitution.GlyphToken> glyphs) {
        int visualIndex = 0;
        int logicalOffset = 0;
        while (visualIndex < element.VisualText.Length) {
            int visualScalar = ReadScalar(element.VisualText, ref visualIndex);
            int logicalStart = logicalOffset;
            int logicalScalar = ReadScalar(element.LogicalText, ref logicalOffset);
            if (!font.TryGetGlyphMetrics(visualScalar, out int glyphId, out _)) {
                return false;
            }

            string unicodeText = char.ConvertFromUtf32(logicalScalar);
            glyphs.Add(new OfficeOpenTypeSubstitution.GlyphToken(
                glyphId,
                unicodeText,
                element.LogicalIndex + logicalStart,
                logicalScalar));
        }

        return true;
    }

    private static OfficeOpenTypeGlyphPositioning[] PositionGlyphRun(
        IOfficeFontProgram font,
        IReadOnlyList<int> glyphIds,
        IReadOnlyList<int> scalars,
        System.Threading.CancellationToken cancellationToken) {
        if (font is OfficeTrueTypeFont trueType) return trueType.PositionGlyphRun(glyphIds, scalars, cancellationToken);
        if (font is OfficeOpenTypeCffFont cff) return cff.PositionGlyphRun(glyphIds, scalars, cancellationToken);
        return new OfficeOpenTypeGlyphPositioning[glyphIds.Count];
    }

    // An explicit positive kern request cannot claim success when active font
    // positioning differs from the legacy pair-only result. Default token and
    // measurement consumers retain their established positioning route.
    private static bool CanRepresentExplicitKerning(IOfficeFontProgram font,
        IReadOnlyList<OfficeOpenTypeSubstitution.GlyphToken> tokens, OfficeTextShapingRequest request,
        OfficeOpenTypeGlyphPositioning[] positioning) {
        if (!TryPositionTypography(font, tokens, request, out OfficeOpenTypeGlyphPositioning[] strict)
            || strict.Length != positioning.Length) return false;
        for (int index = 0; index < positioning.Length; index++) {
            request.CancellationToken.ThrowIfCancellationRequested();
            if (strict[index].XPlacement != positioning[index].XPlacement
                || strict[index].XAdvance != positioning[index].XAdvance
                || strict[index].YPlacement != 0 || strict[index].YAdvance != 0) return false;
        }
        return true;
    }

    private static bool IsBidiControlElement(string value) =>
        value.Length > 0 && OfficeTextElements.ContainsBidiControl(value);

    private static int ReadScalar(string text, ref int index) {
        char first = text[index++];
        return char.IsHighSurrogate(first) &&
               index < text.Length &&
               char.IsLowSurrogate(text[index])
            ? char.ConvertToUtf32(first, text[index++])
            : first;
    }

    private sealed class LatinFont {
        internal LatinFont(OfficeTextShapingRequest request) {
            Substitution = OfficeOpenTypeSubstitution.TryCreate(request.FontDataForShaping);
            Font = LoadShapingFont(request);
        }
        internal IOfficeFontProgram? Font { get; }
        internal OfficeOpenTypeSubstitution? Substitution { get; }
    }

    private readonly struct VisualTextElement {
        internal VisualTextElement(string visualText, string logicalText, int logicalIndex) {
            VisualText = visualText;
            LogicalText = logicalText;
            LogicalIndex = logicalIndex;
        }

        internal string VisualText { get; }
        internal string LogicalText { get; }
        internal int LogicalIndex { get; }

        internal VisualTextElement WithVisualText(string visualText) =>
            new VisualTextElement(visualText, LogicalText, LogicalIndex);
    }
}
