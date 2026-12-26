using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfExternalTextShaper {
    internal static bool TryShapeText(string text, PdfTrueTypeFontProgram font, PdfTextShapingOptions options, out PdfGlyphRun glyphRun) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(font, nameof(font));
        if (options.ReportControlCharacters && HasLiteralDiagnosticControl(text, options.SkipLayoutControls)) {
            glyphRun = null!;
            return false;
        }
        if (options.PreservesPaintedGlyphs) {
            glyphRun = null!;
            return false;
        }

        bool automaticLatin = UsesDefaultLatinShaping(text, options);
        if (automaticLatin && options.ParagraphBidiLevels == null && options.FeatureSettings.IsDefault && !RequiresCompleteDefaultLatinShaping(text)) return TryShapeDefaultLatinText(
            text, font.FontName, font.FontDataForInspection, false, font.UnitsPerEm, font.GlyphCount,
            font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null, options, out glyphRun,
            options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
        IOfficeTextShapingProvider? provider = options.ShapingProvider;
        // The script path applies bidi, joining and selected OpenType profiles, preserving default
        // ligatures in its Latin segments.
        bool automaticScript = provider == null && RequiresManagedScriptShaping(text, options);
        if (provider == null && (automaticLatin || !options.FeatureSettings.IsDefault || options.Direction != OfficeTextDirection.Auto ||
            automaticScript)) provider = OfficeManagedTextShapingProvider.Instance;
        if (provider == null) {
            glyphRun = null!;
            return false;
        }

        OfficeTextShapingResult? result = provider.ShapeText(new OfficeTextShapingRequest(
            text,
            font.FontName,
            font.FontDataForInspection,
            isOpenTypeCff: false,
            font.UnitsPerEm,
            automaticLatin ? options.Direction : options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
            options.Language,
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            featureSettings: automaticScript && options.FeatureSettings.IsDefault ? AutomaticScriptFeatures : options.FeatureSettings,
            applyDefaultLatinLigatures: automaticLatin, paragraphBidiLevels: options.ParagraphBidiLevels));
        // Fonts whose substitutions the managed engine cannot apply in full still get joining and ordering.
        if (result == null && automaticScript && options.FeatureSettings.IsDefault) result = provider.ShapeText(new OfficeTextShapingRequest(
            text, font.FontName, font.FontDataForInspection, isOpenTypeCff: false, font.UnitsPerEm,
            options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
            options.Language, default, fontCollectionIndex: null, variationCoordinates: null, cloneFontData: false, paragraphBidiLevels: options.ParagraphBidiLevels));

        if (result == null && automaticScript && CanUseDiagnosedLatinFallback(text, options) &&
            TryShapeDefaultLatinText(text, font.FontName, font.FontDataForInspection, false, font.UnitsPerEm,
                font.GlyphCount, font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null,
                options, out glyphRun, options.RecordGlyphUsage ? font.RecordClusterGlyphText : null,
                recordAsShaped: false)) return true;

        if (result == null && options.ParagraphBidiLevels == null && (automaticScript || automaticLatin && OfficeTextElements.ContainsCombiningMark(text) ||
            ReferenceEquals(options.ShapingProvider, OfficeManagedTextShapingProvider.Instance) &&
            (OfficeTextElements.ContainsRightToLeft(text) || OfficeTextElements.ContainsJoiningScript(text)
                || OfficeTextElements.ContainsCombiningMark(text)))) {
            OfficeTextShapingResult? fallback = ShapeDiagnosedFallback(text, font.FontName,
                font.FontDataForInspection, isOpenTypeCff: false, font.UnitsPerEm, options, automaticScript);
            if (fallback != null) {
                glyphRun = BuildGlyphRun(text, fallback, font.GlyphCount, font.UnitsPerEm, font.GetGlyphWidth1000,
                    options.RecordGlyphUsage ? font.RecordGlyphUsage : null, includeActualText: true,
                    preserveSourceShapingResult: false, options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
                return true;
            }
        }

        if (result == null && options.ShapingProvider != null && options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures) {
            if (options.RetainPresentationForms && options.FeatureSettings.IsDefault &&
                options.ParagraphBidiLevels == null && !RequiresCompleteDefaultLatinShaping(text))
                return TryShapeDefaultLatinText(text, font.FontName, font.FontDataForInspection, false, font.UnitsPerEm,
                    font.GlyphCount, font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null,
                    options, out glyphRun, options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
            automaticLatin = true;
            result = OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
                text, font.FontName, font.FontDataForInspection, isOpenTypeCff: false, font.UnitsPerEm,
                automaticLatin ? options.Direction : options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
                options.Language, default, fontCollectionIndex: null, variationCoordinates: null,
                cloneFontData: false, featureSettings: options.FeatureSettings, applyDefaultLatinLigatures: true, paragraphBidiLevels: options.ParagraphBidiLevels));
        }

        if (result == null) {
            if (TryRejectUnretainedDefaultControls(text, automaticLatin ||
                options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures &&
                ReferenceEquals(provider, OfficeManagedTextShapingProvider.Instance), options, out glyphRun)) return true;
            glyphRun = null!;
            return false;
        }

        glyphRun = BuildGlyphRun(text, result, font.GlyphCount, font.UnitsPerEm, font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null,
            includeActualText: options.ParagraphBidiLevels != null || !automaticLatin || result.Direction is not (OfficeTextDirection.LeftToRight or OfficeTextDirection.Auto) || OfficeManagedTextShaper.RequiresComplexLayout(text) || RequiresCompleteDefaultLatinShaping(text),
            recordClusterText: options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
        options.ProviderShapedTextRecorder?.Invoke(text, font.FontName, false, automaticLatin && !RequiresCompleteDefaultLatinShaping(text));
        return true;
    }

    internal static bool TryShapeText(string text, PdfOpenTypeCffFontProgram font, PdfTextShapingOptions options, out PdfGlyphRun glyphRun) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(font, nameof(font));
        if (options.ReportControlCharacters && HasLiteralDiagnosticControl(text, options.SkipLayoutControls)) {
            glyphRun = null!;
            return false;
        }
        if (options.PreservesPaintedGlyphs) {
            glyphRun = null!;
            return false;
        }

        bool automaticLatin = UsesDefaultLatinShaping(text, options);
        if (automaticLatin && options.ParagraphBidiLevels == null && options.FeatureSettings.IsDefault && !RequiresCompleteDefaultLatinShaping(text)) return TryShapeDefaultLatinText(
            text, font.FontName, font.FontDataForInspection, true, font.UnitsPerEm, font.GlyphCount,
            font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null, options, out glyphRun,
            options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
        IOfficeTextShapingProvider? provider = options.ShapingProvider;
        // The script path applies bidi, joining and selected OpenType profiles, preserving default
        // ligatures in its Latin segments.
        bool automaticScript = provider == null && RequiresManagedScriptShaping(text, options);
        if (provider == null && (automaticLatin || !options.FeatureSettings.IsDefault || options.Direction != OfficeTextDirection.Auto ||
            automaticScript)) provider = OfficeManagedTextShapingProvider.Instance;
        if (provider == null) {
            glyphRun = null!;
            return false;
        }

        OfficeTextShapingResult? result = provider.ShapeText(new OfficeTextShapingRequest(
            text,
            font.FontName,
            font.FontDataForInspection,
            isOpenTypeCff: true,
            font.UnitsPerEm,
            automaticLatin ? options.Direction : options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
            options.Language,
            default,
            fontCollectionIndex: null,
            variationCoordinates: null,
            cloneFontData: false,
            featureSettings: automaticScript && options.FeatureSettings.IsDefault ? AutomaticScriptFeatures : options.FeatureSettings,
            applyDefaultLatinLigatures: automaticLatin, paragraphBidiLevels: options.ParagraphBidiLevels));
        // Fonts whose substitutions the managed engine cannot apply in full still get joining and ordering.
        if (result == null && automaticScript && options.FeatureSettings.IsDefault) result = provider.ShapeText(new OfficeTextShapingRequest(
            text, font.FontName, font.FontDataForInspection, isOpenTypeCff: true, font.UnitsPerEm,
            options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
            options.Language, default, fontCollectionIndex: null, variationCoordinates: null, cloneFontData: false, paragraphBidiLevels: options.ParagraphBidiLevels));

        if (result == null && automaticScript && CanUseDiagnosedLatinFallback(text, options) &&
            TryShapeDefaultLatinText(text, font.FontName, font.FontDataForInspection, true, font.UnitsPerEm,
                font.GlyphCount, font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null,
                options, out glyphRun, options.RecordGlyphUsage ? font.RecordClusterGlyphText : null,
                recordAsShaped: false)) return true;

        if (result == null && options.ParagraphBidiLevels == null && (automaticScript || automaticLatin && OfficeTextElements.ContainsCombiningMark(text) ||
            ReferenceEquals(options.ShapingProvider, OfficeManagedTextShapingProvider.Instance) &&
            (OfficeTextElements.ContainsRightToLeft(text) || OfficeTextElements.ContainsJoiningScript(text)
                || OfficeTextElements.ContainsCombiningMark(text)))) {
            OfficeTextShapingResult? fallback = ShapeDiagnosedFallback(text, font.FontName,
                font.FontDataForInspection, isOpenTypeCff: true, font.UnitsPerEm, options, automaticScript);
            if (fallback != null) {
                glyphRun = BuildGlyphRun(text, fallback, font.GlyphCount, font.UnitsPerEm, font.GetGlyphWidth1000,
                    options.RecordGlyphUsage ? font.RecordGlyphUsage : null, includeActualText: true,
                    preserveSourceShapingResult: false, options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
                return true;
            }
        }

        if (result == null && options.ShapingProvider != null && options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures) {
            if (options.RetainPresentationForms && options.FeatureSettings.IsDefault &&
                options.ParagraphBidiLevels == null && !RequiresCompleteDefaultLatinShaping(text))
                return TryShapeDefaultLatinText(text, font.FontName, font.FontDataForInspection, true, font.UnitsPerEm,
                    font.GlyphCount, font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null,
                    options, out glyphRun, options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
            automaticLatin = true;
            result = OfficeManagedTextShapingProvider.Instance.ShapeText(new OfficeTextShapingRequest(
                text, font.FontName, font.FontDataForInspection, isOpenTypeCff: true, font.UnitsPerEm,
                automaticLatin ? options.Direction : options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
                options.Language, default, fontCollectionIndex: null, variationCoordinates: null,
                cloneFontData: false, featureSettings: options.FeatureSettings, applyDefaultLatinLigatures: true, paragraphBidiLevels: options.ParagraphBidiLevels));
        }

        if (result == null) {
            if (TryRejectUnretainedDefaultControls(text, automaticLatin ||
                options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures &&
                ReferenceEquals(provider, OfficeManagedTextShapingProvider.Instance), options, out glyphRun)) return true;
            glyphRun = null!;
            return false;
        }

        glyphRun = BuildGlyphRun(text, result, font.GlyphCount, font.UnitsPerEm, font.GetGlyphWidth1000, options.RecordGlyphUsage ? font.RecordGlyphUsage : null,
            includeActualText: options.ParagraphBidiLevels != null || !automaticLatin || result.Direction is not (OfficeTextDirection.LeftToRight or OfficeTextDirection.Auto) || OfficeManagedTextShaper.RequiresComplexLayout(text) || RequiresCompleteDefaultLatinShaping(text),
            recordClusterText: options.RecordGlyphUsage ? font.RecordClusterGlyphText : null);
        options.ProviderShapedTextRecorder?.Invoke(text, font.FontName, true, automaticLatin && !RequiresCompleteDefaultLatinShaping(text));
        return true;
    }

    // A font without the required script profile can still substitute neighboring
    // Latin letters. Preserve the diagnostic for the unshaped script.
    private static bool CanUseDiagnosedLatinFallback(string text, PdfTextShapingOptions options) =>
        options.FeatureSettings.Features.Keys.All(tag => tag is "kern" or "liga" or "clig" or "rlig") &&
        options.Direction is OfficeTextDirection.Auto or OfficeTextDirection.LeftToRight &&
        OfficeTextElements.ContainsShapingRequiredScript(text) &&
        !ContainsRightToLeftCharacter(text) && !OfficeTextElements.ContainsJoiningScript(text) &&
        !RequiresCompleteDefaultLatinShaping(text);

    // The token shortcut predates complete normalization, attachment and blank-control
    // admission. Keep ordinary Latin on it; these runs use the canonical public result.
    // Emoji modifier and flag sequences need the font's ccmp ligatures as well.
    internal static bool RequiresCompleteDefaultLatinShaping(string text) =>
        OfficeTextElements.ContainsCombiningMark(text)
        || OfficeManagedTextShaper.ContainsNonPaintingControl(text, default)
        || OfficeTextElements.ContainsEmojiModifierOrRegionalIndicator(text);

    private static bool TryRejectUnretainedDefaultControls(string text, bool managedDefaultAttempt,
        PdfTextShapingOptions options, out PdfGlyphRun glyphRun) {
        glyphRun = null!;
        if (!managedDefaultAttempt || !OfficeManagedTextShaper.ContainsNonPaintingControl(text, default)) return false;
        if (options.ThrowOnMissingGlyph)
            throw new ArgumentException("Default OpenType shaping could not retain non-painting controls with verified blank glyphs and complete source.", nameof(text));
        var diagnostics = new List<PdfTextEncodingDiagnostic>();
        for (int index = 0; index < text.Length;) {
            int start = index;
            int scalar = char.IsSurrogatePair(text, index) ? char.ConvertToUtf32(text[index], text[index + 1]) : text[index];
            index += scalar > 0xFFFF ? 2 : 1;
            if (!OfficeManagedTextShaper.IsNonPaintingControl(scalar)) continue;
            diagnostics.Add(new PdfTextEncodingDiagnostic(options.Source, start,
                "U+" + scalar.ToString(scalar > 0xFFFF ? "X6" : "X4", System.Globalization.CultureInfo.InvariantCulture),
                char.ConvertFromUtf32(scalar), isControlCharacter: false,
                "bounded OpenType shaping for font '" + options.FontName + "'",
                "Non-painting controls require verified blank glyphs and complete source retention."));
        }
        // This unpaintable diagnostic result never records glyph usage or provider
        // success. Rendering uses the exception above instead of scalar fallthrough.
        glyphRun = new PdfGlyphRun(Array.Empty<PdfGlyphInfo>(), diagnostics);
        return true;
    }

    private static bool HasLiteralDiagnosticControl(string text, bool skipLayoutControls) {
        foreach (char character in text) {
            if (skipLayoutControls && character is '\n' or '\r' or '\t') continue;
            if (character < ' ' || character == '\u007F') return true;
        }
        return false;
    }

    // Default ligatures stay on for Latin segments in automatic script shaping.
    private static readonly OfficeTextFeatureSettings AutomaticScriptFeatures = OfficeTextFeatureSettings.Default.With("liga", 1);

    internal static bool RequiresManagedScriptShaping(string text, PdfTextShapingOptions options) =>
        options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures &&
        (ContainsRightToLeftCharacter(text) || OfficeTextElements.ContainsJoiningScript(text)
            || OfficeTextElements.ContainsShapingRequiredScript(text));

    // Right-to-left letters and marks, not invisible directional controls such as U+200F.
    internal static bool ContainsRightToLeftCharacter(string text) {
        for (int index = 0; index < text.Length; index++) {
            int scalar = char.IsSurrogatePair(text, index) ? char.ConvertToUtf32(text[index], text[++index]) : text[index];
            if (OfficeUnicodeTextData.GetBidiClass(scalar) is OfficeBidiClass.R or OfficeBidiClass.AL &&
                System.Globalization.CharUnicodeInfo.GetUnicodeCategory(char.ConvertFromUtf32(scalar), 0) != System.Globalization.UnicodeCategory.Format) return true;
        }
        return false;
    }

    // Selecting our managed provider must not replace default Latin ligatures
    // with nominal glyphs when an explicit feature (such as kerning) is present.
    // Other providers retain ownership of their substitutions and positioning.
    private static bool UsesDefaultLatinShaping(string text, PdfTextShapingOptions options) =>
        options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures &&
        (options.ShapingProvider == null && !RequiresManagedScriptShaping(text, options) ||
         ReferenceEquals(options.ShapingProvider, OfficeManagedTextShapingProvider.Instance) &&
         (options.Direction == OfficeTextDirection.Auto || options.Direction == OfficeTextDirection.LeftToRight) &&
         !OfficeManagedTextShaper.RequiresComplexLayout(text));

    // Preserve Core's bounded joining, mark-cluster ordering and original Unicode
    // after it declines complete coverage, including non-joining marks whose cmap
    // entries alias the same glyph. Pure Latin keeps its automatic-Latin GSUB retry.
    private static OfficeTextShapingResult? ShapeDiagnosedFallback(string text, string fontName,
        byte[] fontData, bool isOpenTypeCff, int unitsPerEm, PdfTextShapingOptions options, bool automaticScript) {
        var features = automaticScript && options.FeatureSettings.IsDefault
            ? AutomaticScriptFeatures : options.FeatureSettings;
        OfficeTextShapingResult? fallback = Shape(features);
        return fallback ?? (automaticScript && options.FeatureSettings.IsDefault
            ? Shape(OfficeTextFeatureSettings.Default) : null);

        OfficeTextShapingResult? Shape(OfficeTextFeatureSettings featureSettings) =>
            OfficeManagedTextShapingProvider.Instance.ShapeDiagnosedFallback(new OfficeTextShapingRequest(
                text, fontName, fontData, isOpenTypeCff, unitsPerEm,
                options.Direction == OfficeTextDirection.Auto ? OfficeTextElements.ResolveBaseDirection(text) : options.Direction,
                options.Language, default, fontCollectionIndex: null, variationCoordinates: null,
                cloneFontData: false, featureSettings: featureSettings));
    }

    private static PdfGlyphRun BuildGlyphRun(
        string text,
        OfficeTextShapingResult result,
        int glyphCount,
        int unitsPerEm,
        Func<int, int> getGlyphWidth1000,
        Action<int, string>? recordGlyphUsage,
        bool includeActualText,
        bool preserveSourceShapingResult = true,
        Action<int, string>? recordClusterText = null) {
        if (result.Glyphs.Count == 0) {
            throw new ArgumentException("PDF text shaping provider returned no glyphs for non-null text.", nameof(result));
        }

        var glyphs = new List<PdfGlyphInfo>(result.Glyphs.Count);
        bool hasCompleteVerticalAdvances = result.Direction == OfficeTextDirection.TopToBottom;
        foreach (OfficeShapedGlyph shapedGlyph in result.Glyphs) {
            if (shapedGlyph.GlyphId <= 0 || shapedGlyph.GlyphId >= glyphCount) {
                throw new ArgumentException("PDF text shaping provider returned glyph id " + shapedGlyph.GlyphId.ToString(System.Globalization.CultureInfo.InvariantCulture) + ", which is outside the embedded font glyph range.", nameof(result));
            }

            if (shapedGlyph.TextIndex < 0 || shapedGlyph.TextIndex > text.Length) {
                throw new ArgumentException("PDF text shaping provider returned a text index outside the source text.", nameof(result));
            }

            int nominalWidth1000 = getGlyphWidth1000(shapedGlyph.GlyphId);
            int advanceWidth1000 = shapedGlyph.AdvanceWidth.HasValue
                ? ScaleToPdfUnits(shapedGlyph.AdvanceWidth.Value, unitsPerEm)
                : nominalWidth1000;
            advanceWidth1000 = checked(advanceWidth1000 + ScaleToPdfUnits(result.GetAdvanceAdjustment(glyphs.Count), unitsPerEm));
            int advanceHeight1000 = shapedGlyph.AdvanceHeight.HasValue
                ? ScaleToPdfUnits(shapedGlyph.AdvanceHeight.Value, unitsPerEm)
                : 0;
            hasCompleteVerticalAdvances &= shapedGlyph.AdvanceHeight.HasValue;
            int offsetX1000 = ScaleToPdfUnits(shapedGlyph.OffsetX, unitsPerEm);
            int offsetY1000 = ScaleToPdfUnits(shapedGlyph.OffsetY, unitsPerEm);
            recordGlyphUsage?.Invoke(shapedGlyph.GlyphId, shapedGlyph.UnicodeText);
            glyphs.Add(new PdfGlyphInfo(
                shapedGlyph.GlyphId,
                shapedGlyph.UnicodeText,
                shapedGlyph.TextIndex,
                nominalWidth1000,
                advanceWidth1000,
                advanceHeight1000,
                offsetX1000,
                offsetY1000, result.GetLogicalClusterStart(glyphs.Count)));
        }
        if (recordClusterText != null) PdfGlyphClusters.ReportClusterText(glyphs, recordClusterText);

        // Automatic Latin runs retain logical clusters in ToUnicode. Avoid broad ActualText
        // scopes so partial redaction can preserve neighboring scalar and ligature glyphs.
        // A purely right-to-left run in exact reverse cluster order is what conforming readers
        // reorder themselves; a run-wide ActualText would make them reverse it a second time.
        if (includeActualText && result.Direction == OfficeTextDirection.RightToLeft && IsReversedLogicalRun(text, glyphs)) includeActualText = false;
        return new PdfGlyphRun(glyphs, Array.Empty<PdfTextEncodingDiagnostic>(), actualText: includeActualText ? text : null,
            result.Direction, hasCompleteVerticalAdvances, preserveSourceShapingResult ? result : null,
            preserveGlyphUnicode: !includeActualText) {
            // Core's diagnosed fallback uses nominal advances plus these design-unit pair
            // adjustments. Keep font-unit layout precise without implying provider coverage.
            DesignAdvanceAdjustments = preserveSourceShapingResult ? null
                : Enumerable.Range(0, result.Glyphs.Count).Select(result.GetAdvanceAdjustment).ToArray()
        };
    }

    internal static bool IsReversedLogicalRun(string text, IReadOnlyList<PdfGlyphInfo> glyphs) {
        int expectedEnd = text.Length;
        foreach (PdfGlyphInfo glyph in glyphs) {
            if (string.IsNullOrEmpty(glyph.UnicodeText)) continue;
            int start = glyph.TextIndex;
            if (start + glyph.UnicodeText.Length != expectedEnd ||
                string.CompareOrdinal(text, start, glyph.UnicodeText, 0, glyph.UnicodeText.Length) != 0) return false;
            expectedEnd = start;
        }
        if (expectedEnd != 0) return false;
        int[] scalars = OfficeUnicodeBidi.ToScalars(text, out _);
        foreach (int scalar in scalars) {
            if (OfficeUnicodeTextData.GetBidiClass(scalar) is OfficeBidiClass.L or OfficeBidiClass.EN or OfficeBidiClass.AN or
                OfficeBidiClass.LRE or OfficeBidiClass.RLE or OfficeBidiClass.LRO or OfficeBidiClass.RLO or OfficeBidiClass.PDF or
                OfficeBidiClass.LRI or OfficeBidiClass.RLI or OfficeBidiClass.FSI or OfficeBidiClass.PDI) return false;
        }
        return true;
    }

    internal static int ScaleToPdfUnits(int value, int unitsPerEm) =>
        checked((int)Math.Round(value * 1000D / unitsPerEm, MidpointRounding.AwayFromZero));
}
