using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal static partial class PdfWriter {
    private static string EscapeText(string s) => PdfSyntaxEscaper.EscapeLiteralContent(s);

    private static string EncodeWinAnsiHex(string s) {
        var bytes = PdfWinAnsiEncoding.Encode(s);
        const string digits = "0123456789ABCDEF";
        var hex = new char[bytes.Length * 2];
        for (int i = 0; i < bytes.Length; i++) {
            hex[2 * i] = digits[bytes[i] >> 4];
            hex[2 * i + 1] = digits[bytes[i] & 0xF];
        }
        return new string(hex);
    }

    private static PdfTextShowCommand EncodeRichSegmentText(RichSeg segment, PdfCreateOptions options,
        byte[]? paragraphBidiLevels, int? paragraphLevel) {
        if (paragraphBidiLevels == null && segment.KerningCommand is { } cached) return cached;
        OfficeTextDirection direction = paragraphBidiLevels == null ? segment.TextDirection
            : paragraphLevel == 1 ? OfficeTextDirection.RightToLeft : OfficeTextDirection.LeftToRight;
        return EncodeTextShowCommand(segment.Text, segment.Font, segment.NamedFont, options, segment.FeatureSettings,
            direction, segment.FontMetricScale, segment.HorizontalTextScaling, preservesPaintedGlyphs: segment.PreservesPaintedGlyphs,
            paragraphBidiLevels: paragraphBidiLevels);
    }

    private static PdfTextShapingOptions CreateRenderingShapingOptions(PdfTrueTypeFontProgram fontProgram, string text,
        PdfCreateOptions options, OfficeTextFeatureSettings? featureSettings, OfficeTextDirection textDirection,
        bool preservesPaintedGlyphs, byte[]? paragraphBidiLevels) =>
        PdfTextShapingOptions.ForRendering(
            fontProgram.FontName,
            options.TextShapingModeFor(text),
            options.TextShapingProviderSnapshot,
            options.RecordProviderShapedTextRunDelegate,
            options.EffectiveTextShapingLanguage,
            featureSettings,
            textDirection, preservesPaintedGlyphs, paragraphBidiLevels);

    // Text from the font's plain-text tables has nothing to report, so it is encoded without being analysed or remembered.
    private static bool TryEncodePlainText(string text, PdfTrueTypeFontProgram font, PdfCreateOptions options,
        OfficeTextFeatureSettings? featureSettings, OfficeTextDirection textDirection, bool preservesPaintedGlyphs, byte[]? paragraphBidiLevels,
        double fontMetricScale, out PdfTextShowCommand? command) {
        command = null;
        if (preservesPaintedGlyphs || paragraphBidiLevels != null || !UsesPlainText(options, featureSettings)) return false;
        if (options.TextShapingModeSnapshot != PdfTextShapingMode.OpenTypeLigatures) {
            if (textDirection != OfficeTextDirection.Auto || !font.TryGetPlainTextCodes(text, options.TextShapingModeSnapshot, out PdfPlainText plain, out int[] codes)) return false;
            StringBuilder hex = PdfGlyphRun.RentHexBuilder(text.Length * 4);
            int advance = 0;
            foreach (char character in text) {
                PdfGlyphRun.AppendGlyphHex(hex, codes[character - ' ']);
                advance += plain.GetWidth(character);
            }
            command = new PdfTextShowCommand(PdfGlyphRun.ReturnHexBuilder(hex), null, null, advanceWidth1000: advance, glyphCount: text.Length);
            return true;
        }
        if (!font.TryShapePlainText(text, CreateRenderingShapingOptions(font, text, options, featureSettings, textDirection,
                preservesPaintedGlyphs, paragraphBidiLevels), out PdfGlyphRun run)) return false;
        command = font.ToTextShowCommand(text, run, fontMetricScale);
        return true;
    }

    private static PdfTextShowCommand EncodeTextShowCommand(string text, PdfStandardFont font, PdfCreateOptions? options,
        OfficeTextFeatureSettings? featureSettings = null,
        OfficeTextDirection textDirection = OfficeTextDirection.Auto, double fontMetricScale = 1D, double layoutHorizontalScaling = 100D,
        bool preservesPaintedGlyphs = false, bool requireGlyphClusters = false, byte[]? paragraphBidiLevels = null) {
        string sourceText = text;
        text = WithoutOptionalBreaks(text);
        options?.BeginTextShapingAttempt();
        featureSettings = options?.ResolveTextFeatureSettings(featureSettings) ?? featureSettings;
        if (!preservesPaintedGlyphs) ReportMissingFontFeatures(text, font, null, options, featureSettings);
        if (options != null && !requireGlyphClusters &&
            options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? plainFont) && plainFont != null &&
            TryEncodePlainText(text, plainFont, options, featureSettings, textDirection, preservesPaintedGlyphs, paragraphBidiLevels,
                fontMetricScale, out PdfTextShowCommand? plain)) return plain!;
        // A word repeats many times in a document. Once its cached run has passed this document's check, later
        // occurrences reuse the run and its command without checking or shaping the text again.
        if (options != null && !requireGlyphClusters && !options.UseFontUnitTextLayout &&
            options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? verifiedProgram) && verifiedProgram != null &&
            (!options.HasDiagnosticsReport ||
             options.IsCleanDiagnosedText(text, verifiedProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false)) &&
            verifiedProgram.TryShapeVerifiedText(text, CreateRenderingShapingOptions(verifiedProgram, text, options, featureSettings,
                textDirection, preservesPaintedGlyphs, paragraphBidiLevels), options, font, out PdfGlyphRun verifiedRun)) {
            // A repeated word shows the same command, so a document builds it once per font.
            if (options.TryGetShowCommand(verifiedRun, font, fontMetricScale, out PdfTextShowCommand? shown)) return shown!;
            PdfTextShowCommand created = verifiedProgram.ToTextShowCommand(text, verifiedRun, fontMetricScale);
            options.RememberShowCommand(verifiedRun, font, created);
            return created;
        }
        PdfTextEncodingDiagnostic? diagnostic = RestoreOptionalBreakDiagnosticIndex(sourceText, GetFirstTextEncodingDiagnostic(text, font, options, featureSettings, textDirection, preservesPaintedGlyphs));
        if (diagnostic != null) {
            throw CreateTextEncodingException(diagnostic, nameof(text));
        }

        if (options != null &&
            options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? fontProgram) &&
            fontProgram != null) {
            // Text this font has already encoded without findings adds nothing to the report.
            bool diagnose = options.HasDiagnosticsReport &&
                !options.IsCleanDiagnosedText(text, fontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
            IReadOnlyList<PdfTextShapingDiagnostic> shapingDiagnostics = diagnose && !preservesPaintedGlyphs
                ? PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, fontProgram, featureSettings: featureSettings)
                : Array.Empty<PdfTextShapingDiagnostic>();
            if (diagnose) {
                IReadOnlyList<PdfTextEncodingDiagnostic> encodingDiagnostics = PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, fontProgram,
                    shapingOptions: PdfTextDiagnostics.ForEncodingDiagnostics(options, fontProgram.FontName,
                        featureSettings: featureSettings, direction: textDirection, preservesPaintedGlyphs: preservesPaintedGlyphs));
                options.AddTextDiagnostics(encodingDiagnostics);
                if (encodingDiagnostics.Count == 0 && shapingDiagnostics.Count == 0) {
                    options.RecordCleanDiagnosedText(text, fontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
                }
            }
            PdfTextShapingOptions renderOptions = CreateRenderingShapingOptions(fontProgram, text, options, featureSettings,
                textDirection, preservesPaintedGlyphs, paragraphBidiLevels);
            renderOptions = renderOptions.ForText(text, fontProgram.SharedIdentity, fontProgram.FontDataForInspection);
            if (!requireGlyphClusters && !options.UseFontUnitTextLayout && !fontProgram.HasTracking && !fontProgram.HasPaintedColorArt && renderOptions.ShapingProvider == null && renderOptions.FeatureSettings.IsDefault && renderOptions.Direction == OfficeTextDirection.Auto && renderOptions.ShapingMode != PdfTextShapingMode.OpenTypeLigatures && !OfficeUnicodeBidi.ContainsRightToLeft(text)) {
                // The external shaper will not engage, and scalar shaping never positions glyphs, so emit
                // the hex show-string directly without materializing a per-run PdfGlyphRun.
                string glyphHex = PdfUnicodeScalarTextShaper.EncodeGlyphHex(text, fontProgram, renderOptions, out string? actualText, out int advanceWidth1000);
                options.AddTextShapingDiagnostics(shapingDiagnostics, text, fontProgram.FontName, isOpenTypeCff: false);
                return new PdfTextShowCommand(glyphHex, null, actualText, advanceWidth1000: advanceWidth1000, glyphCount: glyphHex.Length / 4);
            }

            PdfGlyphRun glyphRun = fontProgram.ShapeText(text, renderOptions);
            // This text passed the check above, so its cached run can skip it next time. Only runs the glyph-run
            // cache can hold are remembered; a longer run is never looked up again.
            if (PdfShortTextCache<PdfGlyphRun>.IsEligible(text, renderOptions))
                options.RememberVerifiedGlyphRun(glyphRun, font);
            options.AddTextShapingDiagnostics(shapingDiagnostics, text, fontProgram.FontName, isOpenTypeCff: false);
            PdfTextShowCommand command = fontProgram.ToTextShowCommand(text, glyphRun, fontMetricScale);
            return options.UseFontUnitTextLayout ? command.SetFontUnitLayoutAdvance(
                fontProgram.MeasureFontUnitAdvanceWidth1000(glyphRun, layoutHorizontalScaling)) : command;
        }

        if (options != null &&
            options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
            cffFontProgram != null) {
            // Text this font has already encoded without findings adds nothing to the report.
            bool diagnose = options.HasDiagnosticsReport &&
                !options.IsCleanDiagnosedText(text, cffFontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
            IReadOnlyList<PdfTextShapingDiagnostic> shapingDiagnostics = diagnose && !preservesPaintedGlyphs
                ? PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, cffFontProgram, featureSettings: featureSettings)
                : Array.Empty<PdfTextShapingDiagnostic>();
            if (diagnose) {
                IReadOnlyList<PdfTextEncodingDiagnostic> encodingDiagnostics = PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, cffFontProgram,
                    shapingOptions: PdfTextDiagnostics.ForEncodingDiagnostics(options, cffFontProgram.FontName,
                        featureSettings: featureSettings, direction: textDirection, preservesPaintedGlyphs: preservesPaintedGlyphs));
                options.AddTextDiagnostics(encodingDiagnostics);
                if (encodingDiagnostics.Count == 0 && shapingDiagnostics.Count == 0) {
                    options.RecordCleanDiagnosedText(text, cffFontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
                }
            }
            PdfGlyphRun glyphRun = cffFontProgram.ShapeText(text, PdfTextShapingOptions.ForRendering(
                cffFontProgram.FontName,
                options.TextShapingModeFor(text),
                options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate,
                options.EffectiveTextShapingLanguage,
                featureSettings,
                textDirection, preservesPaintedGlyphs, paragraphBidiLevels));
            options.AddTextShapingDiagnostics(shapingDiagnostics, text, cffFontProgram.FontName, isOpenTypeCff: true);
            PdfTextShowCommand command = cffFontProgram.ToTextShowCommand(glyphRun);
            return options.UseFontUnitTextLayout ? command.SetFontUnitLayoutAdvance(
                cffFontProgram.MeasureFontUnitAdvanceWidth1000(glyphRun, layoutHorizontalScaling)) : command;
        }

        if (options?.HasDiagnosticsReport == true) {
            options.AddTextShapingDiagnostics(PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text), text, deferProviderCoverable: false);
            // Only a diagnostics report keeps these; without one the scan and its list were discarded.
            options.AddTextDiagnostics(PdfTextDiagnostics.AnalyzeWinAnsiText(text));
        }

        string visual = paragraphBidiLevels == null ? text : OrderWinAnsiText(text, paragraphBidiLevels);
        int kerningTotal = 0;
        int[]? kerning = options != null && IsKerningEnabled(featureSettings)
            ? GetStandardFontKerning(visual, font, out kerningTotal) : null;
        return new PdfTextShowCommand(EncodeWinAnsiHex(visual), actualText: visual == text ? null : text,
            advanceWidth1000: EstimateSimpleTextWidth(visual, font, 1000) + kerningTotal,
            wordSpaceCount: CountSpaces(visual), simpleFontKerning: kerning);
    }

    private static string OrderWinAnsiText(string text, byte[] levels) {
        // WinAnsi is single-byte and cannot encode combining clusters. Its character count
        // is the scalar count on this path, after the encoder's coverage check.
        if (levels.Length != text.Length) throw new InvalidDataException("A WinAnsi slice must retain its character bidi levels.");
        int[] order = OfficeUnicodeBidi.ReorderItems(Array.ConvertAll(levels, static level => (int)level));
        var visual = new char[order.Length];
        for (int index = 0; index < order.Length; index++) {
            int logical = order[index];
            visual[index] = (levels[logical] & 1) != 0 ? OfficeBidiMirroring.Mirror(text[logical]) : text[logical];
        }
        return new string(visual);
    }

    private static int CountSpaces(string text) {
        int count = 0;
        foreach (char character in text) if (character == ' ') count++;
        return count;
    }

    // Kerning is a default font feature; only an explicit kern=0 disables it.
    private static bool IsKerningEnabled(OfficeTextFeatureSettings? featureSettings) =>
        featureSettings == null || !featureSettings.TryGetValue("kern", out int kerning) || kerning != 0;

    // Standard-font AFM pair kerning, aligned to the single-byte WinAnsi codes of the text.
    private static int[]? GetStandardFontKerning(string text, PdfStandardFont font, out int total) {
        total = 0;
        int[]? kerning = null;
        for (int index = 0; index + 1 < text.Length; index++) {
            int value = PdfStandardFontWidths.GetKerning1000(font, text[index], text[index + 1]);
            if (value == 0) continue;
            if (kerning == null) kerning = new int[text.Length];
            kerning[index] = value;
            total += value;
        }
        return kerning;
    }

    private static double GetStandardFontKerningWidth(string? text, PdfStandardFont font, double fontSize) {
        if (string.IsNullOrEmpty(text)) return 0D;
        GetStandardFontKerning(text!, font, out int total);
        return total * fontSize / 1000D;
    }

    private static PdfTextShowCommand EncodeActualTextAnchor(PdfStandardFont font, PdfCreateOptions options, int count = 1) {
        // The invisible carrier owns the caller's semantic bounds, not shaped paint.
        PdfTextShowCommand command = EncodeTextShowCommand(new string(' ', count), font, options, preservesPaintedGlyphs: true);
        return command.ActualText == null ? command
            : new PdfTextShowCommand(command.GlyphHex, command.PositionedGlyphs, tracking: command.Tracking,
                advanceWidth1000: command.AdvanceWidth1000, wordSpaceCount: command.WordSpaceCount,
                unitsPerEm: command.UnitsPerEm, trackingBoundaries: command.TrackingBoundaries,
                negativeTracking: command.NegativeTracking, fontMetricScale: command.FontMetricScale, glyphCount: command.GlyphCount);
    }

    private static PdfTextShowCommand EncodeTextShowCommand(
        string text,
        PdfStandardFont fallbackFont,
        PdfNamedFontFace? namedFont,
        PdfCreateOptions? options,
        OfficeTextFeatureSettings? featureSettings = null,
        OfficeTextDirection textDirection = OfficeTextDirection.Auto, double fontMetricScale = 1D, double layoutHorizontalScaling = 100D,
        bool preservesPaintedGlyphs = false, bool requireGlyphClusters = false, byte[]? paragraphBidiLevels = null) {
        string sourceText = text;
        text = WithoutOptionalBreaks(text);
        options?.BeginTextShapingAttempt();
        featureSettings = options?.ResolveTextFeatureSettings(featureSettings) ?? featureSettings;
        if (!preservesPaintedGlyphs && namedFont.HasValue) ReportMissingFontFeatures(text, fallbackFont, namedFont, options, featureSettings);
        if (namedFont.HasValue &&
            options != null &&
            options.TryGetNamedFontProgram(namedFont.Value, out PdfTrueTypeFontProgram? fontProgram) &&
            fontProgram != null) {
            if (!requireGlyphClusters && TryEncodePlainText(text, fontProgram, options, featureSettings, textDirection, preservesPaintedGlyphs,
                paragraphBidiLevels, fontMetricScale, out PdfTextShowCommand? plain)) return plain!;
            // Text this font has already encoded without findings neither fails nor adds to the report.
            bool knownClean = options.HasDiagnosticsReport &&
                options.IsCleanDiagnosedText(text, fontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
            if (!knownClean) {
                IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = RestoreOptionalBreakDiagnosticIndices(sourceText, PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, fontProgram,
                        shapingOptions: PdfTextDiagnostics.ForEncodingDiagnostics(options, fontProgram.FontName,
                            featureSettings: featureSettings, direction: textDirection, preservesPaintedGlyphs: preservesPaintedGlyphs)));
                options.AddTextDiagnostics(diagnostics);
                if (diagnostics.Count > 0) {
                    throw CreateTextEncodingException(diagnostics[0], nameof(text));
                }
            }

            IReadOnlyList<PdfTextShapingDiagnostic> shapingDiagnostics = options.HasDiagnosticsReport && !knownClean && !preservesPaintedGlyphs
                ? PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, fontProgram, featureSettings: featureSettings)
                : Array.Empty<PdfTextShapingDiagnostic>();
            if (options.HasDiagnosticsReport && !knownClean && shapingDiagnostics.Count == 0) {
                options.RecordCleanDiagnosedText(text, fontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
            }
            PdfTextShapingOptions renderOptions = PdfTextShapingOptions.ForRendering(
                fontProgram.FontName,
                options.TextShapingModeFor(text),
                options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate,
                options.EffectiveTextShapingLanguage,
                featureSettings,
                textDirection, preservesPaintedGlyphs, paragraphBidiLevels);
            renderOptions = renderOptions.ForText(text, fontProgram.SharedIdentity, fontProgram.FontDataForInspection);
            if (!requireGlyphClusters && !options.UseFontUnitTextLayout && !fontProgram.HasTracking && !fontProgram.HasPaintedColorArt && renderOptions.ShapingProvider == null && renderOptions.FeatureSettings.IsDefault && renderOptions.Direction == OfficeTextDirection.Auto && renderOptions.ShapingMode != PdfTextShapingMode.OpenTypeLigatures && !OfficeUnicodeBidi.ContainsRightToLeft(text)) {
                // The external shaper will not engage, and scalar shaping never positions glyphs, so emit
                // the hex show-string directly without materializing a per-run PdfGlyphRun.
                string glyphHex = PdfUnicodeScalarTextShaper.EncodeGlyphHex(text, fontProgram, renderOptions, out string? actualText, out int advanceWidth1000);
                options.AddTextShapingDiagnostics(shapingDiagnostics, text, fontProgram.FontName, isOpenTypeCff: false);
                return new PdfTextShowCommand(glyphHex, null, actualText, advanceWidth1000: advanceWidth1000, glyphCount: glyphHex.Length / 4);
            }

            PdfGlyphRun glyphRun = fontProgram.ShapeText(text, renderOptions);
            options.AddTextShapingDiagnostics(shapingDiagnostics, text, fontProgram.FontName, isOpenTypeCff: false);
            PdfTextShowCommand command = fontProgram.ToTextShowCommand(text, glyphRun, fontMetricScale);
            return options.UseFontUnitTextLayout ? command.SetFontUnitLayoutAdvance(
                fontProgram.MeasureFontUnitAdvanceWidth1000(glyphRun, layoutHorizontalScaling)) : command;
        }

        if (namedFont.HasValue &&
            options != null &&
            options.TryGetNamedOpenTypeCffFontProgram(namedFont.Value, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
            cffFontProgram != null) {
            // Text this font has already encoded without findings neither fails nor adds to the report.
            bool knownClean = options.HasDiagnosticsReport &&
                options.IsCleanDiagnosedText(text, cffFontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
            if (!knownClean) {
                IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = RestoreOptionalBreakDiagnosticIndices(sourceText, PdfTextDiagnostics.AnalyzeEmbeddedFontText(text, cffFontProgram,
                        shapingOptions: PdfTextDiagnostics.ForEncodingDiagnostics(options, cffFontProgram.FontName,
                            featureSettings: featureSettings, direction: textDirection, preservesPaintedGlyphs: preservesPaintedGlyphs)));
                options.AddTextDiagnostics(diagnostics);
                if (diagnostics.Count > 0) {
                    throw CreateTextEncodingException(diagnostics[0], nameof(text));
                }
            }

            IReadOnlyList<PdfTextShapingDiagnostic> shapingDiagnostics = options.HasDiagnosticsReport && !knownClean && !preservesPaintedGlyphs
                ? PdfTextDiagnostics.AnalyzeAdvancedTextLayout(text, cffFontProgram, featureSettings: featureSettings)
                : Array.Empty<PdfTextShapingDiagnostic>();
            if (options.HasDiagnosticsReport && !knownClean && shapingDiagnostics.Count == 0) {
                options.RecordCleanDiagnosedText(text, cffFontProgram, featureSettings, textDirection, preservesPaintedGlyphs, measuring: false);
            }
            PdfGlyphRun glyphRun = cffFontProgram.ShapeText(text, PdfTextShapingOptions.ForRendering(
                cffFontProgram.FontName,
                options.TextShapingModeFor(text),
                options.TextShapingProviderSnapshot,
                options.RecordProviderShapedTextRunDelegate,
                options.EffectiveTextShapingLanguage,
                featureSettings,
                textDirection, preservesPaintedGlyphs, paragraphBidiLevels));
            options.AddTextShapingDiagnostics(shapingDiagnostics, text, cffFontProgram.FontName, isOpenTypeCff: true);
            PdfTextShowCommand command = cffFontProgram.ToTextShowCommand(glyphRun);
            return options.UseFontUnitTextLayout ? command.SetFontUnitLayoutAdvance(
                cffFontProgram.MeasureFontUnitAdvanceWidth1000(glyphRun, layoutHorizontalScaling)) : command;
        }

        return EncodeTextShowCommand(sourceText, fallbackFont, options, featureSettings, textDirection, fontMetricScale, layoutHorizontalScaling,
            preservesPaintedGlyphs, requireGlyphClusters, paragraphBidiLevels);
    }

    // Asked for features are compared with the font that draws the text, so inherited styles and fallback fonts count.
    private static void ReportMissingFontFeatures(string text, PdfStandardFont font, PdfNamedFontFace? namedFont, PdfCreateOptions? options,
        OfficeTextFeatureSettings? featureSettings) {
        if (options is not { HasDiagnosticsReport: true, ReportsMissingFontFeatures: true } || featureSettings == null ||
            !OfficeOpenTypeSubstitution.SelectsOptionalFeature(featureSettings) || string.IsNullOrWhiteSpace(text)) return;
        PdfTrueTypeFontProgram? trueType;
        PdfOpenTypeCffFontProgram? cff = null;
        if (namedFont.HasValue) {
            if (!options.TryGetNamedFontProgram(namedFont.Value, out trueType) || trueType == null)
                options.TryGetNamedOpenTypeCffFontProgram(namedFont.Value, out cff);
            // Without a program the text is drawn with the standard font, which is checked there.
            if (trueType == null && cff == null) return;
        } else if (!options.TryGetEmbeddedStandardFontProgram(font, out trueType) || trueType == null) {
            options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out cff);
        }
        PdfOpenTypeFontInfo? info = PdfTextDiagnostics.GetLayoutInfo(trueType, cff);
        string fontName = trueType?.FontName ?? cff?.FontName ?? font.ToString();
        foreach (System.Collections.Generic.KeyValuePair<string, int> feature in featureSettings.Features) {
            if (feature.Value <= 0 || OfficeOpenTypeSubstitution.IsUsualFeature(feature.Key) || info != null &&
                (info.GlyphSubstitutionFeatureTags.Contains(feature.Key) || info.GlyphPositioningFeatureTags.Contains(feature.Key))) continue;
            options.ReportMissingFontFeature(feature.Key, fontName);
        }
    }

    // The usual run has no diagnostics; the remapping (and its closure) is made only when one needs it.
    internal static IReadOnlyList<PdfTextEncodingDiagnostic> RestoreOptionalBreakDiagnosticIndices(string source, IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics) =>
        diagnostics.Count == 0 || !source.Any(IsOptionalBreak) ? diagnostics
            : RestoreEachOptionalBreakDiagnosticIndex(source, diagnostics);

    private static PdfTextEncodingDiagnostic[] RestoreEachOptionalBreakDiagnosticIndex(string source, IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics) =>
        diagnostics.Select(diagnostic => RestoreOptionalBreakDiagnosticIndex(source, diagnostic)!).ToArray();

    // Glyph indices use normalized text; diagnostics describe the caller's original UTF-16 text.
    private static PdfTextEncodingDiagnostic? RestoreOptionalBreakDiagnosticIndex(string source, PdfTextEncodingDiagnostic? diagnostic) {
        if (diagnostic == null || !source.Any(IsOptionalBreak)) return diagnostic;
        int normalizedIndex = 0;
        int sourceIndex = 0;
        while (sourceIndex < source.Length) {
            if (!IsOptionalBreak(source[sourceIndex])) {
                if (normalizedIndex == diagnostic.Index) break;
                normalizedIndex++;
            }
            sourceIndex++;
        }
        return diagnostic.WithIndex(sourceIndex);
    }

    private static PdfTextEncodingDiagnostic? GetFirstTextEncodingDiagnostic(string text, PdfStandardFont font, PdfCreateOptions? options, OfficeTextFeatureSettings? featureSettings, OfficeTextDirection direction, bool preservesPaintedGlyphs) {
        System.Collections.Generic.IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics = options == null
            ? PdfTextDiagnostics.AnalyzeWinAnsiText(text, "generated text")
            : PdfTextDiagnostics.AnalyzeGeneratedEncoding(text, options, font, "generated text", featureSettings, direction, preservesPaintedGlyphs);

        return diagnostics.Count == 0 ? null : diagnostics[0];
    }

    private static ArgumentException CreateTextEncodingException(PdfTextEncodingDiagnostic diagnostic, string paramName) {
        var exception = new ArgumentException(diagnostic.Message, paramName);
        exception.Data["code"] = diagnostic.Code;
        exception.Data["source"] = diagnostic.Source;
        exception.Data["index"] = diagnostic.Index;
        exception.Data["codePoint"] = diagnostic.CodePoint;
        exception.Data["text"] = diagnostic.Text;
        exception.Data["isControlCharacter"] = diagnostic.IsControlCharacter;
        if (!string.IsNullOrWhiteSpace(diagnostic.Location)) {
            exception.Data["location"] = diagnostic.Location;
        }

        if (!string.IsNullOrWhiteSpace(diagnostic.Encoding)) {
            exception.Data["encoding"] = diagnostic.Encoding;
        }

        if (!string.IsNullOrWhiteSpace(diagnostic.Remediation)) {
            exception.Data["remediation"] = diagnostic.Remediation;
        }

        return exception;
    }

    private static int GetScalarUtf16Length(string text, int index) {
        if (index < 0 || index >= text.Length) {
            throw new ArgumentOutOfRangeException(nameof(index), "Text scalar index must be inside the string.");
        }

        return char.IsHighSurrogate(text[index]) &&
            index + 1 < text.Length &&
            char.IsLowSurrogate(text[index + 1])
                ? 2
                : 1;
    }

    private static int ReadScalar(string text, ref int index) {
        char ch = text[index++];
        if (char.IsHighSurrogate(ch) && index < text.Length && char.IsLowSurrogate(text[index])) {
            return char.ConvertToUtf32(ch, text[index++]);
        }

        return ch;
    }
}
