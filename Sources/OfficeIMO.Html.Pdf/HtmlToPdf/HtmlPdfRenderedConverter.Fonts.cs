using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Html.Pdf;

internal static partial class HtmlPdfRenderedConverter {
    private static void ApplyLibraryDefaultFontEmbedding(HtmlPdfExportOptions options, PdfCore.PdfCreateOptions fonts) {
        if (options.FlowPlacement != null) {
            // The text ends up in a document that chooses its own default fonts.
            fonts.ApplyDefaultFontEmbedding();
            return;
        }
        if (options.ResourcePolicy.AllowSystemFontEmbedding) fonts.ApplyDefaultFontEmbedding(standardMetrics: true);
        else fonts.EmbedDefaultFonts = false;
    }

    private static void RegisterExplicitCssFontFamily(PdfCore.PdfCreateOptions options, PdfCore.PdfEmbeddedFontFamily family) {
        // The compatibility slot is the default face. CSS resolves the supplied
        // family by name before considering coverage from other named families.
        if (!options.TryResolveNamedFontFace(OfficeFontFamilyParser.Quote(family.FamilyName),
                bold: false, italic: false, out _, allowSubstitution: false)) {
            options.TryRegisterNamedFontFamily(family);
        }
    }

    private static Func<string, OfficeFontInfo, OfficeFontFaceDescriptor, HtmlTextFaceMetrics?>? CreateFallbackTextFaceMetrics(
        HtmlPdfExportOptions options,
        PdfCore.PdfCreateOptions measurementOptions) {
        bool useInstalledFonts = options.ResourcePolicy.AllowSystemFontEmbedding
            && options.ResourcePolicy.AllowDocumentFontEmbedding;
        return ReuseTextMeasurement<HtmlTextFaceMetrics>(options, measurementOptions, (text, font, descriptor) => {
            string family = ResolvePdfFontFamilyForText(font.FamilyName, text, font.IsBold,
                font.IsItalic, descriptor, useInstalledFonts, measurementOptions);
            return ResolveNamedFaceMetrics(measurementOptions, family, text, font.Size,
                font.IsBold, font.IsItalic, allowStyleFallback: true)
                ?? ResolveStandardFaceMetrics(measurementOptions, family, text, font.Size, font.IsBold, font.IsItalic);
        });
    }

    private static Func<string, OfficeFontInfo, OfficeFontFaceDescriptor, double?> CreateFallbackTextMeasurement(
        HtmlPdfExportOptions options,
        PdfCore.PdfCreateOptions measurementOptions) {
        bool useInstalledFonts = options.ResourcePolicy.AllowSystemFontEmbedding
            && options.ResourcePolicy.AllowDocumentFontEmbedding;
        var attemptedFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int loadedFamilies = 0;
        return ReuseTextMeasurement<double>(options, measurementOptions, (text, font, descriptor) => {
            string measuredFamily = font.FamilyName;
            bool familyResolved = false;
            if (useInstalledFonts && font.FamilyName.Length > 0
                && HtmlRenderCssValues.TrySplitTopLevelCommas(
                    font.FamilyName, MaximumCssFontFamilyCandidates, out _)) {
                IReadOnlyList<string> families = EnumerateBoundedSystemFamilies(font.FamilyName);
                int previouslyLoadedFamilies = loadedFamilies;
                // Without a match the search below would only repeat these answers, unless a face was
                // registered on the way or a name reads differently once it is quoted.
                familyResolved = true;
                foreach (string familyName in families) {
                    if (NeedsNumericSystemFace(descriptor)
                        && TryRegisterSystemFace(measurementOptions, familyName, text, descriptor,
                            ref loadedFamilies, attemptedFamilies, out string? selectedFamily)
                        && NamedFontCoversText(measurementOptions, selectedFamily!, text,
                            font.IsBold, font.IsItalic)) {
                        measuredFamily = selectedFamily!;
                        familyResolved = false;
                        break;
                    }
                    bool literalName = IsLiteralFamilyName(familyName);
                    familyResolved &= literalName;
                    if (!measurementOptions.HasNamedFontFamily(familyName)
                        && loadedFamilies < MaximumLoadedSystemFontFamilies
                        && attemptedFamilies.Count < MaximumSystemFontFamilyCandidates
                        && familyName.Length <= 256
                        && attemptedFamilies.Add(familyName)
                        && PdfCore.PdfEmbeddedFontFamily.TryFromSystem(
                            familyName, out PdfCore.PdfEmbeddedFontFamily? family)
                        && family != null
                        && measurementOptions.TryRegisterNamedFontFamily(family)) {
                        loadedFamilies++;
                    }
                    if (NamedFontCoversTextWithStyleFallback(measurementOptions, familyName, text,
                            font.IsBold, font.IsItalic)) {
                        measuredFamily = literalName ? OfficeFontFamilyParser.Quote(familyName) : familyName;
                        familyResolved = literalName;
                        previouslyLoadedFamilies = loadedFamilies;
                        break;
                    }
                }
                familyResolved &= loadedFamilies == previouslyLoadedFamilies;
            }
            if (!familyResolved) {
                measuredFamily = ResolvePdfFontFamilyForText(measuredFamily, text, font.IsBold,
                    font.IsItalic, descriptor, allowInstalledFaces: false, measurementOptions);
            }
            double? styledWidth = MeasureNamedFaceStyledText(measurementOptions,
                measuredFamily, text, font.Size, font.IsBold, font.IsItalic);
            if (styledWidth.HasValue) return styledWidth.Value;
            return PdfCore.PdfWriter.MeasurePositionedText(
                new PdfCore.PdfTextRun(text, bold: font.IsBold, italic: font.IsItalic,
                    fontSize: global::OfficeIMO.OfficeLength.Points(font.Size), standardFont: MapStandardFont(measuredFamily), fontFamily: measuredFamily),
                measurementOptions);
        });
    }

    /// <summary>Whether a parsed family name reads as the same single name when it is used as a list again.</summary>
    private static bool IsLiteralFamilyName(string familyName) {
        // The font lookup also reads a semicolon as a separator, which the CSS list does not.
        if (familyName.IndexOf(';') >= 0) return false;
        IReadOnlyList<string> parsed = EnumerateBoundedSystemFamilies(familyName);
        return parsed.Count > 0 && string.Equals(parsed[0], familyName, StringComparison.Ordinal);
    }

    private static bool NeedsNumericSystemFace(OfficeFontFaceDescriptor descriptor) =>
        descriptor.Weight != (descriptor.Weight >= 600 ? 700 : 400)
        || descriptor.StretchPercent != 100D
        || descriptor.Slant == OfficeFontSlant.Oblique;

    private static bool TryRegisterSystemFace(
        PdfCore.PdfCreateOptions options,
        string familyName,
        string text,
        OfficeFontFaceDescriptor descriptor,
        ref int loadedFamilies,
        ISet<string> attemptedFamilies,
        out string? selectedFamily) {
        selectedFamily = null;
        if (familyName.Length > 256
            || !PdfCore.PdfEmbeddedFontFamily.TryResolveSystemFace(
                familyName, descriptor, text, out PdfCore.PdfEmbeddedFontFamily? face)
            || face == null) return false;
        selectedFamily = face.FamilyName;
        if (options.HasNamedFontFamily(selectedFamily)) return true;
        if (loadedFamilies >= MaximumLoadedSystemFontFamilies
            || attemptedFamilies.Count >= MaximumSystemFontFamilyCandidates
            || !attemptedFamilies.Add(selectedFamily)) return false;
        if (!options.TryRegisterNamedFontFamily(face)) return false;
        loadedFamilies++;
        return true;
    }

    private static string ResolvePdfFontFamilyForText(
        string familyNames,
        string text,
        bool bold,
        bool italic,
        OfficeFontFaceDescriptor descriptor,
        bool allowInstalledFaces,
        PdfCore.PdfCreateOptions options) {
        if (allowInstalledFaces && NeedsNumericSystemFace(descriptor)) {
            foreach (string familyName in EnumerateBoundedSystemFamilies(familyNames)) {
                if (PdfCore.PdfEmbeddedFontFamily.TryResolveSystemFace(
                        familyName, descriptor, text, out PdfCore.PdfEmbeddedFontFamily? face)
                    && face != null
                    && NamedFontCoversText(options, OfficeFontFamilyParser.Quote(face.FamilyName), text, bold, italic)) {
                    return OfficeFontFamilyParser.Quote(face.FamilyName);
                }
            }
        }
        foreach (string familyName in EnumerateBoundedSystemFamilies(familyNames)) {
            string request = OfficeFontFamilyParser.Quote(familyName);
            if (NamedFontCoversTextWithStyleFallback(options, request, text, bold, italic)) return request;
        }
        return familyNames;
    }

    private static bool NamedFontCoversText(
        PdfCore.PdfCreateOptions options,
        string familyName,
        string text,
        bool bold,
        bool italic) =>
        ResolveNamedFontProgram(options, familyName, bold, italic) is object program && FontProgramCoversText(program, text);

    private static object? ResolveNamedFontProgram(PdfCore.PdfCreateOptions options, string familyName, bool bold, bool italic) {
        if (!options.TryResolveNamedFontFace(familyName, bold, italic, out PdfCore.PdfNamedFontFace face)) return null;
        if (options.TryGetNamedFontProgram(face, out PdfCore.PdfTrueTypeFontProgram? trueType) && trueType != null) return trueType;
        return options.TryGetNamedOpenTypeCffFontProgram(face, out PdfCore.PdfOpenTypeCffFontProgram? cff) ? cff : null;
    }

    private static bool FontProgramCoversText(object program, string text) {
        // One character is answered from the font's character map faster than from the memo.
        // Faces with bitmap color glyphs need the full analysis, which the memo is worth keeping for.
        if (text.Length <= 2 && program is not PdfCore.PdfTrueTypeFontProgram { HasBitmapColorGlyphs: true }) return Analyze(program, text);
        return CoverageMemo.Covers(program, text, Analyze);

        static bool Analyze(object program, string text) => program is PdfCore.PdfTrueTypeFontProgram trueType
            ? PdfCore.PdfTextDiagnostics.CoversEmbeddedFontText(text, trueType)
            : PdfCore.PdfTextDiagnostics.CoversEmbeddedFontText(text, (PdfCore.PdfOpenTypeCffFontProgram)program);
    }

    /// <summary>
    /// Family resolution, style planning and painting ask whether the same program covers the
    /// same run several times. The answer depends only on the immutable program and the text,
    /// and diagnostic analysis records no glyph usage, so it is remembered per program.
    /// </summary>
    private sealed class CoverageMemo {
        private const int MaxEntries = 8192;
        private const int MaxTextLength = 1024;
        private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<object, CoverageMemo> Memos = new();
        private readonly Dictionary<string, bool> _answers = new(StringComparer.Ordinal);

        internal static bool Covers(object program, string text, Func<object, string, bool> analyze) {
            if (text.Length > MaxTextLength) return analyze(program, text);
            CoverageMemo memo = Memos.GetValue(program, static _ => new CoverageMemo());
            lock (memo._answers) {
                if (memo._answers.TryGetValue(text, out bool known)) return known;
            }
            bool covered = analyze(program, text);
            lock (memo._answers) {
                // Keep answering from a fresh generation once a large document fills the memo.
                if (memo._answers.Count >= MaxEntries) memo._answers.Clear();
                memo._answers[text] = covered;
            }
            return covered;
        }
    }

    private static PdfCore.PdfStandardFont MapFont(
        string familyName,
        string text,
        OfficeFontFaceDescriptor descriptor,
        RegisteredWebFonts webFonts) {
        IReadOnlyList<OfficeFontFallbackRun> planned = webFonts.Faces.PlanFallbackRuns(text, familyName, descriptor);
        if (planned.Count == 1
            && string.Equals(planned[0].Text, text, StringComparison.Ordinal)
            && webFonts.Slots.TryGetValue(planned[0].FamilyName, out PdfCore.PdfStandardFont embedded)) {
            return embedded;
        }

        return MapStandardFont(familyName);
    }

    private static PdfCore.PdfStandardFont MapStandardFont(string familyName) {
        return PdfCore.PdfStandardFontMapper.TryMapFontFamily(familyName, out PdfCore.PdfStandardFont font)
            ? font
            : PdfCore.PdfStandardFont.Helvetica;
    }

    private static RegisteredWebFonts RegisterWebFonts(
        PdfCore.PdfCreateOptions pdfOptions,
        HtmlRenderDocument rendered,
        HtmlDiagnosticReport diagnostics,
        int maxOutlinedTextCharactersPerRun,
        int maxOutlinedTextPathCommands,
        IOfficeTextShapingProvider? textShapingProvider,
        string? textShapingLanguage,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeFontFaceCollection faces = rendered.Fonts;
        var byFamily = faces.Faces
            .Where(face => face.CanEmbedAsStaticPdfFont)
            .GroupBy(face => face.ResourceFamilyName, StringComparer.OrdinalIgnoreCase)
            .ToDictionary(group => group.Key, group => group.ToList(), StringComparer.OrdinalIgnoreCase);
        var mappings = new Dictionary<string, PdfCore.PdfStandardFont>(StringComparer.OrdinalIgnoreCase);
        var outlineBudget = new OutlinedTextBudget(
            maxOutlinedTextCharactersPerRun,
            maxOutlinedTextPathCommands);
        if (byFamily.Count == 0) return new RegisteredWebFonts(
            mappings,
            faces,
            pdfOptions,
            diagnostics,
            outlineBudget,
            textShapingProvider,
            textShapingLanguage);

        var orderedFamilies = new List<string>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string familyNames in EnumerateUsedWebFontFamilyLists(
                     rendered.Pages.SelectMany(page => page.Visuals),
                     faces)) {
            cancellationToken.ThrowIfCancellationRequested();
            foreach (string family in EnumerateFamilies(familyNames)) {
                if (byFamily.ContainsKey(family) && seen.Add(family)) orderedFamilies.Add(family);
            }
        }

        var installedStyles = new Dictionary<string, OfficeFontStyle>(StringComparer.OrdinalIgnoreCase);
        foreach (string family in orderedFamilies) {
            cancellationToken.ThrowIfCancellationRequested();
            if (RegisterNamedFamily(pdfOptions, family, byFamily[family], cancellationToken, out OfficeFontStyle styles)) {
                mappings[family] = MapStandardFont(family);
                if (styles != OfficeFontStyle.Regular) installedStyles.Add(family, styles);
            }
        }

        return new RegisteredWebFonts(
            mappings,
            faces,
            pdfOptions,
            diagnostics,
            outlineBudget,
            textShapingProvider,
            textShapingLanguage) { InstalledStyles = installedStyles };
    }

    private static void ReserveUsedStandardFontSlots(
        HtmlRenderDocument rendered,
        ISet<string> activeWebFontFamilies,
        ISet<PdfCore.PdfStandardFont> reservedFontSlots) {
        var mappedFamilyLists = new HashSet<string>(StringComparer.Ordinal);
        foreach (string familyNames in EnumerateUsedFontFamilyLists(rendered.Pages.SelectMany(page => page.Visuals))) {
            if (!mappedFamilyLists.Add(familyNames)) continue;
            if (EnumerateFamilies(familyNames).Any(activeWebFontFamilies.Contains)) continue;
            reservedFontSlots.Add(PdfCore.PdfStandardFontMapper.GetFontFamily(MapStandardFont(familyNames)));
        }
    }

    private static void RegisterUsedSystemFontFamilies(
        PdfCore.PdfCreateOptions pdfOptions,
        HtmlRenderDocument rendered,
        ISet<string> activeWebFontFamilies,
        ISet<PdfCore.PdfStandardFont> reservedFontSlots,
        CancellationToken cancellationToken) {
        // Coverage depends only on the characters and style, so each distinct run is kept once per family.
        var familyTexts = new Dictionary<string, HashSet<(string Text, bool Bold, bool Italic)>>(StringComparer.OrdinalIgnoreCase);
        var familyOrder = new List<string>();
        foreach ((string text, OfficeFontInfo font) in EnumerateUsedText(rendered.Pages.SelectMany(page => page.Visuals))) {
            if (!familyTexts.TryGetValue(font.FamilyName, out HashSet<(string Text, bool Bold, bool Italic)>? texts)) {
                familyTexts.Add(font.FamilyName, texts = new HashSet<(string Text, bool Bold, bool Italic)>());
                familyOrder.Add(font.FamilyName);
            }
            texts.Add((text, font.IsBold, font.IsItalic));
        }
        int loadedFamilyCount = 0;
        var attemptedFaces = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        RegisterNumericFaces(inDrawing: false);

        var attemptedFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string familyNames in familyOrder) {
            foreach (string familyName in EnumerateBoundedSystemFamilies(familyNames)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (activeWebFontFamilies.Contains(familyName)) continue;
                if (!pdfOptions.HasNamedFontFamily(familyName)) {
                    if (loadedFamilyCount >= MaximumLoadedSystemFontFamilies ||
                        attemptedFamilies.Count >= MaximumSystemFontFamilyCandidates) break;
                    if (!attemptedFamilies.Add(familyName) ||
                        !PdfCore.PdfEmbeddedFontFamily.TryFromSystem(familyName, out PdfCore.PdfEmbeddedFontFamily? family) || family == null) continue;
                    if (!pdfOptions.TryRegisterNamedFontFamily(family)) break;
                    reservedFontSlots.Add(PdfCore.PdfStandardFontMapper.GetFontFamily(MapStandardFont(familyName)));
                    loadedFamilyCount++;
                }
                // Stop after a face covers this stack's runs rather than loading every installed substitute.
                if (familyTexts[familyNames].All(run => NamedFontCoversTextWithStyleFallback(pdfOptions, familyName,
                        run.Text, run.Bold, run.Italic))) break;
            }
        }

        // Registrations are capped, so numeric faces in drawings only take what the other text leaves.
        RegisterNumericFaces(inDrawing: true);

        void RegisterNumericFaces(bool inDrawing) {
            foreach (var usage in EnumerateUsedFaces(rendered.Pages.SelectMany(page => page.Visuals))) {
                if (loadedFamilyCount >= MaximumLoadedSystemFontFamilies) break;
                cancellationToken.ThrowIfCancellationRequested();
                if (usage.InDrawing != inDrawing || !NeedsNumericSystemFace(usage.Descriptor)) continue;
                foreach (string familyName in EnumerateBoundedSystemFamilies(usage.Font.FamilyName)) {
                    if (activeWebFontFamilies.Contains(familyName)) continue;
                    if (!TryRegisterSystemFace(pdfOptions, familyName, usage.Text, usage.Descriptor,
                            ref loadedFamilyCount, attemptedFaces, out string? selectedFamily)) continue;
                    reservedFontSlots.Add(PdfCore.PdfStandardFontMapper.GetFontFamily(MapStandardFont(familyName)));
                    if (NamedFontCoversText(pdfOptions, selectedFamily!, usage.Text,
                            usage.Font.IsBold, usage.Font.IsItalic)) break;
                }
            }
        }
    }

    private static void RegisterLibrarySelectedDefaultSystemFontFamily(
        PdfCore.PdfCreateOptions pdfOptions,
        HtmlRenderDocument rendered,
        ISet<string> activeWebFontFamilies,
        ISet<PdfCore.PdfStandardFont> reservedFontSlots,
        PdfCore.PdfEmbeddedFontFamily? preparedFamily,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (pdfOptions.HasEmbeddedStandardFontFamily(PdfCore.PdfStandardFont.Helvetica)) {
            return;
        }

        var textRuns = EnumerateUsedText(
                rendered.Pages.SelectMany(page => page.Visuals))
            .Where(text => !EnumerateFamilies(text.Font.FamilyName).Any(activeWebFontFamilies.Contains))
            .ToList();
        if (textRuns.Count == 0) {
            return;
        }

        PdfCore.PdfEmbeddedFontFamily? family = preparedFamily ?? SelectLibraryDefaultSystemFontFamily(cancellationToken);
        if (family == null) return;
        pdfOptions.RegisterFontFamily(PdfCore.PdfStandardFont.Helvetica,
            preparedFamily ?? CreateCoverageSafeFontFamily(family, textRuns));
        reservedFontSlots.Add(PdfCore.PdfStandardFont.Helvetica);
    }

    // This list is library policy; it never follows a document-authored font name.
    private static PdfCore.PdfEmbeddedFontFamily? SelectLibraryDefaultSystemFontFamily(CancellationToken cancellationToken) {
        foreach (string familyName in PdfCore.PdfCreateOptions.DefaultDocumentFontFamilyFallback.Split(
                     new[] { ',', ';' },
                     StringSplitOptions.RemoveEmptyEntries)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!PdfCore.PdfEmbeddedFontFamily.TryFromSystem(
                    familyName.Trim(),
                    out PdfCore.PdfEmbeddedFontFamily? family)
                || family == null) {
                continue;
            }

            return family;
        }
        return null;
    }

    private static PdfCore.PdfEmbeddedFontFamily CreateCoverageSafeFontFamily(
        PdfCore.PdfEmbeddedFontFamily family,
        IEnumerable<(string Text, OfficeFontInfo Font)> textRuns) {
        var runs = textRuns.ToList();
        byte[] regular = family.Regular;
        byte[]? bold = SelectCoverageSafeFace(
            family.Bold,
            regular,
            runs.Where(run => run.Font.IsBold && !run.Font.IsItalic).Select(run => run.Text));
        byte[]? italic = SelectCoverageSafeFace(
            family.Italic,
            regular,
            runs.Where(run => !run.Font.IsBold && run.Font.IsItalic).Select(run => run.Text));
        byte[]? boldItalic = SelectCoverageSafeFace(
            family.BoldItalic ?? family.Bold ?? family.Italic,
            regular,
            runs.Where(run => run.Font.IsBold && run.Font.IsItalic).Select(run => run.Text));
        return new PdfCore.PdfEmbeddedFontFamily(family.FamilyName, regular, bold, italic, boldItalic);
    }

    private static byte[]? SelectCoverageSafeFace(
        byte[]? styledFace,
        byte[] regularFace,
        IEnumerable<string> requiredText) {
        if (styledFace == null) return null;
        string text = string.Concat(requiredText);
        if (text.Length == 0 || FontCoversText(styledFace, text) || !FontCoversText(regularFace, text)) {
            return styledFace;
        }
        return regularFace;
    }

    private static bool FontCoversText(byte[] fontData, string text) {
        var candidate = new PdfCore.PdfEmbeddedFontFallbackCandidate("HTML system font coverage", fontData);
        return PdfCore.PdfTextDiagnostics.PlanEmbeddedFontFallbackText(text, new[] { candidate }).IsFullyCovered;
    }

    private static IEnumerable<string> EnumerateUsedFontFamilyLists(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (var usage in EnumerateUsedText(visuals)) yield return usage.Font.FamilyName;
    }

    private static IEnumerable<(string Text, OfficeFontInfo Font)> EnumerateUsedText(IEnumerable<HtmlRenderVisual> visuals) =>
        EnumerateUsedFaces(visuals).Select(static usage => (usage.Text, usage.Font));

    private static IEnumerable<(string Text, OfficeFontInfo Font, OfficeFontFaceDescriptor Descriptor, bool InDrawing)> EnumerateUsedFaces(
        IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in EnumerateVisuals(visuals)) {
            if (visual is HtmlRenderText text) {
                yield return (text.Text, text.Font, text.FontDescriptor, false);
            } else if (visual is HtmlRenderDrawing drawing) {
                foreach (OfficeDrawingText drawingText in EnumerateDrawingText(drawing.Drawing.Elements)) {
                    yield return (drawingText.Text, drawingText.Font, drawingText.Font.Face, true);
                }
            }
        }
    }

    private static IEnumerable<string> EnumerateUsedWebFontFamilyLists(
        IEnumerable<HtmlRenderVisual> visuals,
        OfficeFontFaceCollection faces) {
        foreach (HtmlRenderVisual visual in EnumerateVisuals(visuals)) {
            if (visual is HtmlRenderText text) {
                yield return text.Font.FamilyName;
            } else if (visual is HtmlRenderDrawing drawing) {
                foreach (OfficeDrawingText drawingText in EnumerateDrawingText(drawing.Drawing.Elements)) {
                    foreach (OfficeFontFallbackRun run in faces.PlanFallbackRuns(
                                 drawingText.Text, drawingText.Font.FamilyName, drawingText.Font.Face)) {
                        yield return run.FamilyRequest;
                    }
                }
            }
        }
    }

    private static IEnumerable<OfficeDrawingText> EnumerateDrawingText(IEnumerable<OfficeDrawingElement> elements) {
        foreach (OfficeDrawingElement element in elements) {
            if (element is OfficeDrawingText text) {
                yield return text;
            } else if (element is OfficeDrawingGroup group) {
                foreach (OfficeDrawingText child in EnumerateDrawingText(group.InnerDrawing.Elements)) yield return child;
            } else if (element is OfficeDrawingEffectGroup effectGroup) {
                foreach (OfficeDrawingText child in EnumerateDrawingText(effectGroup.InnerDrawing.Elements)) yield return child;
            } else if (element is OfficeDrawingTilingPattern tilingPattern) {
                foreach (OfficeDrawingText child in EnumerateDrawingText(tilingPattern.InnerTile.Elements)) yield return child;
            }
        }
    }

    private static IEnumerable<HtmlRenderVisual> EnumerateVisuals(IEnumerable<HtmlRenderVisual> visuals) {
        foreach (HtmlRenderVisual visual in visuals) {
            yield return visual;
            IEnumerable<HtmlRenderVisual>? children = visual is HtmlRenderClipGroup clipGroup
                ? clipGroup.Visuals
                : visual is HtmlRenderLayoutRegion layoutRegion
                    ? layoutRegion.Visuals
                : visual is HtmlRenderPathClipGroup pathClipGroup
                    ? pathClipGroup.Visuals
                    : visual is HtmlRenderEffectGroup effectGroup
                        ? effectGroup.Visuals
                        : visual is HtmlRenderSemanticGroup semanticGroup
                            ? semanticGroup.Visuals
                            : visual is HtmlRenderLogicalTextGroup logicalTextGroup
                                ? logicalTextGroup.Visuals
                                : visual is HtmlRenderFormField field
                                    ? field.Visuals
                                : null;
            if (children == null) continue;
            foreach (HtmlRenderVisual child in EnumerateVisuals(children)) yield return child;
        }
    }

    internal static PdfCore.PdfTextFallbackFeatures ResolveTextFallbackFeatures(
        HtmlRenderDocument rendered,
        PdfCore.PdfTextFallbackFeatures requested) {
        if (requested == PdfCore.PdfTextFallbackFeatures.None) return requested;

        foreach (var usage in EnumerateUsedText(rendered.Pages.SelectMany(page => page.Visuals))) {
            if (RequiresUnicodeFont(usage.Text)) return requested;
        }

        return PdfCore.PdfTextFallbackFeatures.None;
    }

    private static bool RequiresUnicodeFont(string text) =>
        PdfCore.PdfTextDiagnostics.RequiresEmbeddedUnicodeFont(text);

    /// <summary>
    /// Collects the text that fallback selection must cover and reports whether any of it can reach a
    /// run fallback. A run that its own family stack already covers is painted with that family, so it
    /// can neither select nor use a fallback face.
    /// </summary>
    private static string CollectRenderedTextForFontFallbackSelection(HtmlRenderDocument rendered, RegisteredWebFonts webFonts,
        CancellationToken cancellationToken, out bool runFallbackReachable) {
        var text = new System.Text.StringBuilder();
        runFallbackReachable = false;
        foreach (HtmlRenderVisual visual in EnumerateVisuals(rendered.Pages.SelectMany(page => page.Visuals))) {
            if (visual is HtmlRenderText renderedText) {
                text.Append(renderedText.Text);
                // Coverage checks may resolve faces and report their failures, so every run keeps its check.
                if (!IsCoveredByOwnFamily(renderedText, webFonts, cancellationToken) && renderedText.Text.Length > 0) runFallbackReachable = true;
            }
            if (visual is HtmlRenderDrawing drawing) {
                int length = text.Length;
                AppendDrawingText(drawing.Drawing.Elements, text);
                if (text.Length > length) runFallbackReachable = true;
            }
        }
        return text.ToString();
    }

    // Mirrors the family resolution in AddText: web-font planning first, then the first named
    // family that covers each planned run.
    private static bool IsCoveredByOwnFamily(HtmlRenderText run, RegisteredWebFonts webFonts, CancellationToken cancellationToken) {
        // Emoji sequences, private-use glyphs and colour glyphs take replacement and omission
        // routes that paint substitutes through run fallbacks; keep their selection.
        foreach (char character in run.Text) {
            if (char.IsSurrogate(character) || character is '‍' or '︎' or '️'
                || System.Globalization.CharUnicodeInfo.GetUnicodeCategory(character) == System.Globalization.UnicodeCategory.PrivateUse) return false;
        }
        IReadOnlyList<OfficeFontFallbackRun> plannedRuns = webFonts.Faces.PlanFallbackRuns(run.Text, run.Font.FamilyName, run.FontDescriptor);
        for (int plannedIndex = 0; plannedIndex < plannedRuns.Count; plannedIndex++) {
            OfficeFontFallbackRun planned = plannedRuns[plannedIndex];
            if (webFonts.AllowInstalledFontFaces && !webFonts.Slots.ContainsKey(planned.FamilyName)
                && NeedsNumericSystemFace(run.FontDescriptor)) return false;
            if (webFonts.Faces.TryResolveFaceForText(planned.Text, planned.FamilyRequest, out OfficeFontFace? face, run.FontDescriptor)
                && face?.Program is OfficeTrueTypeFont program && program.ContainsUnpaintableColorGlyph(planned.Text, cancellationToken)) return false;
            bool covered = false;
            foreach (string familyName in EnumerateBoundedSystemFamilies(planned.FamilyRequest)) {
                string request = OfficeFontFamilyParser.Quote(familyName);
                if (!NamedFontCoversTextWithStyleFallback(webFonts.Options, request,
                        planned.Text, run.Font.IsBold, run.Font.IsItalic)) continue;
                // Coverage analysis accepts spaces a face can synthesize; the writer still
                // encodes them through a fallback face, so require a real glyph for each.
                covered = PlanNamedFaceStyleRuns(planned.Text, request, run.Font.IsBold, run.Font.IsItalic, webFonts.Options)
                    .All(styleRun => FaceHasEveryGlyph(webFonts.Options, request, styleRun.Text, styleRun.Bold, styleRun.Italic));
                break;
            }
            if (!covered) return false;
        }
        return true;
    }

    private static bool FaceHasEveryGlyph(PdfCore.PdfCreateOptions options, string family, string text, bool bold, bool italic) {
        if (!options.TryResolveNamedFontFace(family, bold, italic, out PdfCore.PdfNamedFontFace face)) return false;
        PdfCore.PdfTrueTypeFontProgram? trueType = null;
        PdfCore.PdfOpenTypeCffFontProgram? cff = null;
        if (!options.TryGetNamedFontProgram(face, out trueType) || trueType == null) {
            if (!options.TryGetNamedOpenTypeCffFontProgram(face, out cff) || cff == null) return false;
        }
        for (int index = 0; index < text.Length; index++) {
            char character = text[index];
            if (character is '\n' or '\r' or '\t' or '​') continue;
            int scalar = character;
            if (char.IsHighSurrogate(character) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]))
                scalar = char.ConvertToUtf32(character, text[++index]);
            if (!(trueType?.TryGetGlyphId(scalar, out _) ?? cff!.TryGetGlyphId(scalar, out _))) return false;
        }
        return true;
    }


    private static void AppendDrawingText(IEnumerable<OfficeDrawingElement> elements, System.Text.StringBuilder text) {
        foreach (OfficeDrawingElement element in elements) {
            if (element is OfficeDrawingText drawingText) {
                text.Append(drawingText.Text);
            } else if (element is OfficeDrawingEffectGroup effectGroup) {
                AppendDrawingText(effectGroup.InnerDrawing.Elements, text);
            } else if (element is OfficeDrawingTilingPattern tilingPattern) {
                AppendDrawingText(tilingPattern.InnerTile.Elements, text);
            }
        }
    }

    private static bool RegisterNamedFamily(
        PdfCore.PdfCreateOptions pdfOptions,
        string family,
        IReadOnlyList<OfficeFontFace> faces,
        CancellationToken cancellationToken,
        out OfficeFontStyle installedStyles) {
        OfficeFontFace regular = FindFace(faces, OfficeFontStyle.Regular) ?? faces[0];
        OfficeFontFace bold = FindFace(faces, OfficeFontStyle.Bold) ?? regular;
        OfficeFontFace? ownItalic = FindFace(faces, OfficeFontStyle.Italic);
        OfficeFontFace italic = ownItalic ?? regular;
        OfficeFontFace boldItalic = FindFace(faces, OfficeFontStyle.Bold | OfficeFontStyle.Italic) ?? ownItalic ?? bold;
        cancellationToken.ThrowIfCancellationRequested();
        // Margin boxes can retain only the installed regular face. Registering that as the
        // whole family would paint all bold text regular, so take the family's real faces.
        PdfCore.PdfEmbeddedFontFamily? installed = ReferenceEquals(bold, regular) || ReferenceEquals(italic, regular)
            ? TryCompleteInstalledFamily(family, regular.DataSnapshot) : null;
        installedStyles = (installed?.BoldSnapshot != null ? OfficeFontStyle.Bold : OfficeFontStyle.Regular)
            | (installed?.ItalicSnapshot != null ? OfficeFontStyle.Italic : OfficeFontStyle.Regular);
        var embedded = installed ?? PdfCore.PdfEmbeddedFontFamily.FromImmutableFaces(
                family,
                regular.DataSnapshot,
                bold.DataSnapshot,
                italic.DataSnapshot,
                boldItalic.DataSnapshot);
        if (!string.Equals(family, regular.FamilyName, StringComparison.OrdinalIgnoreCase)
            || regular.HasGeneratedFamilyName)
            embedded = embedded.WithProgramFontNames();
        return pdfOptions.TryRegisterNamedFontFamily(embedded);
    }

    private static PdfCore.PdfEmbeddedFontFamily? TryCompleteInstalledFamily(string family, byte[] regular) =>
        PdfCore.PdfEmbeddedFontFamily.TryFromSystem(family, out PdfCore.PdfEmbeddedFontFamily? installed)
            && installed != null && installed.HasSameRegularFace(regular) ? installed : null;

    private static OfficeFontFace? FindFace(IReadOnlyList<OfficeFontFace> faces, OfficeFontStyle style) {
        OfficeFontStyle normalized = style & (OfficeFontStyle.Bold | OfficeFontStyle.Italic);
        return faces.FirstOrDefault(face =>
            (face.Style & (OfficeFontStyle.Bold | OfficeFontStyle.Italic)) == normalized);
    }

    private static IEnumerable<string> EnumerateFamilies(string? familyNames) =>
        HtmlRenderCssValues.FontFamilyNames(familyNames);

    private const int MaximumBoundedSystemFamilyLists = 256;
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, string[]> BoundedSystemFamilyLists =
        new(StringComparer.Ordinal);

    /// <summary>
    /// The CSS stack followed by its shared Office substitutes. Both depend only on the family list, and
    /// every text run asks for its stack, so a bounded number of lists is resolved once per process.
    /// </summary>
    private static IReadOnlyList<string> EnumerateBoundedSystemFamilies(string? familyNames) {
        if (familyNames == null) return ResolveBoundedSystemFamilies(null);
        if (BoundedSystemFamilyLists.TryGetValue(familyNames, out string[]? cached)) return cached;
        string[] resolved = ResolveBoundedSystemFamilies(familyNames);
        if (familyNames.Length <= 1024 && BoundedSystemFamilyLists.Count < MaximumBoundedSystemFamilyLists)
            BoundedSystemFamilyLists.TryAdd(familyNames, resolved);
        return resolved;
    }

    private static string[] ResolveBoundedSystemFamilies(string? familyNames) {
        if (!HtmlRenderCssValues.TrySplitTopLevelCommas(familyNames, MaximumCssFontFamilyCandidates, out _))
            return Array.Empty<string>();
        string[] requested = EnumerateFamilies(familyNames).Where(name => name.Length <= 256).ToArray();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var families = new List<string>();
        // CSS's explicit stack wins before the shared Office substitutions are considered.
        foreach (string family in requested) {
            if (seen.Add(family)) families.Add(family);
        }
        foreach (string family in requested) {
            string installed = OfficeFontFaceCollection.GetInstalledFamilyName(family);
            foreach (string substitute in OfficeDocumentFontSubstitutions.Enumerate(installed)) {
                if (seen.Count >= MaximumSystemFontFamilyCandidates) return families.ToArray();
                // A family that must not match a declared face cannot be replaced by a declared one either.
                string candidate = installed.Length == family.Length ? substitute : OfficeFontFaceCollection.CreateUndeclaredName(substitute);
                if (seen.Add(candidate)) families.Add(candidate);
            }
        }
        return families.ToArray();
    }

    private sealed partial class RegisteredWebFonts {
        internal RegisteredWebFonts(
            IReadOnlyDictionary<string, PdfCore.PdfStandardFont> slots,
            OfficeFontFaceCollection faces,
            PdfCore.PdfCreateOptions options,
            HtmlDiagnosticReport diagnostics,
            OutlinedTextBudget outlineBudget,
            IOfficeTextShapingProvider? textShapingProvider,
            string? textShapingLanguage) {
            Slots = slots;
            Faces = faces;
            Options = options;
            Diagnostics = diagnostics;
            OutlineBudget = outlineBudget;
            TextShapingProvider = textShapingProvider;
            TextShapingLanguage = textShapingLanguage;
        }

        internal IReadOnlyDictionary<string, PdfCore.PdfStandardFont> Slots { get; }
        internal bool AllowInstalledFontFaces { get; set; }
        /// <summary>The bold and italic faces that families got from the installed fonts, as they are not among <see cref="Faces"/>.</summary>
        internal Dictionary<string, OfficeFontStyle> InstalledStyles { get; init; } = new(StringComparer.OrdinalIgnoreCase);

        internal OfficeFontStyle GetInstalledStyles(string family) =>
            InstalledStyles.TryGetValue(family, out OfficeFontStyle styles) ? styles : OfficeFontStyle.Regular;
        internal OfficeFontFaceCollection Faces { get; }
        internal PdfCore.PdfCreateOptions Options { get; }
        internal OfficeLossPolicy LossPolicy { get; set; }
        internal HashSet<string> ReportedPrivateUseOmissions { get; } = new(StringComparer.Ordinal);
        internal HashSet<string> ReportedUnpaintableText { get; } = new(StringComparer.Ordinal);
        internal bool OutlineBudgetApproximationReported { get; set; }
        internal Dictionary<string, bool> PrivateUsePaintability { get; } = new(StringComparer.Ordinal);
        internal OfficeIMO.Core.Internal.OfficeSegmentedDictionary<RunPlanKey, RunPlanPart[]> RunPlans { get; } = new();
        internal HtmlDiagnosticReport Diagnostics { get; }
        internal OutlinedTextBudget OutlineBudget { get; }
        internal IOfficeTextShapingProvider? TextShapingProvider { get; }
        internal string? TextShapingLanguage { get; }
    }

    private sealed class OutlinedTextBudget {
        private int _remainingPathCommands;

        internal OutlinedTextBudget(
            int maximumCharactersPerRun,
            int maximumPathCommands) {
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumCharactersPerRun);
            ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumPathCommands);
            MaximumCharactersPerRun = maximumCharactersPerRun;
            _remainingPathCommands = maximumPathCommands;
            CffOperationBudget = new OfficeCffOperationBudget();
        }

        internal int MaximumCharactersPerRun { get; }

        internal OfficeCffOperationBudget CffOperationBudget { get; }

        /// <summary>Reading a glyph to embed it happens once, so a document may use far more of them than it may outline.</summary>
        internal OfficeCffOperationBudget EmbeddedCffOperationBudget { get; } = new(OfficeOpenTypeCffFont.MaximumDocumentOperations);

        internal int RemainingPointAllowance {
            get {
                if (_remainingPathCommands <= 0) {
                    throw PathLimitExceeded();
                }
                return _remainingPathCommands;
            }
        }

        internal static OfficeLimitExceededException PathLimitExceeded() =>
            new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxOutlinedTextPathCommands", null, message: "HTML-to-PDF outlined text exceeded the configured path-command budget.");

        internal bool IsPathLimitReached => _remainingPathCommands <= 0;

        internal void StopOutlining() => _remainingPathCommands = 0;

        internal void ValidateTextLength(int characterCount) {
            if (characterCount > MaximumCharactersPerRun) {
                throw new OfficeLimitExceededException(OfficeLimitOwners.Html, "MaxOutlinedTextCharactersPerRun", MaximumCharactersPerRun, message: "HTML-to-PDF outlined text exceeded the configured per-run character budget.");
            }
        }

        internal void ConsumePathCommands(long count) {
            if (count > _remainingPathCommands) throw PathLimitExceeded();
            _remainingPathCommands -= (int)count;
        }

        internal void ConsumePathCommand() {
            if (_remainingPathCommands <= 0) {
                throw PathLimitExceeded();
            }
            _remainingPathCommands--;
        }
    }
}
