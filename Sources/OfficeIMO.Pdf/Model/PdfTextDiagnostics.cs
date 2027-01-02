using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Provides reusable text preflight helpers for generated PDF output.
/// </summary>
internal static partial class PdfTextDiagnostics {
    private const string WinAnsiEncodingDescription = "PDF WinAnsiEncoding";
    private const string WinAnsiGlyphRemediation = "Embedded Unicode fonts are required for this text. Call TextFallbacks() or FontFamily(...) on PdfCreateOptions. Include PdfTextFallbackFeatures.MultilingualFonts for CJK and complex scripts.";
    private const string ControlCharacterEncodingDescription = "PDF text output";
    private const string ControlCharacterRemediation = "Use paragraphs, line breaks, tables, or spacing primitives for layout instead of literal control characters.";
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<PdfEmbeddedFontFallbackCandidate, EmbeddedFontFallbackProgramBox> FallbackProgramCache = new();
    // Keyed by the program shared across document forks: inspection reads the whole cmap.
    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<object, OpenTypeFontInfoBox> LayoutInfoCache = new();

    /// <summary>
    /// Removes automatic embedded-font fallback groups when every generated text
    /// value can use the dependency-free WinAnsi path. Explicitly configured and
    /// source-owned fonts remain independent of this preflight decision.
    /// </summary>
    internal static PdfTextFallbackFeatures ResolveRequiredFallbackFeatures(
        PdfTextFallbackFeatures requested,
        IEnumerable<string?> textValues) {
        Guard.NotNull(textValues, nameof(textValues));
        if (requested == PdfTextFallbackFeatures.None) {
            return requested;
        }

        foreach (string? text in textValues) {
            if (RequiresEmbeddedUnicodeFont(text)) {
                return requested;
            }
        }

        return PdfTextFallbackFeatures.None;
    }

    internal static bool RequiresEmbeddedUnicodeFont(string? text) {
        if (string.IsNullOrEmpty(text)) {
            return false;
        }

        for (int index = 0; index < text!.Length; index++) {
            char ch = text[index];
            if (ch == '\n' || ch == '\r' || ch == '\t') {
                continue;
            }

            if (!PdfWinAnsiEncoding.CanEncodeCharacter(ch)) {
                return true;
            }
        }

        return false;
    }

    /// <summary>
    /// Finds text that cannot be written through the current generated standard-font WinAnsi path.
    /// </summary>
    /// <param name="text">Text to inspect.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="location">Optional generated document location such as a block, table cell, or canvas item path.</param>
    /// <returns>Encoding diagnostics in source order.</returns>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeWinAnsiText(string text, string source = "", string location = "") {
        return AnalyzeWinAnsiTextCore(text, source, location, null);
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeWinAnsiTextCore(string text, string source, string location, int? runIndex, bool generatedText = false) {
        Guard.NotNull(text, nameof(text));
        var diagnostics = new List<PdfTextEncodingDiagnostic>();

        int index = 0;
        while (index < text.Length) {
            char ch = text[index];
            if (ch == '\n' || ch == '\r' || ch == '\t' || (generatedText && ch == '\u200B')) {
                index++;
                continue;
            }

            if (!PdfWinAnsiEncoding.CanEncodeCharacter(ch)) {
                diagnostics.Add(CreateDiagnostic(text, index, source, location, runIndex));
                if (char.IsHighSurrogate(ch) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1])) {
                    index += 2;
                    continue;
                }
            }

            index++;
        }

        return diagnostics;
    }

    /// <summary>
    /// Finds text runs that cannot be written through the current generated standard-font WinAnsi path.
    /// Explicit PDF line-break and tab runs are treated as layout controls rather than literal text.
    /// </summary>
    /// <param name="runs">Text runs to inspect.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="location">Optional generated document location such as a block, table cell, or canvas item path.</param>
    /// <returns>Encoding diagnostics in run order.</returns>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeWinAnsiTextRuns(IEnumerable<PdfTextRun> runs, string source = "", string location = "") {
        Guard.NotNull(runs, nameof(runs));
        var diagnostics = new List<PdfTextEncodingDiagnostic>();

        int runIndex = 0;
        foreach (PdfTextRun run in runs) {
            if (run == null || IsLayoutControlRun(run)) {
                runIndex++;
                continue;
            }

            diagnostics.AddRange(AnalyzeWinAnsiTextCore(run.Text, source, AppendRunLocation(location, runIndex), runIndex));
            runIndex++;
        }

        return diagnostics;
    }

    /// <summary>
    /// Finds text that cannot be written with the generated PDF text path selected by the supplied options and font.
    /// </summary>
    /// <param name="text">Text to inspect.</param>
    /// <param name="options">PDF options that may provide embedded font coverage for the selected generated font.</param>
    /// <param name="font">Generated PDF font slot to inspect.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="location">Optional generated document location such as a block, table cell, or canvas item path.</param>
    /// <returns>Encoding diagnostics in source order.</returns>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeGeneratedText(string text, PdfCreateOptions options, PdfStandardFont font, string source = "", string location = "") {
        return AnalyzeGeneratedTextCore(text, options, font, source, location, null);
    }

    private static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeGeneratedTextCore(
        string text,
        PdfCreateOptions options,
        PdfStandardFont font,
        string source,
        string location,
        int? runIndex,
        PdfEmbeddedFontFallbackSet? fallbackSet = null, PdfTextRun? shapingRun = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(options, nameof(options));
        Guard.StandardFont(font, nameof(font), "Generated PDF text diagnostics require a supported PDF font.");
        // Standard-font text made only of WinAnsi characters and layout controls has no diagnostic on either
        // path below: the WinAnsi scan flags only characters it cannot encode, and the fallback scan accepts
        // every WinAnsi text element before it consults a fallback font. Skip building the fallback programs
        // and a string per text element for it.
        if (IsWinAnsiText(text) &&
            !options.TryGetEmbeddedStandardFontProgram(font, out _) &&
            !options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out _)) {
            return Array.Empty<PdfTextEncodingDiagnostic>();
        }

        return AnalyzeGeneratedTextCoreSlow(text, options, font, source, location, runIndex, fallbackSet, shapingRun);
    }

    private static bool IsWinAnsiText(string text) {
        foreach (char ch in text) {
            if ((ch < ' ' || ch >= '\u007F') && ch != '\n' && ch != '\r' && ch != '\t' && !PdfWinAnsiEncoding.CanEncodeCharacter(ch)) {
                return false;
            }
        }

        return true;
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeGeneratedTextCoreSlow(
        string text,
        PdfCreateOptions options,
        PdfStandardFont font,
        string source,
        string location,
        int? runIndex,
        PdfEmbeddedFontFallbackSet? fallbackSet, PdfTextRun? shapingRun) {
        PdfTextShapingMode shapingMode = options.TextShapingModeFor(text);

        fallbackSet ??= options.EmbeddedFontFallbacksSnapshot;

        if (options.TryGetEmbeddedStandardFontProgram(font, out PdfTrueTypeFontProgram? fontProgram) &&
            fontProgram != null) {
            return AnalyzeGeneratedSelectedFont(text, fontProgram, source, location, runIndex,
                shapingMode, fallbackSet,
                ForEncodingDiagnostics(options, fontProgram.FontName, source, shapingRun?.FeatureSettings,
                    shapingRun?.TextDirection ?? OfficeTextDirection.Auto, shapingRun?.PreservesPaintedGlyphs ?? false),
                preferSelected: options.HasCallerOwnedEmbeddedFontFamily(font));
        }

        if (options.TryGetEmbeddedStandardOpenTypeCffFontProgram(font, out PdfOpenTypeCffFontProgram? cffFontProgram) &&
            cffFontProgram != null) {
            return AnalyzeGeneratedSelectedFont(text, cffFontProgram, source, location, runIndex,
                shapingMode, fallbackSet,
                ForEncodingDiagnostics(options, cffFontProgram.FontName, source, shapingRun?.FeatureSettings,
                    shapingRun?.TextDirection ?? OfficeTextDirection.Auto, shapingRun?.PreservesPaintedGlyphs ?? false),
                preferSelected: options.HasCallerOwnedEmbeddedFontFamily(font));
        }

        if (fallbackSet != null) {
            return AnalyzeGeneratedTextWithFallback(
                text,
                fallbackSet,
                source,
                location,
                runIndex,
                shapingMode,
                TryGetWinAnsiCoveredTextElementLength);
        }

        return AnalyzeWinAnsiTextCore(text, source, location, runIndex, generatedText: true);
    }

    /// <summary>
    /// Finds text runs that cannot be written with the generated PDF text path selected by the supplied options and font.
    /// Explicit PDF line-break and tab runs are treated as layout controls rather than literal text.
    /// </summary>
    /// <param name="runs">Text runs to inspect.</param>
    /// <param name="options">PDF options that may provide embedded font coverage for the selected generated font.</param>
    /// <param name="font">Generated PDF font slot to inspect.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="location">Optional generated document location such as a block, table cell, or canvas item path.</param>
    /// <returns>Encoding diagnostics in run order.</returns>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeGeneratedTextRuns(IEnumerable<PdfTextRun> runs, PdfCreateOptions options, PdfStandardFont font, string source = "", string location = "") {
        Guard.NotNull(runs, nameof(runs));
        Guard.NotNull(options, nameof(options));
        Guard.StandardFont(font, nameof(font), "Generated PDF text diagnostics require a supported PDF font.");
        // Clean text, the usual case, allocates no list.
        List<PdfTextEncodingDiagnostic>? diagnostics = null;

        int runIndex = 0;
        foreach (PdfTextRun sourceRun in runs) {
            if (sourceRun == null || IsLayoutControlRun(sourceRun)) {
                runIndex++;
                continue;
            }

            if (PdfCharacterFallback.TrySplit(sourceRun, options, font) is { } parts) {
                int offset = 0;
                foreach (PdfTextRun part in parts) {
                    int first = diagnostics?.Count ?? 0;
                    AnalyzeResolvedRuns(part);
                    // Findings give the position in the run as written, not in its part.
                    for (int index = first; index < (diagnostics?.Count ?? 0); index++)
                        diagnostics![index] = diagnostics[index].WithIndex(PdfCharacterFallback.GetSourceIndex(sourceRun.Text, offset, part, diagnostics[index].Index));
                    offset += PdfCharacterFallback.GetSourceLength(sourceRun.Text, offset, part);
                }
            } else {
                AnalyzeResolvedRuns(sourceRun);
            }
            runIndex++;
        }

        return (IReadOnlyList<PdfTextEncodingDiagnostic>?)diagnostics ?? Array.Empty<PdfTextEncodingDiagnostic>();

        void AddDiagnostics(IReadOnlyList<PdfTextEncodingDiagnostic> found) {
            if (found.Count > 0) (diagnostics ??= new List<PdfTextEncodingDiagnostic>()).AddRange(found);
        }

        void AnalyzeResolvedRuns(PdfTextRun part) {
            // Only a run carrying a planned fallback can resolve to other runs.
            if (part.PlannedFontFallback == null) {
                AnalyzeRun(part);
                return;
            }
            foreach (PdfTextRun run in options.ResolvePlannedNamedFallbackRuns(part)) {
                AnalyzeRun(run);
            }
        }

        void AnalyzeRun(PdfTextRun run) {
                string runLocation = AppendRunLocation(location, runIndex);
                PdfEmbeddedFontFallbackSet? fallbackSet =
                    options.GetEffectiveRenderingProfileDeclaredFallbacks(
                        run.Bold,
                        run.Italic)
                    ?? options.EmbeddedFontFallbacksSnapshot;
                PdfTextShapingMode shapingMode = options.TextShapingModeFor(run.Text);
                if (options.TryGetEffectiveRenderingProfileFallbacks(
                        run.FontFamily,
                        run.Bold,
                        run.Italic,
                        out PdfEmbeddedFontFallbackSet? profileFamilyFallbacks)
                    && profileFamilyFallbacks != null) {
                    List<PdfTextEncodingDiagnostic> profileDiagnostics =
                        AnalyzeGeneratedTextWithFallback(
                        run.Text,
                        profileFamilyFallbacks,
                        source,
                        runLocation,
                        runIndex,
                        shapingMode,
                        CreateSelectedCallerCoverage(
                            options,
                            run,
                            shapingMode));
                    if (profileDiagnostics.Count == 0) {
                        return;
                    }
                }
                if (options.TryResolveNamedFontFace(run.FontFamily, run.Bold, run.Italic, out PdfNamedFontFace namedFace)) {
                    if (options.TryGetNamedFontProgram(namedFace, out PdfTrueTypeFontProgram? namedFontProgram) &&
                        namedFontProgram != null) {
                        AddDiagnostics(AnalyzeGeneratedSelectedFont(run.Text, namedFontProgram, source,
                            runLocation, runIndex, shapingMode, fallbackSet,
                            ForEncodingDiagnostics(options, namedFontProgram.FontName, source, run.FeatureSettings,
                                run.TextDirection, run.PreservesPaintedGlyphs),
                            preferSelected: options.ShouldPreferSelectedCallerFamily(run.FontFamily)));
                        return;
                    }

                    if (options.TryGetNamedOpenTypeCffFontProgram(namedFace, out PdfOpenTypeCffFontProgram? namedCffFontProgram) &&
                        namedCffFontProgram != null) {
                        AddDiagnostics(AnalyzeGeneratedSelectedFont(run.Text, namedCffFontProgram, source,
                            runLocation, runIndex, shapingMode, fallbackSet,
                            ForEncodingDiagnostics(options, namedCffFontProgram.FontName, source, run.FeatureSettings,
                                run.TextDirection, run.PreservesPaintedGlyphs),
                            preferSelected: options.ShouldPreferSelectedCallerFamily(run.FontFamily)));
                        return;
                    }
                }

                PdfStandardFont runFont = ResolveRunFont(font, run);
                AddDiagnostics(AnalyzeGeneratedTextCore(
                    run.Text,
                    options,
                    runFont,
                    source,
                    runLocation,
                    runIndex,
                    fallbackSet, run));
        }
    }

    private static TryGetSelectedTextLength CreateSelectedCallerCoverage(
        PdfCreateOptions options,
        PdfTextRun run,
        PdfTextShapingMode shapingMode) {
        if (options.ShouldPreferSelectedCallerFamily(run.FontFamily)
            && options.TryResolveNamedFontFace(
                run.FontFamily,
                run.Bold,
                run.Italic,
                out PdfNamedFontFace namedFace)) {
            if (options.TryGetNamedFontProgram(
                    namedFace,
                    out PdfTrueTypeFontProgram? namedFontProgram)
                && namedFontProgram != null) {
                PdfTextShapingOptions descriptor = ForEncodingDiagnostics(options, namedFontProgram.FontName,
                    featureSettings: run.FeatureSettings, direction: run.TextDirection,
                    preservesPaintedGlyphs: run.PreservesPaintedGlyphs);
                return (string value, int index, out int length) =>
                    TryGetCoveredTextElementLength(
                        value,
                        index,
                        namedFontProgram,
                        shapingMode,
                        out length, descriptor);
            }
            if (options.TryGetNamedOpenTypeCffFontProgram(
                    namedFace,
                    out PdfOpenTypeCffFontProgram? namedCffFontProgram)
                && namedCffFontProgram != null) {
                PdfTextShapingOptions descriptor = ForEncodingDiagnostics(options, namedCffFontProgram.FontName,
                    featureSettings: run.FeatureSettings, direction: run.TextDirection,
                    preservesPaintedGlyphs: run.PreservesPaintedGlyphs);
                return (string value, int index, out int length) =>
                    TryGetCoveredTextElementLength(
                        value,
                        index,
                        namedCffFontProgram,
                        shapingMode,
                        out length, descriptor);
            }
        }

        return (string _, int _, out int length) => {
            length = 0;
            return false;
        };
    }

    private static bool TryGetCoveredTextElementLength(
        string text,
        int index,
        PdfTrueTypeFontProgram fontProgram,
        PdfTextShapingMode shapingMode,
        out int length, PdfTextShapingOptions? managedCoverage = null) {
        string textElement = OfficeTextElements.NextTextElement(text, index);
        length = textElement.Length;
        if (managedCoverage.HasValue && TryAnalyzeCompleteManagedRun(textElement, fontProgram,
                managedCoverage.Value, string.Empty, null, out List<PdfTextEncodingDiagnostic> complete))
            return complete.Count == 0;
        for (int offset = 0; offset < textElement.Length;) {
            if (!TryGetCoveredTextLength(
                    textElement,
                    offset,
                    fontProgram,
                    shapingMode,
                    out int coveredLength)
                || coveredLength <= 0) {
                return false;
            }
            offset += coveredLength;
        }
        return true;
    }

    private static bool TryGetCoveredTextElementLength(
        string text,
        int index,
        PdfOpenTypeCffFontProgram fontProgram,
        PdfTextShapingMode shapingMode,
        out int length, PdfTextShapingOptions? managedCoverage = null) {
        string textElement = OfficeTextElements.NextTextElement(text, index);
        length = textElement.Length;
        if (managedCoverage.HasValue && TryAnalyzeCompleteManagedRun(textElement, fontProgram,
                managedCoverage.Value, string.Empty, null, out List<PdfTextEncodingDiagnostic> complete))
            return complete.Count == 0;
        for (int offset = 0; offset < textElement.Length;) {
            if (!TryGetCoveredTextLength(
                    textElement,
                    offset,
                    fontProgram,
                    shapingMode,
                    out int coveredLength)
                || coveredLength <= 0) {
                return false;
            }
            offset += coveredLength;
        }
        return true;
    }

    /// <summary>
    /// Finds text scalars that are not covered by a caller-supplied embedded TrueType or OpenType/CFF font program.
    /// </summary>
    /// <param name="text">Text to inspect.</param>
    /// <param name="trueTypeFont">TrueType or OpenType/CFF font bytes that will be embedded for generated PDF text.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="fontName">Optional display name used in diagnostic messages.</param>
    /// <returns>Missing-glyph diagnostics in source order.</returns>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontText(string text, byte[] trueTypeFont, string source = "", string? fontName = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(trueTypeFont, nameof(trueTypeFont));
        if (IsOpenTypeCffFontData(trueTypeFont)) {
            PdfOpenTypeCffFontProgram cffFont = PdfFontProgramCache.GetOpenTypeCff(trueTypeFont, fontName);
            return AnalyzeEmbeddedFontTextCore(text, cffFont, source, string.IsNullOrWhiteSpace(fontName) ? cffFont.FontName : fontName!);
        }

        PdfTrueTypeFontProgram font = PdfFontProgramCache.GetTrueType(trueTypeFont, fontName);
        return AnalyzeEmbeddedFontTextCore(text, font, source, string.IsNullOrWhiteSpace(fontName) ? font.FontName : fontName!);
    }

    internal static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontText(string text, PdfTrueTypeFontProgram font, string source = "", string? fontName = null, PdfTextShapingOptions? shapingOptions = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(font, nameof(font));
        return AnalyzeEmbeddedFontTextCore(text, font, source, string.IsNullOrWhiteSpace(fontName) ? font.FontName : fontName!, shapingOptions: shapingOptions);
    }

    internal static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontText(string text, PdfOpenTypeCffFontProgram font, string source = "", string? fontName = null, PdfTextShapingOptions? shapingOptions = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(font, nameof(font));
        return AnalyzeEmbeddedFontTextCore(text, font, source, string.IsNullOrWhiteSpace(fontName) ? font.FontName : fontName!, shapingOptions: shapingOptions);
    }

    /// <summary>
    /// Whether <see cref="AnalyzeEmbeddedFontText(string, PdfTrueTypeFontProgram, string, string?, PdfTextShapingOptions?)"/>
    /// would report nothing for the text, answered without building the diagnostics of a face that does not cover it.
    /// </summary>
    internal static bool CoversEmbeddedFontText(string text, PdfTrueTypeFontProgram font) {
        if (font.HasBitmapColorGlyphs) return AnalyzeEmbeddedFontText(text, font).Count == 0;
        if (font.HasVerifiedScalarCoverage(text)) return true;
        if (!TryCheckScalarCoverage(text, font, null, out bool covered)) return AnalyzeEmbeddedFontText(text, font).Count == 0;
        if (covered) font.RememberVerifiedScalarCoverage(text);
        return covered;
    }

    /// <summary>The same answer for an OpenType/CFF program.</summary>
    internal static bool CoversEmbeddedFontText(string text, PdfOpenTypeCffFontProgram font) =>
        TryCheckScalarCoverage(text, null, font, out bool covered)
            ? covered
            : AnalyzeEmbeddedFontText(text, font).Count == 0;

    // False for malformed surrogates, which the diagnostic owner validates and reports itself.
    private static bool TryCheckScalarCoverage(string text, PdfTrueTypeFontProgram? trueType, PdfOpenTypeCffFontProgram? cff, out bool covered) {
        covered = true;
        for (int index = 0; index < text.Length; index++) {
            int scalar = text[index];
            if (char.IsSurrogate(text[index])) {
                if (index + 1 >= text.Length || !char.IsSurrogatePair(text[index], text[index + 1])) return false;
                scalar = char.ConvertToUtf32(text[index], text[++index]);
            }
            if (!covered || scalar is '\n' or '\r' or '\t') continue;
            int glyphId = 0;
            covered = scalar >= ' ' && scalar != '\u007F'
                && (trueType != null ? trueType.TryGetGlyphId(scalar, out glyphId) : cff!.TryGetGlyphId(scalar, out glyphId))
                && glyphId > 0;
        }
        return true;
    }

    /// <summary>
    /// Finds text-run scalars that are not covered by a caller-supplied embedded TrueType or OpenType/CFF font program.
    /// Explicit PDF line-break and tab runs are treated as layout controls rather than literal text.
    /// </summary>
    /// <param name="runs">Text runs to inspect.</param>
    /// <param name="trueTypeFont">TrueType or OpenType/CFF font bytes that will be embedded for generated PDF text.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="fontName">Optional display name used in diagnostic messages.</param>
    /// <returns>Missing-glyph diagnostics in run order.</returns>
    public static IReadOnlyList<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontTextRuns(IEnumerable<PdfTextRun> runs, byte[] trueTypeFont, string source = "", string? fontName = null) {
        Guard.NotNull(runs, nameof(runs));
        Guard.NotNull(trueTypeFont, nameof(trueTypeFont));
        PdfTrueTypeFontProgram? font = null;
        PdfOpenTypeCffFontProgram? cffFont = null;
        string resolvedFontName;
        if (IsOpenTypeCffFontData(trueTypeFont)) {
            cffFont = PdfFontProgramCache.GetOpenTypeCff(trueTypeFont, fontName);
            resolvedFontName = string.IsNullOrWhiteSpace(fontName) ? cffFont.FontName : fontName!;
        } else {
            font = PdfFontProgramCache.GetTrueType(trueTypeFont, fontName);
            resolvedFontName = string.IsNullOrWhiteSpace(fontName) ? font.FontName : fontName!;
        }

        var diagnostics = new List<PdfTextEncodingDiagnostic>();

        foreach (PdfTextRun run in runs) {
            if (run == null || IsLayoutControlRun(run)) {
                continue;
            }

            diagnostics.AddRange(font != null
                ? AnalyzeEmbeddedFontTextCore(run.Text, font, source, resolvedFontName)
                : AnalyzeEmbeddedFontTextCore(run.Text, cffFont!, source, resolvedFontName));
        }

        return diagnostics;
    }

    /// <summary>
    /// Finds text that currently requires shaping, bidirectional layout, mark positioning, or script-specific line breaking beyond OfficeIMO.Pdf's scalar text path.
    /// </summary>
    /// <param name="text">Text to inspect.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <returns>Advanced text layout diagnostics in source order, with one diagnostic per detected limitation.</returns>
    public static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayout(string text, string source = "") {
        Guard.NotNull(text, nameof(text));
        return AnalyzeAdvancedTextLayoutPart(text, source, indexOffset: 0);
    }

    /// <summary>Analyzes a part of a run; <paramref name="indexOffset"/> is where the part starts in the run.</summary>
    internal static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayoutPart(string text, string source, int indexOffset) =>
        (IReadOnlyList<PdfTextShapingDiagnostic>?)AnalyzeAdvancedTextLayoutCore(text, source, indexOffset) ?? Array.Empty<PdfTextShapingDiagnostic>();

    // Most text has no finding, so the list is created by the first one; null means none.
    private static List<PdfTextShapingDiagnostic>? AnalyzeAdvancedTextLayoutCore(string text, string source, int indexOffset) {
        List<PdfTextShapingDiagnostic>? diagnostics = null;

        for (int index = 0; index < text.Length;) {
            int scalarStart = index;
            int sourceIndex = scalarStart + indexOffset;
            int scalar = ReadScalar(text, ref index);
            // Every condition below starts at U+0300 (combining marks) or later.
            if (scalar < 0x0300) continue;

            if (OfficeTextElements.IsRightToLeftScalar(scalar)) {
                AddFirstDiagnostic(
                    ref diagnostics,
                    source,
                    sourceIndex,
                    scalar,
                    "right-to-left",
                    "unsupported-bidirectional-text-layout",
                    "Text contains right-to-left scalar " + FormatCodePoint(scalar) + " at index " + sourceIndex.ToString(CultureInfo.InvariantCulture) + ". OfficeIMO.Pdf writes generated text through a simplified left-to-right scalar path today; use a shaped/bidirectional source or review the visual output until advanced text layout support is added.");
            }

            if (TryGetComplexScriptName(scalar, out string complexScript)) {
                AddFirstDiagnostic(
                    ref diagnostics,
                    source,
                    sourceIndex,
                    scalar,
                    complexScript,
                    "unsupported-complex-script-shaping",
                    "Text contains " + complexScript + " scalar " + FormatCodePoint(scalar) + " at index " + sourceIndex.ToString(CultureInfo.InvariantCulture) + ". OfficeIMO.Pdf does not apply OpenType shaping, contextual forms, or ligature substitution yet, so generated output may be visually simplified even when the font covers the glyph.");
            }

            if (IsCombiningMarkOrJoiner(scalar)) {
                AddFirstDiagnostic(
                    ref diagnostics,
                    source,
                    sourceIndex,
                    scalar,
                    "combining-mark-or-joiner",
                    "unsupported-mark-positioning-or-joiner-shaping",
                    "Text contains combining mark or joiner " + FormatCodePoint(scalar) + " at index " + sourceIndex.ToString(CultureInfo.InvariantCulture) + ". OfficeIMO.Pdf does not apply mark positioning, glyph joining, or joiner-driven shaping yet, so generated output may be visually simplified.");
            }

            if (TryGetScriptLineBreakingName(scalar, out string lineBreakingScript)) {
                AddFirstDiagnostic(
                    ref diagnostics,
                    source,
                    sourceIndex,
                    scalar,
                    lineBreakingScript,
                    "unsupported-script-specific-line-breaking",
                    "Text contains " + lineBreakingScript + " scalar " + FormatCodePoint(scalar) + " at index " + sourceIndex.ToString(CultureInfo.InvariantCulture) + ". OfficeIMO.Pdf has CJK-style and callback-based break support, but not dictionary/script-specific line breaking for this script yet.");
            }
        }

        return diagnostics;
    }

    // Each code is reported once per text. The list holds exactly the codes reported so far, so it
    // serves as the duplicate check and plain text needs no set.
    private static void AddFirstDiagnostic(ref List<PdfTextShapingDiagnostic>? diagnostics, string source, int index, int scalar, string script, string code, string message) {
        if (diagnostics != null) {
            for (int i = 0; i < diagnostics.Count; i++) {
                if (string.Equals(diagnostics[i].Code, code, StringComparison.Ordinal)) return;
            }
        }
        (diagnostics ??= new List<PdfTextShapingDiagnostic>()).Add(new PdfTextShapingDiagnostic(source, index, scalar, script, code, message, false));
    }

    /// <summary>
    /// Finds text that currently requires advanced layout support, including font-specific OpenType substitution and positioning features.
    /// </summary>
    /// <param name="text">Text to inspect.</param>
    /// <param name="fontData">OpenType or TrueType font bytes used for the generated text.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="fontName">Optional configured font name used in diagnostic messages.</param>
    /// <returns>Advanced text layout diagnostics in source order, with one diagnostic per detected limitation.</returns>
    public static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayout(string text, byte[] fontData, string source = "", string? fontName = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(fontData, nameof(fontData));
        return AnalyzeAdvancedTextLayout(text, fontData, source, fontName, indexOffset: 0);
    }

    internal static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayout(string text, byte[] fontData, string source, string? fontName, int indexOffset) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(fontData, nameof(fontData));
        PdfOpenTypeFontInspector.TryInspect(fontData, out PdfOpenTypeFontInfo? info, out _, fontName);
        return AnalyzeAdvancedTextLayout(text, info, source, indexOffset);
    }

    internal static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayout(string text, PdfTrueTypeFontProgram font, string source = "", int indexOffset = 0, OfficeTextFeatureSettings? featureSettings = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(font, nameof(font));
        PdfOpenTypeFontInfo? info = GetLayoutInfo(font.SharedIdentity, font.FontDataForInspection, font.FontName);
        return AnalyzeAdvancedTextLayout(text, info, source, indexOffset, featureSettings);
    }

    internal static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayout(string text, PdfOpenTypeCffFontProgram font, string source = "", int indexOffset = 0, OfficeTextFeatureSettings? featureSettings = null) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(font, nameof(font));
        PdfOpenTypeFontInfo? info = GetLayoutInfo(font.SharedIdentity, font.FontDataForInspection, font.FontName);
        return AnalyzeAdvancedTextLayout(text, info, source, indexOffset, featureSettings);
    }

    private static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayout(string text, PdfOpenTypeFontInfo? info, string source, int indexOffset, OfficeTextFeatureSettings? featureSettings = null) {
        // The core list is created for this call, so it is extended in place rather than copied.
        List<PdfTextShapingDiagnostic>? diagnostics = AnalyzeAdvancedTextLayoutCore(text, source, indexOffset);
        if (info != null) AddFontLayoutDiagnostics(text, info, ref diagnostics, source, indexOffset, featureSettings);
        return (IReadOnlyList<PdfTextShapingDiagnostic>?)diagnostics ?? Array.Empty<PdfTextShapingDiagnostic>();
    }

    /// <summary>
    /// Finds text runs that currently require shaping, bidirectional layout, mark positioning, or script-specific line breaking beyond OfficeIMO.Pdf's scalar text path.
    /// Explicit PDF line-break and tab runs are treated as layout controls rather than literal text.
    /// </summary>
    /// <param name="runs">Text runs to inspect.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <returns>Advanced text layout diagnostics in run order.</returns>
    public static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayoutRuns(IEnumerable<PdfTextRun> runs, string source = "") {
        Guard.NotNull(runs, nameof(runs));
        var diagnostics = new List<PdfTextShapingDiagnostic>();

        foreach (PdfTextRun run in runs) {
            if (run == null || IsLayoutControlRun(run)) {
                continue;
            }

            diagnostics.AddRange(AnalyzeAdvancedTextLayout(run.Text, source));
        }

        return diagnostics;
    }

    /// <summary>
    /// Finds text runs that currently require advanced layout support, including font-specific OpenType substitution and positioning features.
    /// Explicit PDF line-break and tab runs are treated as layout controls rather than literal text.
    /// </summary>
    /// <param name="runs">Text runs to inspect.</param>
    /// <param name="fontData">OpenType or TrueType font bytes used for the generated text.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <param name="fontName">Optional configured font name used in diagnostic messages.</param>
    /// <returns>Advanced text layout diagnostics in run order.</returns>
    public static IReadOnlyList<PdfTextShapingDiagnostic> AnalyzeAdvancedTextLayoutRuns(IEnumerable<PdfTextRun> runs, byte[] fontData, string source = "", string? fontName = null) {
        Guard.NotNull(runs, nameof(runs));
        Guard.NotNull(fontData, nameof(fontData));
        var diagnostics = new List<PdfTextShapingDiagnostic>();
        var reportedCodes = new HashSet<string>(StringComparer.Ordinal);
        PdfOpenTypeFontInfo? info = null;
        if (!PdfOpenTypeFontInspector.TryInspect(fontData, out info, out _, fontName)) {
            info = null;
        }

        foreach (PdfTextRun run in runs) {
            if (run == null || IsLayoutControlRun(run)) {
                continue;
            }

            foreach (PdfTextShapingDiagnostic diagnostic in AnalyzeAdvancedTextLayout(run.Text, source)) {
                if (reportedCodes.Add(diagnostic.Code)) {
                    diagnostics.Add(diagnostic);
                }
            }

            if (info != null) {
                List<PdfTextShapingDiagnostic>? target = diagnostics;
                AddFontLayoutDiagnostics(run.Text, info, ref target, source, indexOffset: 0, featureSettings: run.FeatureSettings);
            }
        }

        return diagnostics;
    }

    /// <summary>
    /// Plans how generated text can be split across embedded font candidates before rendering.
    /// </summary>
    /// <param name="text">Text to inspect.</param>
    /// <param name="candidates">Candidate fonts in priority order.</param>
    /// <param name="source">Optional caller-provided source label such as a block, field, sheet, slide, or converter area.</param>
    /// <returns>A fallback plan with covered text segments and missing-glyph diagnostics.</returns>
    public static PdfTextFallbackPlan PlanEmbeddedFontFallbackText(string text, IEnumerable<PdfEmbeddedFontFallbackCandidate> candidates, string source) =>
        PlanEmbeddedFontFallbackText(text, candidates, source, PdfTextShapingMode.UnicodeScalar);

    /// <summary>Plans embedded-font fallback text with an explicit text shaping mode.</summary>
    public static PdfTextFallbackPlan PlanEmbeddedFontFallbackText(string text, IEnumerable<PdfEmbeddedFontFallbackCandidate> candidates, string source = "", PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar) =>
        PlanEmbeddedFontFallbackText(text, candidates, source, shapingMode, requireVariationSelectors: false);

    /// <summary>Plans fallback text, leaving a character uncovered when <paramref name="requireVariationSelectors"/> is set and no font has the selector after it.</summary>
    internal static PdfTextFallbackPlan PlanEmbeddedFontFallbackText(string text, IEnumerable<PdfEmbeddedFontFallbackCandidate> candidates, string source, PdfTextShapingMode shapingMode, bool requireVariationSelectors) {
        Guard.NotNull(text, nameof(text));
        Guard.NotNull(candidates, nameof(candidates));

        // The plan keeps the candidates for styled runs, so a later change to the caller's list cannot reach it.
        IReadOnlyList<PdfEmbeddedFontFallbackCandidate> candidateList = candidates.ToArray();
        List<EmbeddedFontFallbackProgram> fonts = BuildFallbackPrograms(candidateList);
        if (fonts.Count == 0) {
            throw new ArgumentException("At least one embedded font fallback candidate is required.", nameof(candidates));
        }

        var segments = new List<PdfTextFallbackSegment>();
        var diagnostics = new List<PdfTextEncodingDiagnostic>();
        int segmentStart = -1;
        int segmentFontIndex = -1;
        string segmentFontName = string.Empty;
        int index = 0;

        void FlushSegment(int endIndex) {
            if (segmentStart < 0 || endIndex <= segmentStart) {
                return;
            }

            segments.Add(new PdfTextFallbackSegment(
                text.Substring(segmentStart, endIndex - segmentStart),
                segmentStart,
                endIndex - segmentStart,
                segmentFontIndex,
                segmentFontName));
            segmentStart = -1;
            segmentFontIndex = -1;
            segmentFontName = string.Empty;
        }

        while (index < text.Length) {
            int scalarStart = index;
            int scalar = ReadScalar(text, ref index);
            if (scalar == '\n' || scalar == '\r' || scalar == '\t') {
                FlushSegment(scalarStart);
                continue;
            }

            if (scalar < ' ' || scalar == '\u007F') {
                FlushSegment(scalarStart);
                diagnostics.Add(CreateDiagnostic(text, scalarStart, source));
                continue;
            }

            int fontIndex = FindCoveringFont(
                fonts,
                text,
                scalarStart,
                shapingMode,
                out int coveredLength,
                segmentFontIndex,
                allowCharacterWithoutSelector: !requireVariationSelectors);
            if (fontIndex < 0) {
                FlushSegment(scalarStart);
                int uncoveredElementEnd = scalarStart + Math.Max(coveredLength, index - scalarStart);
                if (scalar <= char.MaxValue && char.IsWhiteSpace((char)scalar)) {
                    index = uncoveredElementEnd;
                    continue;
                }
                diagnostics.Add(CreateEmbeddedFallbackElementDiagnostic(text, scalarStart, uncoveredElementEnd, source, fonts));
                index = uncoveredElementEnd;
                continue;
            }

            if (segmentStart < 0) {
                segmentStart = scalarStart;
                segmentFontIndex = fontIndex;
                segmentFontName = fonts[fontIndex].FontName;
            } else if (segmentFontIndex != fontIndex) {
                FlushSegment(scalarStart);
                segmentStart = scalarStart;
                segmentFontIndex = fontIndex;
                segmentFontName = fonts[fontIndex].FontName;
            }

            index = scalarStart + coveredLength;
        }

        FlushSegment(text.Length);
        return new PdfTextFallbackPlan(text, segments, diagnostics, candidateList);
    }

    private delegate bool TryGetSelectedTextLength(string text, int index, out int length);

    private static List<PdfTextEncodingDiagnostic> AnalyzeGeneratedTextWithFallback(
        string text,
        PdfEmbeddedFontFallbackSet fallbackSet,
        string source,
        string location,
        int? runIndex,
        PdfTextShapingMode shapingMode,
        TryGetSelectedTextLength tryGetSelectedTextLength) {
        // A fallback set's candidates are fixed at construction, and generated text checks it for every encoded run.
        List<EmbeddedFontFallbackProgram> fallbackFonts = FallbackProgramsBySet.GetValue(fallbackSet,
            static set => BuildFallbackPrograms(set.Candidates));
        var diagnostics = new List<PdfTextEncodingDiagnostic>();
        int previousFallbackFontIndex = -1;

        for (int index = 0; index < text.Length;) {
            int scalarStart = index;
            int scalar = ReadScalar(text, ref index);
            if (scalar == '\n' || scalar == '\r' || scalar == '\t' || scalar == '\u200B') {
                previousFallbackFontIndex = -1;
                continue;
            }

            if (tryGetSelectedTextLength(text, scalarStart, out int selectedLength)) {
                previousFallbackFontIndex = -1;
                index = scalarStart + selectedLength;
                continue;
            }

            if (scalar < ' ' || scalar == '\u007F') {
                previousFallbackFontIndex = -1;
                diagnostics.Add(CreateDiagnostic(text, scalarStart, source, location, runIndex));
                continue;
            }

            int fallbackFontIndex = FindCoveringFont(
                fallbackFonts,
                text,
                scalarStart,
                shapingMode,
                out int fallbackCoveredLength,
                previousFallbackFontIndex);
            if (fallbackFontIndex < 0) {
                previousFallbackFontIndex = -1;
                int elementEnd = scalarStart + Math.Max(fallbackCoveredLength, index - scalarStart);
                diagnostics.Add(CreateEmbeddedFallbackElementDiagnostic(text, scalarStart, elementEnd, source, fallbackFonts, location, runIndex));
                index = elementEnd;
            } else {
                previousFallbackFontIndex = fallbackFontIndex;
                index = scalarStart + fallbackCoveredLength;
            }
        }

        return diagnostics;
    }

    private static bool TryGetWinAnsiCoveredTextElementLength(string text, int index, out int length) {
        string textElement = OfficeTextElements.NextTextElement(text, index);
        length = textElement.Length;
        return PdfWinAnsiEncoding.CanEncode(textElement, out _);
    }

    private static bool TryGetCoveredTextLength(string text, int index, PdfTrueTypeFontProgram fontProgram, PdfTextShapingMode shapingMode, out int length) {
        if (TrySkipCoveredLatinLigature(text, index, shapingMode, fontProgram, out length)) {
            return true;
        }

        int endIndex = index;
        int scalar = ReadScalar(text, ref endIndex);
        length = endIndex - index;
        return fontProgram.TryGetGlyphId(scalar, out int glyphId) && glyphId > 0;
    }

    private static bool TryGetCoveredTextLength(string text, int index, PdfOpenTypeCffFontProgram fontProgram, PdfTextShapingMode shapingMode, out int length) {
        if (TrySkipCoveredLatinLigature(text, index, shapingMode, fontProgram, out length)) {
            return true;
        }

        int endIndex = index;
        int scalar = ReadScalar(text, ref endIndex);
        length = endIndex - index;
        return fontProgram.TryGetGlyphId(scalar, out int glyphId) && glyphId > 0;
    }

    private static bool IsLayoutControlRun(PdfTextRun run) =>
        string.Equals(run.Text, "\n", StringComparison.Ordinal) ||
        string.Equals(run.Text, "\t", StringComparison.Ordinal);

    private static List<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontTextCore(string text, PdfTrueTypeFontProgram font, string source, string fontName, PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, PdfTextShapingOptions? shapingOptions = null) {
        // Rendering resolves the shaping mode per text; the preflight checks the same route.
        shapingMode = PdfTextShapingOptions.EffectiveShapingMode(shapingMode, text);
        shapingOptions = shapingOptions?.ForText(text, font.SharedIdentity, font.FontDataForInspection);
        // The raw preflight can cover a sequence with a presentation glyph
        // even when an individual letter has no entry in the cmap.
        if (shapingOptions?.ShapingMode == PdfTextShapingMode.LatinLigatures) shapingMode = PdfTextShapingMode.LatinLigatures;
        List<PdfTextEncodingDiagnostic> diagnostics = AnalyzeEmbeddedFontOutlineText(text, font, source, fontName, shapingMode, shapingOptions);
        return font.HasBitmapColorGlyphs
            ? AddUnpaintableColorGlyphDiagnostics(text, font, diagnostics,
                shapingOptions ?? PdfTextShapingOptions.ForDiagnostics(source, fontName, shapingMode), source, fontName, null, null)
            : diagnostics;
    }

    // Callers check HasBitmapColorGlyphs first, so ordinary fonts skip the shaping below.
    // A color glyph whose artwork cannot be painted often has no outline either. Check the glyphs the shaped run
    // paints, so a ligature decides for its whole sequence, and report each at the source
    // position it covers unless that position already has a diagnostic. Rendering removes
    // U+200B before shaping, which can join a sequence it split, so the check shapes that text.
    private static List<PdfTextEncodingDiagnostic> AddUnpaintableColorGlyphDiagnostics(string text, PdfTrueTypeFontProgram font,
        List<PdfTextEncodingDiagnostic> diagnostics, PdfTextShapingOptions shaping, string source, string fontName,
        string? location, int? runIndex) {
        string shaped = PdfWriter.WithoutOptionalBreaks(text);
        int[]? sourceIndexes = shaped.Length == text.Length ? null : MapOptionalBreakFreeIndexes(text, shaped.Length);
        var reported = new HashSet<int>(diagnostics.Select(static diagnostic => diagnostic.Index));
        bool added = false;
        foreach (PdfGlyphInfo glyph in font.ShapeText(shaped, shaping).Glyphs) {
            if (glyph.TextIndex >= shaped.Length || !font.IsUnpaintableColorGlyph(glyph.GlyphId)) continue;
            int start = sourceIndexes?[glyph.TextIndex] ?? glyph.TextIndex;
            if (!reported.Add(start)) continue;
            PdfTextEncodingDiagnostic diagnostic = CreateUnpaintableColorGlyphDiagnostic(start, char.ConvertToUtf32(text, start), source, fontName);
            diagnostics.Add(location == null ? diagnostic : diagnostic.WithRunLocation(location, runIndex));
            added = true;
        }
        if (added) diagnostics.Sort((left, right) => left.Index.CompareTo(right.Index));
        return diagnostics;
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontOutlineText(string text, PdfTrueTypeFontProgram font, string source, string fontName, PdfTextShapingMode shapingMode, PdfTextShapingOptions? shapingOptions) {
        PdfTextShapingOptions descriptor = shapingOptions ?? PdfTextShapingOptions.ForDiagnostics(source, fontName, shapingMode);
        if (TryAnalyzeCompleteManagedRun(text, font, descriptor, string.Empty, null, out List<PdfTextEncodingDiagnostic> complete)) return complete;
        // The exact descriptor belongs only to the admitted complete-managed
        // proof above. Raw coverage keeps the original scalar diagnostic owner
        // and must not execute an arbitrary provider or apply its features.
        bool scalarCoverage = shapingMode == PdfTextShapingMode.UnicodeScalar;
        if (scalarCoverage && font.HasVerifiedScalarCoverage(text)) return new List<PdfTextEncodingDiagnostic>();
        PdfTextShapingOptions raw = PdfTextShapingOptions.ForDiagnostics(source, fontName, shapingMode);
        List<PdfTextEncodingDiagnostic> diagnostics;
        if (shapingMode is PdfTextShapingMode.UnicodeScalar or PdfTextShapingMode.LatinLigatures) {
            // These raw modes cannot select a provider; coverage needs no glyph run.
            diagnostics = PdfUnicodeScalarTextShaper.AnalyzeRawDiagnostics(text, font, raw);
        } else {
            // OpenType/default-managed paths retain their shaping and coverage decisions.
            PdfGlyphRun glyphRun = font.ShapeText(text, raw);
            diagnostics = glyphRun.Diagnostics.Count == 0
                ? new List<PdfTextEncodingDiagnostic>() : glyphRun.Diagnostics.ToList();
        }
        if (scalarCoverage && diagnostics.Count == 0) font.RememberVerifiedScalarCoverage(text);
        return diagnostics;
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontTextCore(string text, PdfOpenTypeCffFontProgram font, string source, string fontName, PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, PdfTextShapingOptions? shapingOptions = null) {
        shapingMode = PdfTextShapingOptions.EffectiveShapingMode(shapingMode, text);
        shapingOptions = shapingOptions?.ForText(text, font.SharedIdentity, font.FontDataForInspection);
        // The raw preflight can cover a sequence with a presentation glyph
        // even when an individual letter has no entry in the cmap.
        if (shapingOptions?.ShapingMode == PdfTextShapingMode.LatinLigatures) shapingMode = PdfTextShapingMode.LatinLigatures;
        PdfTextShapingOptions descriptor = shapingOptions ?? PdfTextShapingOptions.ForDiagnostics(source, fontName, shapingMode);
        if (TryAnalyzeCompleteManagedRun(text, font, descriptor, string.Empty, null, out List<PdfTextEncodingDiagnostic> complete)) return complete;
        var diagnostics = new List<PdfTextEncodingDiagnostic>();
        for (int index = 0; index < text.Length;) {
            int scalarStart = index;
            if (TrySkipCoveredLatinLigature(text, scalarStart, shapingMode, font, out int ligatureLength)) {
                index += ligatureLength;
                continue;
            }

            int scalar = ReadScalar(text, ref index);
            if (scalar == '\n' || scalar == '\r' || scalar == '\t') {
                continue;
            }

            if (scalar < ' ' || scalar == '\u007F') {
                diagnostics.Add(CreateControlCharacterDiagnostic(scalarStart, scalar, source));
                continue;
            }

            if (!font.TryGetGlyphId(scalar, out int glyphId) || glyphId <= 0) {
                diagnostics.Add(CreateEmbeddedCffFontDiagnostic(scalarStart, scalar, source, fontName));
            }
        }

        return diagnostics;
    }

    // The source index of each UTF-16 unit that remains once optional breaks are removed.
    private static int[] MapOptionalBreakFreeIndexes(string text, int length) {
        var indexes = new int[length];
        int next = 0;
        for (int index = 0; index < text.Length; index++) {
            if (!PdfWriter.IsOptionalBreak(text[index])) indexes[next++] = index;
        }
        return indexes;
    }

    private static string AppendRunLocation(string location, int runIndex) {
        if (string.IsNullOrWhiteSpace(location)) {
            return string.Empty;
        }

        return location + ".Run[" + runIndex.ToString(CultureInfo.InvariantCulture) + "]";
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontText(string text, PdfTrueTypeFontProgram fontProgram, string source, string location, int? runIndex, PdfTextShapingMode shapingMode, PdfTextShapingOptions? shapingOptions = null) {
        shapingMode = PdfTextShapingOptions.EffectiveShapingMode(shapingMode, text);
        shapingOptions = shapingOptions?.ForText(text, fontProgram.SharedIdentity, fontProgram.FontDataForInspection);
        List<PdfTextEncodingDiagnostic> diagnostics =
            AnalyzeEmbeddedFontOutlineText(text, fontProgram, source, location, runIndex, shapingMode, shapingOptions);
        return fontProgram.HasBitmapColorGlyphs
            ? AddUnpaintableColorGlyphDiagnostics(text, fontProgram, diagnostics,
                shapingOptions ?? PdfTextShapingOptions.ForDiagnostics(source, fontProgram.FontName, shapingMode),
                source, fontProgram.FontName, location, runIndex)
            : diagnostics;
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontOutlineText(string text, PdfTrueTypeFontProgram fontProgram, string source, string location, int? runIndex, PdfTextShapingMode shapingMode, PdfTextShapingOptions? shapingOptions) {
        string sourceText = text;
        text = PdfWriter.WithoutOptionalBreaks(text);
        PdfTextShapingOptions descriptor = shapingOptions ?? PdfTextShapingOptions.ForDiagnostics(source, fontProgram.FontName, shapingMode);
        if (TryAnalyzeCompleteManagedRun(text, fontProgram, descriptor, location, runIndex, out List<PdfTextEncodingDiagnostic> complete, generatedLayout: true))
            return sourceText.Length == text.Length ? complete
                : PdfWriter.RestoreOptionalBreakDiagnosticIndices(sourceText, complete).ToList();
        var diagnostics = new List<PdfTextEncodingDiagnostic>();

        int index = 0;
        while (index < text.Length) {
            char ch = text[index];
            if (ch == '\n' || ch == '\r' || ch == '\t' || ch == '\u200B') {
                index++;
                continue;
            }

            int scalarStart = index;
            if (TrySkipCoveredLatinLigature(text, scalarStart, shapingMode, fontProgram, out int ligatureLength)) {
                index += ligatureLength;
                continue;
            }

            int scalar = ReadScalar(text, ref index);
            if (!fontProgram.TryGetGlyphId(scalar, out _)) {
                diagnostics.Add(CreateDiagnostic(
                    text,
                    scalarStart,
                    source,
                    location,
                    runIndex,
                    "embedded TrueType font '" + fontProgram.FontName + "'",
                    "Choose a font that contains this glyph or configure a fallback before rendering."));
            }
        }

        return sourceText.Length == text.Length ? diagnostics
            : PdfWriter.RestoreOptionalBreakDiagnosticIndices(sourceText, diagnostics).ToList();
    }

    private static List<PdfTextEncodingDiagnostic> AnalyzeEmbeddedFontText(string text, PdfOpenTypeCffFontProgram fontProgram, string source, string location, int? runIndex, PdfTextShapingMode shapingMode, PdfTextShapingOptions? shapingOptions = null) {
        shapingMode = PdfTextShapingOptions.EffectiveShapingMode(shapingMode, text);
        shapingOptions = shapingOptions?.ForText(text, fontProgram.SharedIdentity, fontProgram.FontDataForInspection);
        string sourceText = text;
        text = PdfWriter.WithoutOptionalBreaks(text);
        PdfTextShapingOptions descriptor = shapingOptions ?? PdfTextShapingOptions.ForDiagnostics(source, fontProgram.FontName, shapingMode);
        if (TryAnalyzeCompleteManagedRun(text, fontProgram, descriptor, location, runIndex, out List<PdfTextEncodingDiagnostic> complete, generatedLayout: true))
            return sourceText.Length == text.Length ? complete
                : PdfWriter.RestoreOptionalBreakDiagnosticIndices(sourceText, complete).ToList();
        var diagnostics = new List<PdfTextEncodingDiagnostic>();

        int index = 0;
        while (index < text.Length) {
            char ch = text[index];
            if (ch == '\n' || ch == '\r' || ch == '\t' || ch == '\u200B') {
                index++;
                continue;
            }

            int scalarStart = index;
            if (TrySkipCoveredLatinLigature(text, scalarStart, shapingMode, fontProgram, out int ligatureLength)) {
                index += ligatureLength;
                continue;
            }

            int scalar = ReadScalar(text, ref index);
            if (!fontProgram.TryGetGlyphId(scalar, out int glyphId) || glyphId <= 0) {
                diagnostics.Add(CreateDiagnostic(
                    text,
                    scalarStart,
                    source,
                    location,
                    runIndex,
                    "embedded OpenType/CFF font '" + fontProgram.FontName + "'",
                    "Choose a font that contains this glyph or configure a fallback before rendering."));
            }
        }

        return sourceText.Length == text.Length ? diagnostics
            : PdfWriter.RestoreOptionalBreakDiagnosticIndices(sourceText, diagnostics).ToList();
    }

    private static bool TrySkipCoveredLatinLigature(string text, int index, PdfTextShapingMode shapingMode, PdfTrueTypeFontProgram fontProgram, out int ligatureLength) {
        ligatureLength = 0;
        if (shapingMode != PdfTextShapingMode.LatinLigatures ||
            !OfficeTextLigatures.TryGetLatinPresentationForm(text, index, out int ligatureScalar, out ligatureLength) ||
            !fontProgram.TryGetLigatureGlyphId(ligatureScalar, out int glyphId) ||
            glyphId <= 0) {
            ligatureLength = 0;
            return false;
        }

        return true;
    }

    private static bool TrySkipCoveredLatinLigature(string text, int index, PdfTextShapingMode shapingMode, PdfOpenTypeCffFontProgram fontProgram, out int ligatureLength) {
        ligatureLength = 0;
        if (shapingMode != PdfTextShapingMode.LatinLigatures ||
            !OfficeTextLigatures.TryGetLatinPresentationForm(text, index, out int ligatureScalar, out ligatureLength) ||
            !fontProgram.TryGetLigatureGlyphId(ligatureScalar, out int glyphId) ||
            glyphId <= 0) {
            ligatureLength = 0;
            return false;
        }

        return true;
    }

    private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<PdfEmbeddedFontFallbackSet, List<EmbeddedFontFallbackProgram>> FallbackProgramsBySet = new();

    private static List<EmbeddedFontFallbackProgram> BuildFallbackPrograms(IEnumerable<PdfEmbeddedFontFallbackCandidate> candidates) {
        var fonts = new List<EmbeddedFontFallbackProgram>();
        foreach (PdfEmbeddedFontFallbackCandidate candidate in candidates) {
            if (candidate == null) {
                throw new ArgumentException("Embedded font fallback candidates cannot contain null entries.", nameof(candidates));
            }

            fonts.Add(new EmbeddedFontFallbackProgram(candidate));
        }

        return fonts;
    }

    private static EmbeddedFontFallbackProgramBox CreateFallbackProgram(PdfEmbeddedFontFallbackCandidate candidate) {
        byte[] fontData = candidate.DataSnapshot;
        EmbeddedFontFallbackProgram program = IsOpenTypeCffFontData(fontData)
            ? new EmbeddedFontFallbackProgram(
                candidate.FontName,
                PdfFontProgramCache.GetOpenTypeCff(fontData, candidate.FontName),
                candidate.UnicodeRanges)
            : new EmbeddedFontFallbackProgram(
                candidate.FontName,
                PdfFontProgramCache.GetTrueType(fontData, candidate.FontName),
                candidate.UnicodeRanges);
        return new EmbeddedFontFallbackProgramBox(program);
    }

    private static int FindCoveringFont(IReadOnlyList<EmbeddedFontFallbackProgram> fonts, int scalar) {
        for (int index = 0; index < fonts.Count; index++) {
            if (fonts[index].TryGetGlyphId(scalar, out int glyphId) && glyphId > 0) {
                return index;
            }
        }

        return -1;
    }

    private static int FindCoveringFont(
        IReadOnlyList<EmbeddedFontFallbackProgram> fonts,
        string text,
        int textIndex,
        PdfTextShapingMode shapingMode,
        out int coveredLength,
        int contextualFontIndex = -1,
        bool allowCharacterWithoutSelector = false) {
        coveredLength = 0;
        if (shapingMode == PdfTextShapingMode.LatinLigatures &&
            OfficeTextLigatures.TryGetLatinPresentationForm(text, textIndex, out int ligatureScalar, out int ligatureLength)) {
            for (int index = 0; index < fonts.Count; index++) {
                if (fonts[index].TryGetLigatureGlyphId(
                    text,
                    textIndex,
                    ligatureLength,
                    ligatureScalar,
                    out int glyphId)
                    && glyphId > 0) {
                    coveredLength = ligatureLength;
                    return index;
                }

                // A font that has the letters keeps them. A ligature is no reason to move on to a later font.
                if (CoversTextElement(fonts[index], text, textIndex, ligatureLength)) break;
            }
        }

        string textElement = OfficeTextElements.NextTextElement(text, textIndex);
        int elementLength = textElement.Length;
        int endIndex = textIndex;
        int scalar = ReadScalar(text, ref endIndex);
        if (contextualFontIndex >= 0
            && contextualFontIndex < fonts.Count
            && elementLength == endIndex - textIndex
            && char.IsWhiteSpace(text, textIndex)
            && fonts[contextualFontIndex].TryGetGlyphIdIgnoringUnicodeRanges(
                scalar,
                out int whitespaceGlyphId)
            && whitespaceGlyphId > 0) {
            coveredLength = elementLength;
            return contextualFontIndex;
        }
        coveredLength = elementLength;
        for (int fontIndex = 0; fontIndex < fonts.Count; fontIndex++) {
            if (CoversTextElement(fonts[fontIndex], text, textIndex, elementLength)) {
                return fontIndex;
            }
        }

        // The writer draws the character alone where no font has the variation selector after it.
        if (!allowCharacterWithoutSelector) return -1;
        string character = OfficeTextElements.RemoveVariationSelectors(textElement);
        return character.Length == 0 || character.Length == elementLength
            ? -1
            : FindCoveringFont(fonts, character, 0, shapingMode, out _);
    }

    private static bool CoversTextElement(
        EmbeddedFontFallbackProgram font,
        string text,
        int textIndex,
        int textLength) {
        int end = textIndex + textLength;
        for (int index = textIndex; index < end;) {
            int scalar = ReadScalar(text, ref index);
            if (!font.TryGetGlyphId(scalar, out int glyphId) || glyphId <= 0) {
                return false;
            }
        }
        return true;
    }

    private static PdfTextEncodingDiagnostic CreateDiagnostic(string text, int index, string source) {
        return CreateDiagnostic(text, index, source, string.Empty, null);
    }

    private static PdfStandardFont ResolveRunFont(PdfStandardFont baseFont, PdfTextRun run) {
        PdfStandardFont font = run.StandardFont ?? baseFont;
        if (run.Bold && run.Italic) {
            return PdfStandardFontMapper.GetStyledFont(font, bold: true, italic: true);
        }

        if (run.Bold) {
            return PdfStandardFontMapper.GetStyledFont(font, bold: true, italic: false);
        }

        if (run.Italic) {
            return PdfStandardFontMapper.GetStyledFont(font, bold: false, italic: true);
        }

        return font;
    }

    private static PdfTextEncodingDiagnostic CreateDiagnostic(string text, int index, string source, string location, int? runIndex) {
        return CreateDiagnostic(text, index, source, location, runIndex, string.Empty, string.Empty);
    }

    private static PdfTextEncodingDiagnostic CreateDiagnostic(string text, int index, string source, string location, int? runIndex, string encoding, string remediation) {
        char ch = text[index];
        bool isSurrogatePair = char.IsHighSurrogate(ch) && index + 1 < text.Length && char.IsLowSurrogate(text[index + 1]);
        int codePointValue = isSurrogatePair ? char.ConvertToUtf32(ch, text[index + 1]) : ch;
        string codePoint = "U+" + codePointValue.ToString(codePointValue <= 0xFFFF ? "X4" : "X", CultureInfo.InvariantCulture);
        bool isControlCharacter = ch < ' ' || ch == '\u007F';
        string display = isControlCharacter
            ? string.Empty
            : isSurrogatePair
                ? new string(new[] { ch, text[index + 1] })
                : ch.ToString();
        string diagnosticEncoding = string.IsNullOrWhiteSpace(encoding)
            ? isControlCharacter ? ControlCharacterEncodingDescription : WinAnsiEncodingDescription
            : encoding;
        string diagnosticRemediation = string.IsNullOrWhiteSpace(remediation)
            ? isControlCharacter ? ControlCharacterRemediation : WinAnsiGlyphRemediation
            : remediation;

        return new PdfTextEncodingDiagnostic(source, index, codePoint, display, isControlCharacter, diagnosticEncoding, diagnosticRemediation, location, runIndex);
    }

    internal static PdfTextEncodingDiagnostic CreateControlCharacterDiagnostic(int index, int scalar, string source) {
        string codePoint = FormatCodePoint(scalar);
        return new PdfTextEncodingDiagnostic(source, index, codePoint, string.Empty, isControlCharacter: true);
    }

    internal static PdfTextEncodingDiagnostic CreateEmbeddedFontDiagnostic(int index, int scalar, string source, string fontName) {
        string codePoint = FormatCodePoint(scalar);
        string display = GetDisplayText(scalar);
        string rendered = string.IsNullOrEmpty(display) ? string.Empty : " '" + display + "'";
        return new PdfTextEncodingDiagnostic(
            source,
            index,
            codePoint,
            display,
            isControlCharacter: false,
            code: "missing-embedded-font-glyph",
            messageFactory: diagnosticIndex => "Text contains character " + codePoint + rendered + " at index " + diagnosticIndex.ToString(CultureInfo.InvariantCulture) + " that is not covered by embedded TrueType font '" + fontName + "'. Configure a font that contains this glyph or split the run to a fallback font.");
    }

    private static PdfTextEncodingDiagnostic CreateUnpaintableColorGlyphDiagnostic(int index, int scalar, string source, string fontName) {
        string codePoint = FormatCodePoint(scalar);
        string display = GetDisplayText(scalar);
        string rendered = string.IsNullOrEmpty(display) ? string.Empty : " '" + display + "'";
        return new PdfTextEncodingDiagnostic(
            source,
            index,
            codePoint,
            display,
            isControlCharacter: false,
            code: "missing-embedded-font-glyph",
            messageFactory: diagnosticIndex => "Text contains character " + codePoint + rendered + " at index " + diagnosticIndex.ToString(CultureInfo.InvariantCulture) + " whose glyph in embedded TrueType font '" + fontName + "' has color artwork that cannot be painted and no outline. Use another font for it, such as Segoe UI Emoji or Noto Emoji.").AsUnpaintableColorGlyph();
    }

    private static PdfTextEncodingDiagnostic CreateEmbeddedCffFontDiagnostic(int index, int scalar, string source, string fontName) {
        string codePoint = FormatCodePoint(scalar);
        string display = GetDisplayText(scalar);
        string rendered = string.IsNullOrEmpty(display) ? string.Empty : " '" + display + "'";
        return new PdfTextEncodingDiagnostic(
            source,
            index,
            codePoint,
            display,
            isControlCharacter: false,
            code: "missing-embedded-font-glyph",
            messageFactory: diagnosticIndex => "Text contains character " + codePoint + rendered + " at index " + diagnosticIndex.ToString(CultureInfo.InvariantCulture) + " that is not covered by embedded OpenType/CFF font '" + fontName + "'. Configure a font that contains this glyph or split the run to a fallback font.");
    }

    // Every code in the list was reported once, so the list itself is the duplicate check.
    private static void AddDiagnostic(ref List<PdfTextShapingDiagnostic>? diagnostics, string source, int index, int scalar, string script, string code, string message, bool isCoveredByBuiltInShaping = false, bool optionalLatinLigature = false) {
        if (diagnostics != null) {
            for (int i = 0; i < diagnostics.Count; i++) {
                if (diagnostics[i].IsOptionalLatinLigature == optionalLatinLigature &&
                    string.Equals(diagnostics[i].Code, code, StringComparison.Ordinal)) return;
            }
        }
        (diagnostics ??= new List<PdfTextShapingDiagnostic>()).Add(new PdfTextShapingDiagnostic(source, index, scalar, script, code, message, isCoveredByBuiltInShaping, optionalLatinLigature));
    }

    private static void AddFontLayoutDiagnostics(string text, PdfOpenTypeFontInfo info, ref List<PdfTextShapingDiagnostic>? diagnostics, string source, int indexOffset, OfficeTextFeatureSettings? featureSettings = null) {
        // Preflight the same selected language-system lookups used by the shared shaper.
        // A rejected required feature or custom ligature need not contain ff/fi/fl, but it
        // only simplifies this run when it could start on one of the run's glyphs.
        OfficeTextFeatureSettings effectiveSettings = featureSettings ?? OfficeTextFeatureSettings.Default;
        bool usesCachedDefaultLookups = effectiveSettings.IsDefault;
        int latinInputIndex = usesCachedDefaultLookups ? -1 : OfficeOpenTypeSubstitution.FindLatinDefaultInputIndex(text, OfficeOpenTypeSubstitution.SelectsOptionalFeature(effectiveSettings));
        if (info.LatinSubstitution != null && (usesCachedDefaultLookups || latinInputIndex >= 0) &&
            !info.LatinSubstitution.CanApplyLatinDefaults(effectiveSettings, default)) {
            if (usesCachedDefaultLookups) latinInputIndex = OfficeOpenTypeSubstitution.FindLatinDefaultInputIndex(text);
            if (latinInputIndex >= 0 && info.LatinSubstitution.DeclinedLatinDefaultLookupMayApply(
                    MapRunGlyphs(text, info), effectiveSettings, default)) {
                AddDiagnostic(ref diagnostics, source, indexOffset + latinInputIndex, char.ConvertToUtf32(text, latinInputIndex),
                    "OpenType GSUB", "unsupported-font-ligature-substitution",
                    "Embedded font '" + info.FontName + "' selects an OpenType GSUB feature outside the managed shaping subset. Generated output may be visually simplified.",
                    optionalLatinLigature: info.LatinSubstitution.SelectsOnlyOptionalLatinLigatures(effectiveSettings));
            }
        }
        if (info.SelectsLatinLigatures(effectiveSettings)) {
            int ligatureIndex = FindLatinLigatureSequenceIndex(text);
            if (ligatureIndex >= 0) {
                int sourceIndex = ligatureIndex + indexOffset;
                int scalar = char.ConvertToUtf32(text, ligatureIndex);
                bool optional = info.LatinSubstitution?.SelectsOnlyOptionalLatinLigatures(effectiveSettings) == true;
                bool isCoveredByBuiltInShaping = optional && CoversPresentationForms(text, ligatureIndex, info, out _);
                AddDiagnostic(
                    ref diagnostics,
                    source,
                    sourceIndex,
                    scalar,
                    "OpenType GSUB ligature",
                    "unsupported-font-ligature-substitution",
                    "Text contains a Latin ligature sequence at index " + sourceIndex.ToString(CultureInfo.InvariantCulture) + ", and embedded font '" + info.FontName + "' advertises default Latin GSUB ligature features that this output path has not applied. Generated output may be visually simplified.",
                    isCoveredByBuiltInShaping,
                    optionalLatinLigature: optional);
            }
        }

        if (info.AdvertisesMarkPositioning) {
            for (int index = 0; index < text.Length;) {
                int scalarStart = index;
                int sourceIndex = scalarStart + indexOffset;
                int scalar = ReadScalar(text, ref index);
                if (!IsCombiningMarkOrJoiner(scalar)) {
                    continue;
                }

                AddDiagnostic(
                    ref diagnostics,
                    source,
                    sourceIndex,
                    scalar,
                    "OpenType GPOS mark",
                    "unsupported-font-mark-positioning",
                    "Text contains a combining mark or joiner at index " + sourceIndex.ToString(CultureInfo.InvariantCulture) + ", and embedded font '" + info.FontName + "' advertises GPOS mark positioning features. OfficeIMO.Pdf currently writes scalar glyph ids without applying OpenType mark positioning, so generated output may be visually simplified.");
                break;
            }
        }
    }

    /// <summary>Whether the font has a default Latin substitution that the managed shaper declines, which any of its text may report.</summary>
    internal static bool DeclinesLatinDefaults(PdfTrueTypeFontProgram font) =>
        GetLayoutInfo(font.SharedIdentity, font.FontDataForInspection, font.FontName)?.LatinSubstitution is { } substitution
        && !substitution.CanApplyLatinDefaults(OfficeTextFeatureSettings.Default, default);

    // Some fonts expose fi and friends only through GSUB, without U+FB01
    // and its neighbors in the cmap. Keep the presentation route when covered.
    internal static bool NeedsLatinSubstitution(string text, object identity, byte[] fontData, string fontName,
        out bool retainPresentationForms) {
        retainPresentationForms = false;
        int start = FindLatinLigatureSequenceIndex(text);
        if (start < 0) return false;
        PdfOpenTypeFontInfo? info = GetLayoutInfo(identity, fontData, fontName);
        if (info == null) return false;
        bool required = info.LatinSubstitution?.HasRequiredLatinFeature == true;
        if (!required && !info.AdvertisesDefaultLatinLigatures) return false;
        if (!required && CoversPresentationForms(text, start, info, out retainPresentationForms)) return false;
        // GSUB starts from individual characters. The scalar path can also
        // cover an overlapping suffix such as f + ﬂ when ﬄ is unavailable.
        for (int index = start; index < text.Length; index++) {
            if (text[index] is 'f' or 'i' or 'l' && !info.ContainsUnicodeScalar(text[index])) return false;
        }
        return true;
    }

    private static bool CoversPresentationForms(string text, int start, PdfOpenTypeFontInfo info, out bool anyCovered) {
        anyCovered = false;
        bool allCovered = true;
        for (int index = start; index < text.Length; index++) {
            if (!OfficeTextLigatures.TryGetLatinPresentationForm(text, index, out int scalar, out int length)) continue;
            if (info.ContainsUnicodeScalar(scalar)) {
                anyCovered = true;
                index += length - 1;
            } else {
                allCovered = false;
            }
            if (!allCovered && anyCovered) break;
        }
        return allCovered;
    }

    private static int FindLatinLigatureSequenceIndex(string text) {
        for (int index = 0; index < text.Length; index++) {
            if (OfficeTextLigatures.TryGetLatinPresentationForm(text, index, out _, out _)) return index;
        }

        return -1;
    }

    private static bool TryGetComplexScriptName(int scalar, out string script) {
        if (IsInRange(scalar, 0x0600, 0x06FF) ||
            IsInRange(scalar, 0x0750, 0x077F) ||
            IsInRange(scalar, 0x08A0, 0x08FF) ||
            IsInRange(scalar, 0xFB50, 0xFDFF) ||
            IsInRange(scalar, 0xFE70, 0xFEFF) ||
            IsInRange(scalar, 0x1EE00, 0x1EEFF)) {
            script = "Arabic";
            return true;
        }

        if (IsInRange(scalar, 0x0900, 0x0D7F) ||
            IsInRange(scalar, 0xA8E0, 0xA8FF) ||
            IsInRange(scalar, 0xA980, 0xA9DF)) {
            script = "Indic";
            return true;
        }

        if (IsInRange(scalar, 0x1780, 0x17FF) ||
            IsInRange(scalar, 0x1000, 0x109F)) {
            script = "Southeast Asian";
            return true;
        }

        if (IsInRange(scalar, 0x0700, 0x074F)) {
            script = "Syriac";
            return true;
        }

        script = string.Empty;
        return false;
    }

    // Thai, Lao, Khmer and Burmese lines break at dictionary words. These scripts also write words without spaces.
    private static bool TryGetScriptLineBreakingName(int scalar, out string script) {
        script = scalar switch {
            >= 0x1950 and <= 0x197F => "Tai Le",
            >= 0x1980 and <= 0x19DF => "New Tai Lue",
            >= 0x1A20 and <= 0x1AAF => "Tai Tham",
            >= 0xAA80 and <= 0xAADF => "Tai Viet",
            _ => string.Empty
        };
        // Digits and punctuation of these scripts break by the general rules.
        return script.Length > 0 && OfficeUnicodeTextData.GetLineBreakClass(scalar) == OfficeLineBreakClass.SA;
    }

    private static HashSet<int> MapRunGlyphs(string text, PdfOpenTypeFontInfo info) {
        var glyphs = new HashSet<int>();
        for (int index = 0; index < text.Length;) {
            if (info.UnicodeCMap.TryGetValue(ReadScalar(text, ref index), out int glyphId) && glyphId > 0) glyphs.Add(glyphId);
        }
        return glyphs;
    }

    private static bool IsCombiningMarkOrJoiner(int scalar) =>
        scalar == 0x200C || scalar == 0x200D || OfficeTextElements.IsCombiningMark(scalar);

    private static bool IsInRange(int scalar, int first, int last) =>
        scalar >= first && scalar <= last;

    private static PdfTextEncodingDiagnostic CreateEmbeddedFallbackElementDiagnostic(string text, int start, int end, string source, IReadOnlyList<EmbeddedFontFallbackProgram> fonts, string location = "", int? runIndex = null) {
        for (int position = start; position < end;) {
            int scalarIndex = position;
            int scalar = ReadScalar(text, ref position);
            if (FindCoveringFont(fonts, scalar) < 0) {
                return CreateEmbeddedFallbackDiagnostic(scalarIndex, scalar, source, fonts, location, runIndex);
            }
        }

        int firstEnd = start;
        int firstScalar = ReadScalar(text, ref firstEnd);
        string codePoint = FormatCodePoint(firstScalar);
        string display = GetDisplayText(firstScalar);
        string fontNames = string.Join(", ", fonts.Select(font => "'" + font.FontName + "'"));
        var diagnostic = new PdfTextEncodingDiagnostic(source, start, codePoint, display, false,
            "missing-embedded-font-fallback-glyph",
            diagnosticIndex => "No single embedded font fallback candidate covers the text element at index " + diagnosticIndex.ToString(CultureInfo.InvariantCulture) + ": " + fontNames + ". Add a fallback font that covers the entire text element.");
        return string.IsNullOrEmpty(location) && !runIndex.HasValue ? diagnostic : diagnostic.WithRunLocation(location, runIndex);
    }

    private static PdfTextEncodingDiagnostic CreateEmbeddedFallbackDiagnostic(int index, int scalar, string source, IReadOnlyList<EmbeddedFontFallbackProgram> fonts, string location = "", int? runIndex = null) {
        string codePoint = FormatCodePoint(scalar);
        string display = GetDisplayText(scalar);
        string rendered = string.IsNullOrEmpty(display) ? string.Empty : " '" + display + "'";
        string fontNames = string.Join(", ", fonts.Select(font => "'" + font.FontName + "'"));
        var diagnostic = new PdfTextEncodingDiagnostic(
            source,
            index,
            codePoint,
            display,
            isControlCharacter: false,
            code: "missing-embedded-font-fallback-glyph",
            messageFactory: diagnosticIndex => "Text contains character " + codePoint + rendered + " at index " + diagnosticIndex.ToString(CultureInfo.InvariantCulture) + " that is not covered by any embedded font fallback candidate: " + fontNames + ". Add a fallback font that contains this glyph or replace the character before rendering.");
        return string.IsNullOrEmpty(location) && !runIndex.HasValue ? diagnostic : diagnostic.WithRunLocation(location, runIndex);
    }

    private static int ReadScalar(string text, ref int index) {
        char ch = text[index++];
        if (char.IsHighSurrogate(ch) && index < text.Length && char.IsLowSurrogate(text[index])) {
            return char.ConvertToUtf32(ch, text[index++]);
        }

        return ch;
    }

    private static string FormatCodePoint(int scalar) =>
        "U+" + scalar.ToString(scalar <= 0xFFFF ? "X4" : "X", CultureInfo.InvariantCulture);

    private static string GetDisplayText(int scalar) =>
        scalar < ' ' || scalar == '\u007F' || scalar > 0x10FFFF || (scalar >= 0xD800 && scalar <= 0xDFFF)
            ? string.Empty
            : char.ConvertFromUtf32(scalar);

    private static bool IsOpenTypeCffFontData(byte[] fontData) =>
        fontData.Length >= 4 &&
        fontData[0] == 0x4F &&
        fontData[1] == 0x54 &&
        fontData[2] == 0x54 &&
        fontData[3] == 0x4F;

    /// <summary>The layout tables of a font program, or null for a standard font without one.</summary>
    internal static PdfOpenTypeFontInfo? GetLayoutInfo(PdfTrueTypeFontProgram? trueType, PdfOpenTypeCffFontProgram? cff) =>
        trueType != null ? GetLayoutInfo(trueType.SharedIdentity, trueType.FontDataForInspection, trueType.FontName)
        : cff != null ? GetLayoutInfo(cff.SharedIdentity, cff.FontDataForInspection, cff.FontName) : null;

    private static PdfOpenTypeFontInfo? GetLayoutInfo(object identity, byte[] fontData, string fontName) {
        if (LayoutInfoCache.TryGetValue(identity, out OpenTypeFontInfoBox? cached)) return cached.Info;
        var created = new OpenTypeFontInfoBox(fontData, fontName);
        try {
            LayoutInfoCache.Add(identity, created);
        } catch (ArgumentException) {
            // Another thread inspected the same program first.
            if (LayoutInfoCache.TryGetValue(identity, out cached)) return cached.Info;
        }
        return created.Info;
    }

    private sealed class OpenTypeFontInfoBox {
        public OpenTypeFontInfoBox(byte[] fontData, string fontName) {
            PdfOpenTypeFontInspector.TryInspect(fontData, out PdfOpenTypeFontInfo? info, out _, fontName);
            Info = info;
        }

        public PdfOpenTypeFontInfo? Info { get; }
    }

    private sealed class EmbeddedFontFallbackProgramBox {
        public EmbeddedFontFallbackProgramBox(EmbeddedFontFallbackProgram program) {
            Program = program;
        }

        public EmbeddedFontFallbackProgram Program { get; }
    }
}
