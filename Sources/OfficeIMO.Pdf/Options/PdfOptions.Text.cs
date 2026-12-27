using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

/// <summary>
/// Controls dependency-free generated text shaping applied before PDF glyph writing.
/// </summary>
public enum PdfTextShapingMode {
    /// <summary>Write one font glyph for each Unicode scalar, with no built-in substitutions.</summary>
    UnicodeScalar = 0,

    /// <summary>Apply built-in substitutions for the standard Latin presentation ligatures ff, fi, fl, ffi, and ffl when the embedded font covers them. If a presentation character is missing, use the font's selected Latin GSUB features when available. Text with ZWJ, ZWNJ or emoji sequence characters uses the font's OpenType shaping instead, because only the font can join it.</summary>
    LatinLigatures = 1,

    /// <summary>Apply the embedded font's default Latin GSUB ligatures, preserving source text for extraction. Unsupported lookups retain scalar output and diagnostics.</summary>
    OpenTypeLigatures = 2
}

public sealed partial class PdfCreateOptions {
    private string? _textShapingLanguageOverride;

    /// <summary>Gives a font the line height its horizontal header states, as macOS layout does, instead of its Windows metrics.</summary>
    internal bool UseHorizontalHeaderLineMetrics { get; set; }

    /// <summary>Retains an adapter's shaping language independently from PDF language metadata.</summary>
    internal string? TextShapingLanguageOverride {
        get => _textShapingLanguageOverride;
        set {
            ValidateOptionalLanguage(value, nameof(TextShapingLanguageOverride));
            _textShapingLanguageOverride = value;
        }
    }

    internal string? EffectiveTextShapingLanguage => _textShapingLanguageOverride ?? Language;

    /// <summary>Uses original font advances for imported document layout; PDF painting retains encoded widths.</summary>
    internal bool UseFontUnitTextLayout { get; set; }

    /// <summary>
    /// Whether imported text may end a line between ideographs or kana. Without it, preserved text breaks inside a
    /// word only after a hyphen or dash, and an unspaced East Asian stretch moves to the next line as one word.
    /// </summary>
    internal bool BreaksBetweenIdeographs { get; set; }

    /// <summary>
    /// The grid painted glyphs, font sizes and text rules snap to, or null to paint them where layout puts them.
    /// Line breaks and later positions always follow the unrounded layout.
    /// </summary>
    internal PdfTextPlacement? TextPlacement {
        get {
            // Whole advances are measured against the width of the page, which sections can change.
            if (_textPlacement is { WholeAdvances: true } placement && placement.PageWidth != PageWidth.ToPoints())
                _textPlacement = placement with { PageWidth = PageWidth.ToPoints() };
            return _textPlacement;
        }
        set => _textPlacement = value;
    }
    private PdfTextPlacement? _textPlacement;

    /// <summary>
    /// Draws text that no configured font or fallback covers as a covered compatibility form or a visible
    /// missing-glyph mark, and reports it, instead of refusing the document. Imported documents use this, as
    /// their source application draws such characters with a missing-glyph box.
    /// </summary>
    internal bool SubstituteUncoveredText { get; set; }

    /// <summary>
    /// Reports font features that a run turns on and its font lacks. Imported documents leave this off, as their source
    /// application ignores such features without a word.
    /// </summary>
    internal bool ReportsMissingFontFeatures { get; set; } = true;

    internal void ReportMissingFontFeature(string tag, string fontName) {
        if (DiagnosticsReport == null ||
            !PdfOutputDiagnosticScope.Admit("missing-font-feature|" + tag + "|" + fontName, ref _reportedTextShapingDiagnostics)) return;
        // Every character is still drawn, so this is not reported as loss.
        DiagnosticsReport.Add(new PdfConversionWarning(_diagnosticsConverter, "missing-font-feature", "text",
            "Text asks for the OpenType feature '" + tag + "', which the font '" + fontName + "' does not have. The text is drawn without it.",
            OfficeDiagnosticSeverity.Warning, OfficeConversionLossKind.None,
            details: new System.Collections.Generic.Dictionary<string, string> { ["feature"] = tag, ["font"] = fontName }));
    }

    /// <summary>Gives spaces that no font of a new document covers their usual width, without another visible font.</summary>
    internal bool KeepUncoveredSpaces => EmbedDefaultFonts && TextFallbacks != PdfTextFallbackFeatures.None && !HasCallerFallbackFont &&
        GetEffectiveRenderingProfileDeclaredFallbacks(bold: false, italic: false) == null;

    /// <summary>Supplies source-document features for text without explicit run formatting.</summary>
    internal OfficeTextFeatureSettings DefaultTextFeatureSettings { get; set; } = OfficeTextFeatureSettings.Default;

    internal OfficeTextFeatureSettings ResolveTextFeatureSettings(OfficeTextFeatureSettings? features) =>
        features == null || features.IsDefault ? DefaultTextFeatureSettings : features;

    /// <summary>
    /// Applies pair kerning to text without explicit run features: OpenType GPOS/kern pairs for embedded
    /// fonts and Adobe AFM pairs for the standard Helvetica and Times fonts. The default is <see langword="true"/>.
    /// Setting <see langword="false"/> restores nominal glyph advances; runs with explicit features keep their own <c>kern</c> value.
    /// </summary>
    public bool TextKerning {
        get => !DefaultTextFeatureSettings.TryGetValue("kern", out int kerning) || kerning != 0;
        set {
            var features = new System.Collections.Generic.Dictionary<string, int>(StringComparer.Ordinal);
            foreach (KeyValuePair<string, int> feature in DefaultTextFeatureSettings.Features) {
                if (!string.Equals(feature.Key, "kern", StringComparison.Ordinal)) features[feature.Key] = feature.Value;
            }
            if (!value) features["kern"] = 0;
            DefaultTextFeatureSettings = features.Count == 0 ? OfficeTextFeatureSettings.Default : new OfficeTextFeatureSettings(features);
        }
    }

    /// <summary>
    /// When <see langword="true"/> (the default), a word that overflows the end of a line is split at its last fitting
    /// line-break opportunity, such as after a hyphen or solidus. Set <see langword="false"/> to move a word that fits a
    /// fresh line there whole, as identifiers such as e-mail addresses, domains and paths usually should be; a word too
    /// long for a line is still split.
    /// </summary>
    public bool SplitWordsAtLineEnd { get; set; } = true;

    private PdfTextWhitespaceMode _textWhitespaceMode;
    private bool _hasExplicitTextWhitespaceConfiguration;

    /// <summary>Controls ordinary spaces in flow text. The default is <see cref="PdfTextWhitespaceMode.Collapse"/>.</summary>
    public PdfTextWhitespaceMode TextWhitespaceMode {
        get => _textWhitespaceMode;
        set {
            if (value < PdfTextWhitespaceMode.Collapse || value > PdfTextWhitespaceMode.Preformatted)
                throw new ArgumentOutOfRangeException(nameof(value));
            _textWhitespaceMode = value;
            _hasExplicitTextWhitespaceConfiguration = true;
        }
    }

    internal bool HasExplicitTextWhitespaceConfiguration => _hasExplicitTextWhitespaceConfiguration;
    /// <summary>
    /// Dependency-free generated text shaping mode used by embedded TrueType and OpenType/CFF font output.
    /// </summary>
    public PdfTextShapingMode TextShapingMode {
        get => _textShapingMode;
        set {
            if (value != PdfTextShapingMode.UnicodeScalar && value != PdfTextShapingMode.LatinLigatures && value != PdfTextShapingMode.OpenTypeLigatures) {
                throw new ArgumentOutOfRangeException(nameof(value), "Unsupported PDF text shaping mode.");
            }

            _textShapingMode = value;
        }
    }

    /// <summary>
    /// Optional host-provided shaping engine for embedded-font text runs that need script shaping, bidirectional layout, or glyph substitution beyond the built-in dependency-free modes.
    /// </summary>
    public IOfficeTextShapingProvider? TextShapingProvider {
        get => _textShapingProvider;
        set => _textShapingProvider = value;
    }

    /// <summary>
    /// Optional callback used to provide preferred break positions for long unspaced tokens during generated text wrapping.
    /// </summary>
    public OfficeIMO.Drawing.OfficeTextHyphenationCallback? TextHyphenationCallback {
        get => _textHyphenationCallback;
        set { _automaticHyphenation = false; _textHyphenationCallback = value; }
    }

    /// <summary>
    /// Optional callback used to provide preferred non-hyphenating break positions for long unspaced tokens during generated text wrapping.
    /// </summary>
    public Func<string, IReadOnlyList<int>>? TextLineBreakCallback {
        get => _textLineBreakCallback;
        set => _textLineBreakCallback = value;
    }

    internal Func<string, IReadOnlyList<int>>? TextLineBreakCallbackSnapshot => _textLineBreakCallback;
    internal OfficeIMO.Drawing.OfficeTextHyphenationCallback? TextHyphenationCallbackSnapshot => _textHyphenationCallback;
    internal PdfTextShapingMode TextShapingModeSnapshot => _textShapingMode;

    /// <summary>The configured mode, or OpenType shaping for text that only the font can join, such as an emoji sequence.</summary>
    internal PdfTextShapingMode TextShapingModeFor(string? text) => PdfTextShapingOptions.EffectiveShapingMode(_textShapingMode, text);
    internal IOfficeTextShapingProvider? TextShapingProviderSnapshot => _textShapingProvider;

    internal bool HasDiagnosticsReport => DiagnosticsReport != null;

    internal void AddTextDiagnostics(IReadOnlyList<PdfTextEncodingDiagnostic> diagnostics) {
        if (DiagnosticsReport == null || diagnostics.Count == 0) {
            return;
        }

        DiagnosticsReport.AddTextDiagnostics(diagnostics, _diagnosticsConverter);
    }

    internal void AddTextShapingDiagnostics(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics) {
        AddTextShapingDiagnostics(diagnostics, text: null, fontName: null, isOpenTypeCff: false);
    }

    internal void AddTextShapingDiagnostics(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics, bool deferProviderCoverable) {
        AddTextShapingDiagnostics(diagnostics, text: null, fontName: null, isOpenTypeCff: false, deferProviderCoverable);
    }

    internal void AddTextShapingDiagnostics(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics, string? text, bool deferProviderCoverable) {
        AddTextShapingDiagnostics(diagnostics, text, fontName: null, isOpenTypeCff: false, deferProviderCoverable);
    }

    internal void AddTextShapingDiagnostics(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics, string? text, string? fontName, bool isOpenTypeCff) {
        AddTextShapingDiagnostics(diagnostics, text, fontName, isOpenTypeCff, deferProviderCoverable: false);
    }

    private void AddTextShapingDiagnostics(IReadOnlyList<PdfTextShapingDiagnostic> diagnostics, string? text, string? fontName, bool isOpenTypeCff, bool deferProviderCoverable) {
        if (DiagnosticsReport == null || diagnostics.Count == 0) {
            return;
        }

        foreach (PdfTextShapingDiagnostic diagnostic in diagnostics) {
            if (deferProviderCoverable && IsProviderCoveredDiagnostic(diagnostic) &&
                (_textShapingProvider != null || TextShapingModeFor(text) == PdfTextShapingMode.OpenTypeLigatures ||
                 _textShapingMode == PdfTextShapingMode.LatinLigatures && diagnostic.Code == "unsupported-font-ligature-substitution")) {
                continue;
            }

            if (IsCoveredTextShapingDiagnostic(diagnostic, text, fontName, isOpenTypeCff)) {
                continue;
            }

            string key = diagnostic.ReportKey;
            if (PdfOutputDiagnosticScope.Admit("text|" + key, ref _reportedTextShapingDiagnostics)) {
                DiagnosticsReport.AddTextShapingDiagnostics(new[] { diagnostic }, _diagnosticsConverter);
            }
        }
    }

    internal void AddFontDiagnostics(PdfStandardFont font, IReadOnlyList<PdfFontEmbeddingDiagnostic> diagnostics) {
        if (DiagnosticsReport == null || diagnostics.Count == 0) {
            return;
        }

        foreach (PdfFontEmbeddingDiagnostic diagnostic in diagnostics) {
            string key = font.ToString() + "|" + diagnostic.Code + "|" + diagnostic.FontName + "|" + diagnostic.Format;
            if (PdfOutputDiagnosticScope.Admit("font|" + key, ref _reportedEmbeddedFontProgramFailures)) {
                DiagnosticsReport.AddFontDiagnostics(new[] { diagnostic }, _diagnosticsConverter);
            }
        }
    }

    /// <summary>
    /// Sets or clears the callback used to provide preferred break positions for long unspaced tokens.
    /// </summary>
    /// <param name="callback">Callback returning UTF-16 break indexes for a token, or null to disable the hook.</param>
    [PowerForge.Fluent.FluentMutator]
    internal PdfCreateOptions SetTextHyphenation(OfficeIMO.Drawing.OfficeTextHyphenationCallback? callback) {
        TextHyphenationCallback = callback;
        return this;
    }

    /// <summary>
    /// Hyphenates words at line ends with the embedded Liang patterns (US English and reformed German).
    /// </summary>
    /// <param name="language">A supported tag such as <c>en-US</c> or <c>de-DE</c>; null uses <see cref="Language"/> at layout time.</param>
    /// <remarks>Unsupported languages produce no hyphenation. Words still wrap at Unicode line-break opportunities.</remarks>
    [PowerForge.Fluent.FluentMutator("AutomaticHyphenation")]
    internal PdfCreateOptions UseAutomaticHyphenation(string? language = null) {
        _automaticHyphenation = true;
        _automaticHyphenationLanguage = language;
        _textHyphenationCallback = token => OfficeTextHyphenationPatterns.GetBreakpoints(token, language ?? Language);
        return this;
    }

    /// <summary>Uses or clears an immutable first-party word hyphenation dictionary.</summary>
    /// <param name="dictionary">Dictionary whose breakpoints should be used, or null to clear hyphenation.</param>
    public PdfCreateOptions UseTextHyphenationDictionary(OfficeIMO.Drawing.OfficeTextHyphenationLexicon? dictionary) {
        TextHyphenationCallback = dictionary?.AsCallback();
        return this;
    }

    /// <summary>
    /// Sets or clears the callback used to provide preferred non-hyphenating break positions for long unspaced tokens.
    /// </summary>
    /// <param name="callback">Callback returning UTF-16 break indexes for a token, or null to disable the hook.</param>
    [PowerForge.Fluent.FluentMutator]
    internal PdfCreateOptions SetTextLineBreaks(Func<string, IReadOnlyList<int>>? callback) {
        _textLineBreakCallback = callback;
        return this;
    }

    /// <summary>
    /// Sets the dependency-free generated text shaping mode used by embedded font output.
    /// </summary>
    /// <param name="mode">Shaping mode to apply when writing generated text with embedded fonts.</param>
    [PowerForge.Fluent.FluentMutator]
    internal PdfCreateOptions SetTextShapingMode(PdfTextShapingMode mode) {
        TextShapingMode = mode;
        return this;
    }

    private bool _automaticHyphenation;
    private string? _automaticHyphenationLanguage;

    // Passing the RecordProviderShapedTextRun method group as an Action allocates a new delegate on
    // every call site invocation; the text-show path hits it per drawn run. Memoize one delegate.
    internal System.Action<string, string, bool, bool> RecordProviderShapedTextRunDelegate =>
        _recordProviderShapedTextRunDelegate ??= RecordProviderShapedTextRun;

    internal void RecordProviderShapedTextRun(string text, string fontName, bool isOpenTypeCff, bool automaticLatin) {
        if ((!automaticLatin && _textShapingProvider == null && PdfTextShapingOptions.EffectiveShapingMode(_textShapingMode, text) != PdfTextShapingMode.OpenTypeLigatures)
            || string.IsNullOrEmpty(text)) {
            return;
        }

        // The automatic runs belong to one encoding attempt, so they keep the parts and build no joined key.
        if (!automaticLatin && _textShapingProvider != null) (_providerShapedTextRuns ??= new HashSet<string>()).Add(BuildProviderShapedTextRunKey(text, fontName, isOpenTypeCff));
        else if (!automaticLatin) _automaticDirectionalShapedTextRun = new ShapedTextRunKey(text, fontName, isOpenTypeCff);
        else _automaticLatinShapedTextRun = new ShapedTextRunKey(text, fontName, isOpenTypeCff);
    }

    // Automatic Latin and directional coverage belong only to the current encoding attempt; a prior font face
    // or feature setting must never hide an unsupported fallback in a later run.
    internal void BeginTextShapingAttempt() {
        _automaticLatinShapedTextRun = null;
        _automaticDirectionalShapedTextRun = null;
    }

    /// <summary>
    /// Sets or clears the host-provided shaping engine used for generated text written with embedded fonts.
    /// </summary>
    /// <param name="provider">Provider that returns shaped glyph runs, or <c>null</c> to use only built-in shaping.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    [PowerForge.Fluent.FluentMutator]
    internal PdfCreateOptions SetTextShapingProvider(IOfficeTextShapingProvider? provider) {
        TextShapingProvider = provider;
        return this;
    }

    /// <summary>
    /// Uses the shared dependency-light Drawing provider for bounded Arabic joining and bidirectional text.
    /// </summary>
    /// <remarks>
    /// The provider declines scripts and font programs outside its proven managed subset, allowing the
    /// normal PDF fallback and shaping diagnostics to remain authoritative.
    /// </remarks>
    public PdfCreateOptions UseManagedTextShaping() {
        TextShapingProvider = OfficeManagedTextShapingProvider.Instance;
        return this;
    }

    /// <summary>
    /// Records generated text and layout diagnostics encountered while writing PDF content.
    /// </summary>
    /// <param name="report">Mutable conversion report that receives text encoding, missing-glyph, shaping, embedded-font, and layout diagnostics.</param>
    /// <param name="converter">Converter or adapter name to place on recorded warnings.</param>
    /// <returns>The current options instance for fluent configuration.</returns>
    /// <remarks>Invalid input can still fail closed; renderable fidelity risks are recorded without suppressing the output.</remarks>
    public PdfCreateOptions ReportDiagnosticsTo(PdfConversionReport report, string converter = "OfficeIMO.Pdf") {
        Guard.NotNull(report, nameof(report));
        _diagnosticsReport = report;
        _diagnosticsConverter = string.IsNullOrWhiteSpace(converter) ? "OfficeIMO.Pdf" : converter;
        _reportedEmbeddedFontProgramFailures?.Clear();
        _reportedTextShapingDiagnostics?.Clear();
        _reportedLayoutDiagnostics?.Clear();
        _providerShapedTextRuns?.Clear();
        _automaticLatinShapedTextRun = null;
        _automaticDirectionalShapedTextRun = null;
        return this;
    }

    private bool IsCoveredTextShapingDiagnostic(PdfTextShapingDiagnostic diagnostic, string? text = null, string? fontName = null, bool isOpenTypeCff = false) =>
        IsDefaultEmbeddedFontSubstitutionDiagnostic(diagnostic, fontName) ||
        (_textShapingMode == PdfTextShapingMode.LatinLigatures &&
            diagnostic.IsCoveredByBuiltInShaping &&
            string.Equals(diagnostic.Code, "unsupported-font-ligature-substitution", StringComparison.Ordinal)) ||
        IsCoveredByTextLineBreakCallback(diagnostic, text) ||
        (!string.IsNullOrEmpty(text) && (
            (_textShapingProvider != null && IsProviderCoveredDiagnostic(diagnostic) &&
                _providerShapedTextRuns != null && _providerShapedTextRuns.Contains(BuildProviderShapedTextRunKey(text!, fontName, isOpenTypeCff))) ||
            (string.Equals(diagnostic.Code, "unsupported-font-ligature-substitution", StringComparison.Ordinal) &&
                _automaticLatinShapedTextRun is { } latin && latin.Matches(text!, fontName, isOpenTypeCff)) ||
            (IsProviderCoveredDiagnostic(diagnostic) &&
                _automaticDirectionalShapedTextRun is { } directional && directional.Matches(text!, fontName, isOpenTypeCff))));


    private static bool IsProviderCoveredDiagnostic(PdfTextShapingDiagnostic diagnostic) =>
        string.Equals(diagnostic.Code, "unsupported-complex-script-shaping", StringComparison.Ordinal) ||
        string.Equals(diagnostic.Code, "unsupported-bidirectional-text-layout", StringComparison.Ordinal) ||
        string.Equals(diagnostic.Code, "unsupported-font-ligature-substitution", StringComparison.Ordinal) ||
        string.Equals(diagnostic.Code, "unsupported-mark-positioning-or-joiner-shaping", StringComparison.Ordinal) ||
        string.Equals(diagnostic.Code, "unsupported-font-mark-positioning", StringComparison.Ordinal);

    private bool IsCoveredByTextLineBreakCallback(PdfTextShapingDiagnostic diagnostic, string? text) =>
        _textLineBreakCallback != null &&
        !string.IsNullOrEmpty(text) &&
        string.Equals(diagnostic.Code, "unsupported-script-specific-line-breaking", StringComparison.Ordinal) &&
        HasValidTextLineBreakPoint(text!);

    private bool HasValidTextLineBreakPoint(string text) {
        System.Collections.Generic.IReadOnlyList<int>? points = _textLineBreakCallback?.Invoke(text);
        if (points == null || points.Count == 0) {
            return false;
        }

        foreach (int point in points) {
            if (point > 0 &&
                point < text.Length &&
                !(char.IsHighSurrogate(text[point - 1]) && char.IsLowSurrogate(text[point]))) {
                return true;
            }
        }

        return false;
    }

    private static string BuildProviderShapedTextRunKey(string text, string? fontName, bool isOpenTypeCff) =>
        (isOpenTypeCff ? "cff" : "ttf") + "|" + (fontName ?? string.Empty) + "|" + text;

    private readonly struct ShapedTextRunKey {
        private readonly string _text;
        private readonly string _fontName;
        private readonly bool _isOpenTypeCff;

        internal ShapedTextRunKey(string text, string? fontName, bool isOpenTypeCff) {
            _text = text;
            _fontName = fontName ?? string.Empty;
            _isOpenTypeCff = isOpenTypeCff;
        }

        internal bool Matches(string text, string? fontName, bool isOpenTypeCff) =>
            _isOpenTypeCff == isOpenTypeCff &&
            string.Equals(_fontName, fontName ?? string.Empty, StringComparison.Ordinal) &&
            string.Equals(_text, text, StringComparison.Ordinal);
    }
}
