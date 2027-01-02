using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    /// <summary>
    /// Default installed multilingual family candidates used by document converters for CJK,
    /// Arabic, and other non-Latin generated PDF text.
    /// </summary>
    public const string DefaultDocumentMultilingualFontFamilyFallback = "Arial Unicode MS, Microsoft YaHei, Yu Gothic, PingFang SC, Noto Sans CJK SC, Noto Sans CJK JP, Nirmala UI, Noto Sans Thaana, MV Boli, DejaVu Sans, Droid Sans Fallback, WenQuanYi Zen Hei, IPAGothic, IPA Gothic, Noto Sans Arabic, Noto Naskh Arabic, Arabic Typesetting, Traditional Arabic, Microsoft Uighur, Meiryo, Hiragino Sans GB, Microsoft JhengHei, Noto Sans CJK TC, Malgun Gothic, Apple SD Gothic Neo, Noto Sans CJK KR, MS Gothic, SimSun, Noto Sans JP, Noto Sans SC, Noto Sans TC, Noto Sans KR";

    // Windows draws Arabic text of a missing font with Times New Roman, ahead of the faces other systems install, and Thai
    // and Lao text with Leelawadee UI.
    private static readonly string InstalledMultilingualFontFamilyFallback =
        DefaultDocumentMultilingualFontFamilyFallback.Replace(", DejaVu Sans,", ", Leelawadee UI, Times New Roman, DejaVu Sans,");

    /// <summary>
    /// Default installed symbol and emoji family candidates used by document converters for generated PDF text fallback runs.
    /// </summary>
    public const string DefaultDocumentSymbolAndEmojiFontFamilyFallback = "Segoe UI Symbol, Apple Symbols, DejaVu Sans, Noto Sans Symbols 2, Noto Sans Symbols, Symbola, Arial Unicode MS, Segoe UI Emoji, Noto Emoji, Noto Color Emoji, Arial";

    /// <summary>
    /// Applies OfficeIMO's built-in generated-text fallback groups without requiring callers to manually assign fallback font slots.
    /// </summary>
    /// <param name="features">Fallback groups to enable. The default enables document, monospace, symbol, and emoji fallbacks.</param>
    /// <returns>The current options for fluent chaining.</returns>
    /// <remarks>
    /// A document font family chosen earlier, for example with <see cref="UseFontFamily(PdfEmbeddedFontFamily)"/>,
    /// stays the document font; fallbacks then only cover the characters it cannot draw. The result does not
    /// depend on whether this method is called before or after the family is chosen.
    /// </remarks>
    [PowerForge.Fluent.FluentMutator("TextFallbacks")]
    internal PdfCreateOptions UseTextFallbacks(PdfTextFallbackFeatures features = PdfTextFallbackFeatures.Default) {
        TextFallbacks = features;
        PdfStandardFont documentSlot = PdfStandardFontMapper.GetFontFamily(DefaultFont);
        bool keepDocumentFamily = HasEmbeddedStandardFontFamily(documentSlot);
        UseTextFallbacks(
            features,
            keepDocumentFamily
                ? new[] { PdfStandardFont.TimesRoman, documentSlot }
                : new[] { PdfStandardFont.TimesRoman },
            allowSystemFontEmbedding: ResourcePolicy.AllowSystemFontEmbedding,
            keepDocumentFamily: keepDocumentFamily);
        _reapplyAfterFontFamily = !keepDocumentFamily;
        if ((features & PdfTextFallbackFeatures.MultilingualFonts) != 0 && ResourcePolicy.AllowSystemFontEmbedding) {
            _pendingScriptRuns = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
            _pendingScriptBase = null;
        }
        return this;
    }

    // A caller can replace a preset with private fonts, even with identical bytes. Only
    // remove resources still owned by the preset when the selection or policy changes.
    private HashSet<string>? _presetRunFonts;
    private HashSet<PdfStandardFont>? _presetFontFamilies;
    private bool _reapplyAfterFontFamily;

    // A document built by hand selects the preset before it has text. Its script fonts are chosen when the text is analyzed
    // for output, from the scripts seen so far, in front of the fonts that the preset chose without them.
    private Dictionary<string, HashSet<string>>? _pendingScriptRuns;
    private IReadOnlyList<PdfEmbeddedFontFallbackCandidate>? _pendingScriptBase;

    /// <summary>Reports whether text has a script that the preset hasn't looked for a font for yet.</summary>
    internal bool HasUnresolvedScriptText(string? text) =>
        _pendingScriptRuns != null && ResourcePolicy.AllowSystemFontEmbedding && !string.IsNullOrEmpty(text) && text!.Any(character => character >= '\u0900')
        && OfficeShapedScriptFonts.EnumerateRuns(text!).Any(run => !_pendingScriptRuns.ContainsKey(run.Script));

    /// <summary>Adds installed fonts for the scripts in the document's text to the preset.</summary>
    internal void ResolveScriptFallbacks(Dictionary<string, HashSet<string>> found, CancellationToken cancellationToken) {
        if (_pendingScriptRuns == null || !ResourcePolicy.AllowSystemFontEmbedding) return;
        // A cancelled search leaves the scripts unresolved, so that the next analysis looks for their fonts again.
        var runs = _pendingScriptRuns.ToDictionary(script => script.Key,
            script => new HashSet<string>(script.Value, StringComparer.Ordinal), StringComparer.Ordinal);
        foreach (KeyValuePair<string, HashSet<string>> script in found)
            foreach (string run in script.Value) AddScriptRun(script.Key, run, runs);
        IReadOnlyList<PdfEmbeddedFontFallbackCandidate> existing =
            _embeddedFontFallbacks?.Candidates ?? Array.Empty<PdfEmbeddedFontFallbackCandidate>();
        if (HasCallerFallback(existing)) {
            _pendingScriptRuns = runs;
            return;
        }
        _pendingScriptBase ??= existing;
        PdfStandardFont documentSlot = PdfStandardFontMapper.GetFontFamily(DefaultFont);
        AddShapedScriptFallbacks(runs, _pendingScriptBase, HasEmbeddedStandardFontFamily(documentSlot)
            ? new[] { PdfStandardFont.TimesRoman, documentSlot } : new[] { PdfStandardFont.TimesRoman }, cancellationToken);
        _pendingScriptRuns = runs;
    }

    // The characters that installed fonts were added for because the default document font can't draw them.
    private HashSet<string>? _defaultFallbackCharacters;

    /// <summary>
    /// Adds installed fonts for characters that the default document font cannot draw. The document keeps its font, and only
    /// these characters come from another one. A font or fallback chosen by the caller is left as it is.
    /// </summary>
    /// <returns>True when a font was added.</returns>
    internal bool AddDefaultFontFallbacks(IEnumerable<string> characters) {
        if (!EmbedDefaultFonts || !ResourcePolicy.AllowSystemFontEmbedding || TextFallbacks == PdfTextFallbackFeatures.None ||
            _embeddedFontFallbacks != null && _defaultFallbackCharacters == null || HasCallerFallbackFont || !IsDefaultEmbeddedFontFamily(DefaultFont)) return false;
        var required = new HashSet<string>(_defaultFallbackCharacters ?? Enumerable.Empty<string>(), StringComparer.Ordinal);
        int known = required.Count;
        required.UnionWith(characters);
        if (required.Count == known) return false;
        ClearPresetFonts();
        PdfStandardFont documentSlot = PdfStandardFontMapper.GetFontFamily(DefaultFont);
        UseTextFallbacks(TextFallbacks & ~PdfTextFallbackFeatures.MonospaceFont, new[] { PdfStandardFont.TimesRoman, documentSlot },
            allowSystemFontEmbedding: true, requiredText: string.Concat(required), keepDocumentFamily: true);
        if ((TextFallbacks & PdfTextFallbackFeatures.MultilingualFonts) != 0)
            _pendingScriptRuns = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        _defaultFallbackCharacters = required;
        return _embeddedFontFallbacks != null;
    }

    private void ClearPresetFonts() {
        _defaultFallbackCharacters = null;
        _reapplyAfterFontFamily = false;
        _pendingScriptRuns = null;
        _pendingScriptBase = null;
        if (_presetRunFonts != null && _embeddedFontFallbacks != null) {
            // Profile overlays can combine private and automatic candidates in one named set.
            var retained = _embeddedFontFallbacks.Candidates
                .Where(candidate => !_presetRunFonts.Contains(candidate.FontName)).ToArray();
            ReleasePreviousFallbackFontSlots(_embeddedFontFallbacks);
            _embeddedFontFallbacks = retained.Length == 0 ? null : new PdfEmbeddedFontFallbackSet(retained);
        }
        _presetRunFonts = null;
        if (_presetFontFamilies == null) return;
        foreach (PdfStandardFont family in _presetFontFamilies) RemoveFallbackFontFamily(family);
        _presetFontFamilies = null;
    }

    private void ReapplyTextFallbacksForChosenFontFamily() {
        if (!_reapplyAfterFontFamily) return;
        ClearPresetFonts();
        UseTextFallbacks(TextFallbacks);
    }

    private void RememberPresetFontFamily(PdfStandardFont family) {
        if (HasEmbeddedStandardFontFamily(family))
            (_presetFontFamilies ??= new HashSet<PdfStandardFont>()).Add(family);
    }

    internal PdfCreateOptions UseTextFallbacks(
        PdfTextFallbackFeatures features,
        IEnumerable<PdfStandardFont> reservedFontSlots,
        bool allowSystemFontEmbedding,
        bool preserveConfiguredFontSlots = false,
        string? requiredText = null,
        bool keepDocumentFamily = false,
        IEnumerable<string?>? scriptText = null) {
        Guard.NotNull(reservedFontSlots, nameof(reservedFontSlots));
        if (!allowSystemFontEmbedding || features == PdfTextFallbackFeatures.None) {
            return this;
        }

        var requestedSlots = new HashSet<PdfStandardFont>();
        foreach (PdfStandardFont slot in reservedFontSlots) {
            AddRegisteredFontFamilySlot(requestedSlots, slot);
        }

        var configuredSlots = new HashSet<PdfStandardFont>();
        if (preserveConfiguredFontSlots) {
            AddRegisteredFontFamilySlot(configuredSlots, DefaultFont);
            AddRegisteredFontFamilySlot(configuredSlots, HeaderFont);
            AddRegisteredFontFamilySlot(configuredSlots, FooterFont);
        }

        if ((features & PdfTextFallbackFeatures.DocumentFont) != 0 &&
            requestedSlots.Contains(PdfStandardFont.Helvetica) &&
            !configuredSlots.Contains(PdfStandardFont.Helvetica) &&
            !HasEmbeddedFontInFamily(PdfStandardFont.Helvetica)) {
            RegisterOfficeFontFamily(
                DefaultDocumentFontFamilyFallback,
                PdfStandardFont.Helvetica);
            RememberPresetFontFamily(PdfStandardFont.Helvetica);
        }

        var reservedSlots = new HashSet<PdfStandardFont>(requestedSlots);
        reservedSlots.UnionWith(configuredSlots);

        bool documentFontRequested = (features & PdfTextFallbackFeatures.DocumentFont) != 0;
        // Back the existing body slot without assigning a font to the body, header or footer.
        // Other body families get the document font as a run fallback instead.
        if (documentFontRequested && PdfStandardFontMapper.GetFontFamily(DefaultFont) == PdfStandardFont.Helvetica &&
            !reservedSlots.Contains(PdfStandardFont.Helvetica) && !HasEmbeddedFontInFamily(PdfStandardFont.Helvetica)) {
            RegisterOfficeFontFamily(DefaultDocumentFontFamilyFallback, PdfStandardFont.Helvetica);
            RememberPresetFontFamily(PdfStandardFont.Helvetica);
        }

        PdfTextFallbackFeatures runFallbacks = features &
            (PdfTextFallbackFeatures.MultilingualFonts | PdfTextFallbackFeatures.SymbolAndEmojiFonts);
        PdfStandardFont effectiveDocumentSlot = PdfStandardFontMapper.GetFontFamily(DefaultFont);
        // A document family that is kept rather than replaced still needs the document fallback for
        // characters it cannot draw.
        if (documentFontRequested &&
            (configuredSlots.Contains(effectiveDocumentSlot) || keepDocumentFamily ||
             !HasEmbeddedStandardFontFamily(effectiveDocumentSlot))) {
            runFallbacks |= PdfTextFallbackFeatures.DocumentFont;
        }
        if (runFallbacks != PdfTextFallbackFeatures.None && _embeddedFontFallbacks == null) {
            TryRegisterRunFallbacksFromSystem(runFallbacks, reservedSlots, requiredText);
            if (_embeddedFontFallbacks != null)
                _presetRunFonts = new HashSet<string>(_embeddedFontFallbacks.Candidates.Select(c => c.FontName),
                    StringComparer.OrdinalIgnoreCase);
        }

        if ((features & PdfTextFallbackFeatures.MultilingualFonts) != 0)
            AddShapedScriptFallbacks(scriptText ?? new[] { requiredText }, reservedSlots);

        if ((features & PdfTextFallbackFeatures.MonospaceFont) != 0 &&
            !configuredSlots.Contains(PdfStandardFont.Courier) &&
            !HasEmbeddedFontInFamily(PdfStandardFont.Courier)) {
            TryRegisterDefaultDocumentMonospaceFontFallback(requireEmbeddedFont: false);
            RememberPresetFontFamily(PdfStandardFont.Courier);
        }

        return this;
    }

    /// <summary>
    /// Puts an installed font that can form the syllables of each Indic or Southeast Asian script in the text before the preset's
    /// general Unicode fonts, which have the glyphs but not always the layout tables. It serves only its script.
    /// </summary>
    private void AddShapedScriptFallbacks(IEnumerable<string?> text, IEnumerable<PdfStandardFont> reservedFontSlots) {
        IReadOnlyList<PdfEmbeddedFontFallbackCandidate> existing =
            _embeddedFontFallbacks?.Candidates ?? Array.Empty<PdfEmbeddedFontFallbackCandidate>();
        if (HasCallerFallback(existing)) return;
        var runs = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);
        foreach (string? value in text)
            if (!string.IsNullOrEmpty(value)) CollectScriptRuns(value!, runs);
        AddShapedScriptFallbacks(runs, existing, reservedFontSlots, CancellationToken.None);
    }

    /// <summary>Whether the caller chose a fallback font, alone or beside those of the preset.</summary>
    internal bool HasCallerFallbackFont => _embeddedFontFallbacks != null && HasCallerFallback(_embeddedFontFallbacks.Candidates);

    // Fallback fonts the caller chose keep their place, alone or beside the preset's.
    private bool HasCallerFallback(IReadOnlyList<PdfEmbeddedFontFallbackCandidate> candidates) =>
        candidates.Any(candidate => _presetRunFonts?.Contains(candidate.FontName) != true);

    internal static void CollectScriptRuns(string text, Dictionary<string, HashSet<string>> runs) {
        foreach ((string script, string run) in OfficeShapedScriptFonts.EnumerateRuns(text)) AddScriptRun(script, run, runs);
    }

    private static void AddScriptRun(string script, string run, Dictionary<string, HashSet<string>> runs) {
        // A few runs are enough to choose a font.
        const int maximumRunsPerScript = 8;
        if (!runs.TryGetValue(script, out HashSet<string>? samples)) runs.Add(script, samples = new HashSet<string>(StringComparer.Ordinal));
        if (samples.Count < maximumRunsPerScript) samples.Add(run);
    }

    private void AddShapedScriptFallbacks(Dictionary<string, HashSet<string>> runs,
        IReadOnlyList<PdfEmbeddedFontFallbackCandidate> existing, IEnumerable<PdfStandardFont> reservedFontSlots,
        CancellationToken cancellationToken) {
        // One family can serve several scripts.
        const int maximumFontBytes = 64 * 1024 * 1024;
        var families = new List<(PdfEmbeddedFontFamily Family, List<OfficeFontUnicodeRange> Ranges)>();
        foreach (KeyValuePair<string, HashSet<string>> script in runs) {
            foreach (string name in OfficeShapedScriptFonts.InstalledFamiliesFor(script.Key)) {
                cancellationToken.ThrowIfCancellationRequested();
                if (!script.Value.Any(run => OfficeShapedScriptFonts.CanShape(name, run, TextShapingProvider, EffectiveTextShapingLanguage,
                        maximumFontBytes, maximumFontBytes, cancellationToken))
                    || !PdfEmbeddedFontFamily.TryFromSystem(name, out PdfEmbeddedFontFamily? family) || family == null) continue;
                int index = families.FindIndex(item => ReferenceEquals(item.Family, family));
                if (index < 0) families.Add((family, OfficeShapedScriptFonts.RangesFor(script.Key).ToList()));
                else families[index].Ranges.AddRange(OfficeShapedScriptFonts.RangesFor(script.Key));
                break;
            }
        }
        if (families.Count == 0) return;

        bool reapplyAfterFontFamily = _reapplyAfterFontFamily;
        ReleasePreviousFallbackFontSlots(_embeddedFontFallbacks);
        _embeddedFontFallbacks = null;
        RegisterAutomaticFontFallbackCandidates(families
            .Select(item => new PdfEmbeddedFontFallbackCandidate(item.Family, new OfficeFontUnicodeRangeSet(item.Ranges)))
            .Concat(existing).ToList(), reservedFontSlots);
        _presetRunFonts = new HashSet<string>(_embeddedFontFallbacks!.Candidates.Select(candidate => candidate.FontName),
            StringComparer.OrdinalIgnoreCase);
        _reapplyAfterFontFamily = reapplyAfterFontFamily;
    }

    private bool TryRegisterRunFallbacksFromSystem(
        PdfTextFallbackFeatures features,
        IEnumerable<PdfStandardFont> reservedFontSlots,
        string? requiredText) {
        if (_embeddedFontFallbacks != null) return true;

        bool document = (features & PdfTextFallbackFeatures.DocumentFont) != 0;
        bool multilingual = (features & PdfTextFallbackFeatures.MultilingualFonts) != 0;
        bool symbols = (features & PdfTextFallbackFeatures.SymbolAndEmojiFonts) != 0;
        var reservedSlots = new HashSet<PdfStandardFont>();
        foreach (PdfStandardFont slot in reservedFontSlots) AddRegisteredFontFamilySlot(reservedSlots, slot);
        var candidates = new List<PdfEmbeddedFontFallbackCandidate>();
        var registeredFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        if (!string.IsNullOrEmpty(requiredText)) {
            requiredText = PdfCharacterFallback.AddCharactersBehindSelectors(requiredText!);
            int coveredLength = 0;
            int selectableLength = CountRequiredFallbackTextLength(requiredText!);
            // Several East Asian fonts have arrows, shapes, check boxes and dingbats too. Word takes those from Arial or Cambria, and then from a symbol font.
            bool pictographs = UseFontUnitTextLayout && symbols && multilingual && requiredText!.Any(character => PictographRanges.Contains(character));
            foreach ((string familyNames, OfficeFontUnicodeRangeSet? ranges) in new[] {
                         (document ? DefaultDocumentFontFamilyFallback : string.Empty, null),
                         (pictographs ? "Arial, Cambria, " + DefaultDocumentSymbolAndEmojiFontFamilyFallback : string.Empty, PictographRanges),
                         (multilingual ? InstalledMultilingualFontFamilyFallback : string.Empty, null),
                         (symbols ? DefaultDocumentSymbolAndEmojiFontFamilyFallback : string.Empty, (OfficeFontUnicodeRangeSet?)null)
                     }) {
                if (coveredLength == selectableLength || candidates.Count == 6) break;
                if (familyNames.Length == 0) continue;
                coveredLength = AddCoverageDrivenCandidates(
                    EnumerateInstalledCandidates(familyNames, ranges == null ? registeredFamilies : new HashSet<string>(StringComparer.OrdinalIgnoreCase), ranges)
                        // A family that serves the check boxes and dingbats can serve other symbols as well, under a name of its own.
                        .Select(candidate => candidates.Any(chosen => string.Equals(chosen.FontName, candidate.FontName, StringComparison.OrdinalIgnoreCase))
                            ? candidate.WithRegisteredFamilyName(candidate.FontName + " 2") : candidate),
                    requiredText!, 6, candidates, coveredLength, selectableLength);
            }
            if (candidates.Count == 0) return false;
            RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(candidates));
            return true;
        }

        int groupCount = (document ? 1 : 0) + (multilingual ? 1 : 0) + (symbols ? 1 : 0);
        int perGroup = groupCount == 1 ? 2 : 1;
        if (document) AddInstalledRunFallbackCandidates(
            DefaultDocumentFontFamilyFallback,
            perGroup,
            candidates,
            registeredFamilies);
        if (multilingual) AddInstalledRunFallbackCandidates(
            InstalledMultilingualFontFamilyFallback,
            perGroup,
            candidates,
            registeredFamilies);
        if (symbols) AddInstalledRunFallbackCandidates(
            DefaultDocumentSymbolAndEmojiFontFamilyFallback,
            perGroup,
            candidates,
            registeredFamilies);
        if (candidates.Count < 2) {
            foreach (string remaining in new[] {
                         document ? DefaultDocumentFontFamilyFallback : string.Empty,
                         multilingual ? InstalledMultilingualFontFamilyFallback : string.Empty,
                         symbols ? DefaultDocumentSymbolAndEmojiFontFamilyFallback : string.Empty
                     }) {
                if (candidates.Count == 2 || string.IsNullOrEmpty(remaining)) {
                    break;
                }

                AddInstalledRunFallbackCandidates(
                    remaining,
                    2 - candidates.Count,
                    candidates,
                    registeredFamilies);
            }
        }

        return RegisterAutomaticFontFallbackCandidates(candidates, reservedSlots);
    }

    private static void AddInstalledRunFallbackCandidates(
        string familyNames,
        int count,
        List<PdfEmbeddedFontFallbackCandidate> candidates,
        HashSet<string> registeredFamilies) {
        foreach (string familyName in EnumerateOfficeFontFamilyCandidates(familyNames)) {
            if (count == 0) return;
            if (!registeredFamilies.Add(familyName)) continue;
            if (!PdfEmbeddedFontFamily.TryFromSystem(familyName, out PdfEmbeddedFontFamily? family) || family == null) continue;
            candidates.Add(new PdfEmbeddedFontFallbackCandidate(family));
            count--;
        }
    }

    // Arrows, Miscellaneous Technical, Geometric Shapes, and Miscellaneous Symbols and Dingbats.
    private static readonly OfficeFontUnicodeRangeSet PictographRanges = new(new[] {
        new OfficeFontUnicodeRange(0x2190, 0x21FF), new OfficeFontUnicodeRange(0x2300, 0x23FF), new OfficeFontUnicodeRange(0x25A0, 0x27BF)
    });

    private static IEnumerable<PdfEmbeddedFontFallbackCandidate> EnumerateInstalledCandidates(
        string familyNames,
        HashSet<string> registeredFamilies,
        OfficeFontUnicodeRangeSet? ranges) {
        foreach (string familyName in EnumerateOfficeFontFamilyCandidates(familyNames)) {
            if (!registeredFamilies.Add(familyName)) continue;
            if (!PdfEmbeddedFontFamily.TryFromSystem(familyName, out PdfEmbeddedFontFamily? family) || family == null) continue;
            yield return new PdfEmbeddedFontFallbackCandidate(family, ranges);
        }
    }

    internal static int AddCoverageDrivenCandidates(
        IEnumerable<PdfEmbeddedFontFallbackCandidate> available,
        string requiredText,
        int maximumCandidates,
        List<PdfEmbeddedFontFallbackCandidate> candidates,
        int coveredLength,
        int selectableLength) {
        // Check before advancing: the installed enumeration loads each family it yields.
        using IEnumerator<PdfEmbeddedFontFallbackCandidate> enumerator = available.GetEnumerator();
        while (coveredLength != selectableLength && candidates.Count != maximumCandidates && enumerator.MoveNext()) {
            PdfEmbeddedFontFallbackCandidate candidate = enumerator.Current;
            candidates.Add(candidate);
            PdfTextFallbackPlan plan = PdfTextDiagnostics.PlanEmbeddedFontFallbackText(
                requiredText,
                candidates,
                "generated text fallback selection",
                PdfTextShapingMode.UnicodeScalar,
                requireVariationSelectors: true);
            int nextCoveredLength = plan.Segments.Sum(segment => CountRequiredFallbackTextLength(segment.Text));
            if (nextCoveredLength > coveredLength) {
                coveredLength = nextCoveredLength;
            } else {
                candidates.RemoveAt(candidates.Count - 1);
            }
        }
        return coveredLength;
    }

    private static int CountRequiredFallbackTextLength(string text) {
        int length = 0;
        foreach (string element in OfficeIMO.Drawing.OfficeTextElements.Enumerate(text)) {
            int elementLength = 0;
            bool requiresFallback = false;
            for (int index = 0; index < element.Length; index++) {
                char character = element[index];
                if (character < ' ' || character == '\u007F') continue;
                elementLength++;
                if (!char.IsWhiteSpace(character)) requiresFallback = true;
            }
            if (requiresFallback) length = checked(length + elementLength);
        }
        return length;
    }

    /// <summary>
    /// Registers generated-text fallback fonts by resolving an Office-style comma/semicolon-separated system font family list.
    /// Callers do not need to choose PDF standard-font slots; OfficeIMO selects available slots and preserves explicit fallback sets.
    /// </summary>
    /// <param name="familyNames">System font family candidates, for example <c>Segoe UI Emoji, Noto Emoji, DejaVu Sans</c>.</param>
    /// <param name="maxFallbackFonts">Maximum number of installed fallback font families to register.</param>
    /// <returns>The current options for fluent chaining.</returns>
    public PdfCreateOptions UseEmbeddedFontFallbacksFromSystem(string? familyNames, int maxFallbackFonts = 2) {
        TryRegisterEmbeddedFontFallbacksFromSystem(familyNames, maxFallbackFonts);
        return this;
    }

    /// <summary>
    /// Tries to register generated-text fallback fonts from installed system font families without requiring callers to choose PDF font slots.
    /// Existing explicit <see cref="EmbeddedFontFallbacks"/> are preserved.
    /// </summary>
    /// <param name="familyNames">System font family candidates, for example <c>Segoe UI Emoji, Noto Emoji, DejaVu Sans</c>.</param>
    /// <param name="maxFallbackFonts">Maximum number of installed fallback font families to register.</param>
    /// <returns>True when fallback fonts are already configured or at least one installed fallback was registered.</returns>
    public bool TryRegisterEmbeddedFontFallbacksFromSystem(string? familyNames, int maxFallbackFonts = 2) {
        return TryRegisterEmbeddedFontFallbacksFromSystem(familyNames, maxFallbackFonts, Array.Empty<PdfStandardFont>());
    }

    internal bool TryRegisterEmbeddedFontFallbacksFromSystem(
        string? familyNames,
        int maxFallbackFonts = 2,
        IEnumerable<PdfStandardFont>? reservedFontSlots = null,
        string? requiredText = null) {
        if (maxFallbackFonts <= 0) {
            throw new ArgumentOutOfRangeException(nameof(maxFallbackFonts), "Maximum fallback font count must be positive.");
        }

        if (_embeddedFontFallbacks != null) {
            return true;
        }

        if (string.IsNullOrWhiteSpace(familyNames)) {
            return false;
        }

        var candidates = new List<PdfEmbeddedFontFallbackCandidate>();
        var registeredFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string familyName in EnumerateOfficeFontFamilyCandidates(familyNames!)) {
            if (candidates.Count == maxFallbackFonts) {
                break;
            }

            if (!registeredFamilies.Add(familyName)) {
                continue;
            }

            if (PdfEmbeddedFontFamily.TryFromSystem(familyName, out PdfEmbeddedFontFamily? family) &&
                family != null) {
                candidates.Add(new PdfEmbeddedFontFallbackCandidate(family));
            }
        }

        if (candidates.Count == 0) {
            return false;
        }

        return RegisterAutomaticFontFallbackCandidates(candidates, reservedFontSlots ?? Array.Empty<PdfStandardFont>());
    }

    /// <summary>
    /// Keeps every resolved automatic fallback when compatibility slots are occupied,
    /// using distinct named resources without replacing caller fonts.
    /// </summary>
    internal bool RegisterAutomaticFontFallbackCandidates(
        IReadOnlyList<PdfEmbeddedFontFallbackCandidate> candidates,
        IEnumerable<PdfStandardFont> reservedFontSlots) {
        if (_embeddedFontFallbacks != null) return true;
        if (candidates.Count == 0) return false;
        PdfStandardFont[] slots = GetAvailableEmbeddedFallbackFontSlots(candidates.Count, reservedFontSlots).ToArray();
        if (slots.Length == candidates.Count) {
            RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(candidates, slots));
            return true;
        }

        // Reserve fresh names even when a caller family has the same regular bytes:
        // installing a regular-only fallback must not replace its styled faces.
        var prospectiveFamilies = _namedFontFamilies == null
            ? new Dictionary<string, PdfEmbeddedFontFamily>(StringComparer.Ordinal)
            : new Dictionary<string, PdfEmbeddedFontFamily>(_namedFontFamilies, StringComparer.Ordinal);
        var namedCandidates = new List<PdfEmbeddedFontFallbackCandidate>(candidates.Count);
        foreach (PdfEmbeddedFontFallbackCandidate candidate in candidates) {
            string name = CreatePromotedFallbackFamilyName(candidate.FontName, PdfStandardFont.Helvetica, prospectiveFamilies);
            PdfEmbeddedFontFallbackCandidate namedCandidate = candidate.WithRegisteredFamilyName(name);
            namedCandidates.Add(namedCandidate);
            prospectiveFamilies.Add(NormalizeNamedFontFamilyKey(name), namedCandidate.FontFamilySnapshot);
        }
        RegisterEmbeddedFontFallbacks(new PdfEmbeddedFontFallbackSet(namedCandidates));
        // Only these automatic registrations belong to the fallback lifecycle.
        // A later caller registration transfers the family out of this set.
        _automaticFallbackOwnedNamedFamilyKeys = new HashSet<string>(
            namedCandidates.Select(candidate => NormalizeNamedFontFamilyKey(candidate.FontName)), StringComparer.Ordinal);
        return true;
    }
}
