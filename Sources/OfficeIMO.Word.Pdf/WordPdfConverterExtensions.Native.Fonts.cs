using System.Runtime.CompilerServices;
using OfficeIMO.Drawing;
using PdfCore = OfficeIMO.Pdf;

namespace OfficeIMO.Word.Pdf {

    public static partial class WordPdfConverterExtensions {
        private sealed class NativeFontMap {
            private readonly Dictionary<string, PdfCore.PdfStandardFont> _fontSlots = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, string> _namedFontFamilies = new(StringComparer.OrdinalIgnoreCase);
            private readonly HashSet<string> _reportedFontSubstitution = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, IReadOnlyList<string>> _declaredFontAlternates = new(StringComparer.OrdinalIgnoreCase);
            private readonly PdfCore.PdfConversionReport? _report;
            private PdfCore.PdfCreateOptions? _resolvedOptions;

            /// <summary>The faces that set the document's equations, or <see langword="null"/> when none is available.</summary>
            public OfficeFontFaceCollection? MathFonts { get; set; }
            public string MathFontFamily { get; set; } = "math";
            /// <summary>The line metrics of the math font: Word gives a display equation the height of this font's line.</summary>
            public OfficeOpenTypeLineMetrics? MathLineMetrics { get; set; }
            /// <summary>The equations drawn as typeset math; the rest are written as text and reported.</summary>
            public HashSet<OfficeXmlNode> DrawnEquations { get; } = new();
            /// <summary>The export's cancellation, which every equation observes while it is laid out.</summary>
            public System.Threading.CancellationToken CancellationToken { get; set; }
            /// <summary>The pictures the document's lists show as bullets.</summary>
            public NativePictureBullets? PictureBullets { get; set; }

            private readonly bool _windowsEdition;

            public NativeFontMap() : this(null) { }

            public NativeFontMap(PdfCore.PdfConversionReport? report, WordDocument? document = null, bool windowsEdition = true) {
                _report = report;
                _windowsEdition = windowsEdition;
                if (document.FontTableNode() is { Exists: true } fonts) {
                    foreach (OfficeXmlNode font in fonts.WElements("font")) {
                        string? primary = font.WAttr("name");
                        string? alternateNames = font.WChild("altName").WVal();
                        // Word doesn't draw a Japanese font with a Latin one.
                        bool latinAlternate = font.WChild("charset").WAttr("val") == "80" && !string.IsNullOrWhiteSpace(alternateNames) &&
                            PdfCore.PdfStandardFontMapper.TryMapFontFamily(OfficeFontFamilyParser.Quote(alternateNames!.Trim()), out _);
                        if (!string.IsNullOrWhiteSpace(primary)) {
                            _eastAsianSubstitutes[NormalizeNativeFontFamily(primary!)] =
                                GetNativeEastAsianSubstitutes(primary!, font.WChild("charset").WAttr("val"), font.WChild("family").WVal(), latinAlternate, windowsEdition);
                            _latinSubstitutes[NormalizeNativeFontFamily(primary!)] = GetNativeLatinSubstitutes(font);
                        }
                        if (latinAlternate || string.IsNullOrWhiteSpace(primary) || string.IsNullOrWhiteSpace(alternateNames)) continue;
                        string key = NormalizeNativeFontFamily(primary!);
                        if (_declaredFontAlternates.ContainsKey(key)) continue;
                        int maximumAlternates = OfficeFontFamilyParser.DefaultMaximumCandidates - 1;
                        var alternates = new List<string>(maximumAlternates);
                        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { key };
                        // Word treats the complete value as one alternate name; retain
                        // parsed fallback ordering only after that literal lookup.
                        string literalAlternate = alternateNames!.Trim();
                        if (literalAlternate.Length <= OfficeFontFamilyParser.DefaultMaximumFamilyNameLength &&
                            seen.Add(NormalizeNativeFontFamily(literalAlternate))) {
                            alternates.Add(literalAlternate);
                        }
                        foreach (string alternate in OfficeFontFamilyParser.Parse(alternateNames,
                                     maximumCandidates: maximumAlternates)) {
                            if (alternates.Count >= maximumAlternates) break;
                            if (seen.Add(NormalizeNativeFontFamily(alternate))) alternates.Add(alternate);
                        }
                        if (alternates.Count > 0) _declaredFontAlternates[key] = alternates;
                    }
                }
            }

            private readonly Dictionary<string, IReadOnlyList<string>> _eastAsianSubstitutes = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, IReadOnlyList<string>> _latinSubstitutes = new(StringComparer.OrdinalIgnoreCase);

            /// <summary>
            /// The fonts Word draws an unknown Latin font with; empty for a family the PDF fonts stand in for.
            /// A caller that chose its own fonts gets only the ones it registered.
            /// </summary>
            public IEnumerable<string> GetLatinSubstitutes(string familyName, PdfCore.PdfCreateOptions options) {
                if (PdfCore.PdfStandardFontMapper.TryMapFontFamily(OfficeFontFamilyParser.Quote(familyName), out _)) return Array.Empty<string>();
                IReadOnlyList<string> candidates = _latinSubstitutes.TryGetValue(NormalizeNativeFontFamily(familyName), out IReadOnlyList<string>? substitutes) ? substitutes
                    : GetNativeKnownSubstitutes(familyName) ?? NativeUndescribedFontSubstitutes;
                return UsesInstalledFonts ? candidates
                    : candidates.Where(candidate => options.TryResolveNamedOfficeFontFamily(OfficeFontFamilyParser.Quote(candidate), out _));
            }

            /// <summary>Whether Word draws the font's characters beyond the ANSI set with Calibri. It does so once the font table lists the font.</summary>
            public bool DrawsOnlyAnsi(string? familyName) => UsesInstalledFonts &&
                string.Equals(familyName?.Trim(), NativeAnsiOnlyFont, StringComparison.OrdinalIgnoreCase) &&
                _latinSubstitutes.ContainsKey(NormalizeNativeFontFamily(NativeAnsiOnlyFont));

            /// <summary>The installed fonts Word draws a missing font with, from the character set its font-table entry declares.</summary>
            public IReadOnlyList<string> GetFontTableSubstitutes(string familyName) =>
                _eastAsianSubstitutes.TryGetValue(NormalizeNativeFontFamily(familyName), out IReadOnlyList<string>? substitutes)
                    ? substitutes : Array.Empty<string>();

            /// <summary>Whether the font table describes the family as an East Asian font, or null when it has no entry. Word ignores such an entry for a Latin font it knows.</summary>
            public bool? HasEastAsianCharset(string familyName) =>
                _eastAsianSubstitutes.TryGetValue(NormalizeNativeFontFamily(familyName), out IReadOnlyList<string>? substitutes)
                    ? substitutes.Count > 0 && !PdfCore.PdfStandardFontMapper.TryMapFontFamily(OfficeFontFamilyParser.Quote(familyName), out _) : null;

            /// <summary>The characters that text in symbol fonts stands for.</summary>
            public HashSet<string> SymbolText { get; } = new(StringComparer.Ordinal);

            /// <summary>The Arabic and Hebrew characters of the text.</summary>
            public HashSet<int> RightToLeftText { get; } = new();

            // Each family has one entry per face, because its faces can cover different characters.
            private readonly Dictionary<string, NativeRightToLeftSubstitute?[]> _rightToLeftSubstitutes = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<PdfCore.PdfStandardFont, NativeRightToLeftSubstitute?[]> _rightToLeftSlotSubstitutes = new();
            private PdfCore.PdfStandardFont _defaultFontSlot;

            public NativeRightToLeftSubstitute? GetRightToLeftSubstitute(string? registeredFamily, PdfCore.PdfStandardFont? slot, bool bold, bool italic) {
                NativeRightToLeftSubstitute?[]? faces;
                if (registeredFamily != null) _rightToLeftSubstitutes.TryGetValue(registeredFamily, out faces);
                else _rightToLeftSlotSubstitutes.TryGetValue(slot.HasValue ? PdfCore.PdfStandardFontMapper.GetFontFamily(slot.Value) : _defaultFontSlot, out faces);
                return faces?[(bold ? 1 : 0) + (italic ? 2 : 0)];
            }

            /// <summary>Finds the fonts that draw Arabic and Hebrew letters for the registered families without them.</summary>
            public void RegisterRightToLeftSubstitutes(PdfCore.PdfCreateOptions options, Action<string> register) {
                foreach (string family in _namedFontFamilies.Values.Distinct(StringComparer.OrdinalIgnoreCase).ToArray()) {
                    string name = OfficeFontFamilyParser.Quote(family);
                    _rightToLeftSubstitutes[name] = FindFaces((bold, italic) =>
                        options.TryResolveNamedFontFace(name, bold, italic, out PdfCore.PdfNamedFontFace face) &&
                        options.TryGetNamedFontData(face, out byte[]? data, out _) ? data : null);
                }
                _defaultFontSlot = PdfCore.PdfStandardFontMapper.GetFontFamily(options.DefaultFont);
                foreach (PdfCore.PdfStandardFont slot in _fontSlots.Values.Concat(new[] { _defaultFontSlot }).Distinct().ToArray()) {
                    _rightToLeftSlotSubstitutes[slot] = FindFaces((bold, italic) =>
                        options.TryGetEmbeddedStandardFont(PdfCore.PdfStandardFontMapper.GetStyledFont(slot, bold, italic), out PdfCore.PdfEmbeddedFont? embedded) ||
                        options.TryGetEmbeddedStandardFont(slot, out embedded) ? embedded!.DataSnapshot : null);
                }

                NativeRightToLeftSubstitute?[] FindFaces(Func<bool, bool, byte[]?> read) {
                    var fonts = new byte[]?[4];
                    var faces = new NativeRightToLeftSubstitute?[4];
                    for (int face = 0; face < faces.Length; face++) {
                        fonts[face] = read((face & 1) != 0, (face & 2) != 0);
                        // A face the family lacks is drawn with one of its others.
                        int known = Array.FindIndex(fonts, 0, face, font => ReferenceEquals(font, fonts[face]));
                        faces[face] = known >= 0 ? faces[known] : fonts[face] is { } data ? Find(data) : null;
                    }
                    return faces;
                }

                NativeRightToLeftSubstitute? Find(byte[] font) {
                    if (OfficeOpenTypeReader.TryCreate(font) is not { } own || own.MapGlyph(0x0628) != 0 && own.MapGlyph(0x05D0) != 0 && RightToLeftText.All(codePoint => own.MapGlyph(codePoint) != 0)) return null;
                    string name = GetNativeRightToLeftSubstitute(own);
                    register(name);
                    PdfCore.PdfStandardFont? slot = null;
                    if (!TryGetNamedFontFamily(name, out string? named)) {
                        if (!TryGetFontSlot(name, out PdfCore.PdfStandardFont standard) || !options.HasEmbeddedStandardFontFamily(standard)) return null;
                        slot = standard;
                    }
                    return new NativeRightToLeftSubstitute(own, named, slot);
                }
            }

            /// <summary>Whether missing fonts and East Asian characters take the installed fonts Word would use; otherwise only registered ones.</summary>
            public bool UsesInstalledFonts { get; set; }

            private readonly Dictionary<string, List<NativeEastAsianFont>> _eastAsianFonts = new(StringComparer.OrdinalIgnoreCase);
            // Characters no candidate of a declared font covers, and the candidates already read, so later runs don't try them again.
            private readonly Dictionary<string, HashSet<int>> _uncoveredEastAsian = new(StringComparer.OrdinalIgnoreCase);
            private readonly Dictionary<string, NativeEastAsianFont?> _eastAsianCandidates = new(StringComparer.OrdinalIgnoreCase);

            // The fonts that come with the document as registered names, with whether the font table gives them an East Asian character set.
            private readonly Dictionary<string, bool> _embeddedFonts = new(StringComparer.OrdinalIgnoreCase);

            public void AddEmbeddedFont(string family, bool eastAsian) => _embeddedFonts[NormalizeNativeFontFamily(OfficeFontFamilyParser.Quote(family))] = eastAsian;

            /// <summary>
            /// Word leaves more room between lines of an East Asian font. An installed font counts as one by its code pages; a font
            /// that comes with the document by the character set of its font table entry, and never in complex script text.
            /// </summary>
            public bool OmitsEastAsianLeading(string? family, bool complexScript) => _embeddedFonts.Count > 0 && family != null &&
                _embeddedFonts.TryGetValue(NormalizeNativeFontFamily(family), out bool eastAsian) && (complexScript || !eastAsian);

            public IReadOnlyList<NativeEastAsianFont> GetEastAsianFonts(string? declaredFamily) =>
                _eastAsianFonts.TryGetValue(NormalizeNativeFontFamily(declaredFamily ?? string.Empty), out List<NativeEastAsianFont>? fonts)
                    ? fonts : Array.Empty<NativeEastAsianFont>();

            /// <summary>
            /// Registers installed fonts for the given East Asian characters: the declared font, its alternate names,
            /// the font for its character set, then the faces Word links for characters still missing.
            /// </summary>
            public void RegisterEastAsianFonts(PdfCore.PdfCreateOptions options, string? declaredFamily, HashSet<int> codePoints, bool useInstalled) {
                string key = NormalizeNativeFontFamily(declaredFamily ?? string.Empty);
                if (!_eastAsianFonts.TryGetValue(key, out List<NativeEastAsianFont>? fonts)) _eastAsianFonts[key] = fonts = new List<NativeEastAsianFont>();
                if (!_uncoveredEastAsian.TryGetValue(key, out HashSet<int>? uncovered)) _uncoveredEastAsian[key] = uncovered = new HashSet<int>();
                codePoints.RemoveWhere(codePoint => uncovered.Contains(codePoint) || fonts.Any(font => font.Covers(codePoint)));
                if (codePoints.Count == 0) return;
                IEnumerable<string> names = string.IsNullOrWhiteSpace(declaredFamily) ? Array.Empty<string>()
                    : new[] { declaredFamily!.Trim() }.Concat(GetDeclaredFontAlternates(declaredFamily)).Concat(GetFontTableSubstitutes(declaredFamily!));
                foreach (string name in useInstalled ? names.Concat(NativeEastAsianFontLinks) : names) {
                    PdfCore.PdfEmbeddedFontFamily? family = null;
                    string quoted = OfficeFontFamilyParser.Quote(name);
                    bool registered = options.TryResolveNamedOfficeFontFamily(quoted, out string? registeredName) && registeredName != null &&
                        options.NamedFontFamilies.TryGetValue(registeredName, out family);
                    if (!registered && (!useInstalled || !PdfCore.PdfEmbeddedFontFamily.TryFromSystem(name, out family) || family == null)) continue;
                    if (!_eastAsianCandidates.TryGetValue(family!.FamilyName, out NativeEastAsianFont? font)) {
                        font = OfficeOpenTypeReader.TryCreate(family.RegularSnapshot) is { } reader
                            ? new NativeEastAsianFont(OfficeFontFamilyParser.Quote(family.FamilyName), reader) : null;
                        _eastAsianCandidates.Add(family.FamilyName, font);
                    }
                    if (font == null) continue;
                    if (fonts.Any(known => string.Equals(known.Family, font.Family, StringComparison.OrdinalIgnoreCase)) ||
                        !codePoints.Any(font.Covers)) continue;
                    if (!registered && !options.TryRegisterNamedFontFamily(family!)) break;
                    fonts.Add(font);
                    codePoints.RemoveWhere(font.Covers);
                    if (codePoints.Count == 0) return;
                }
                uncovered.UnionWith(codePoints);
            }

            public IReadOnlyList<string> GetDeclaredFontAlternates(string? familyName) =>
                !string.IsNullOrWhiteSpace(familyName) &&
                _declaredFontAlternates.TryGetValue(NormalizeNativeFontFamily(familyName!), out IReadOnlyList<string>? alternates)
                    ? alternates : Array.Empty<string>();

            public bool UsePdfDefaultForDocumentDefaultFont { get; private set; }

            public double? DefaultFontSize => _resolvedOptions?.DefaultFontSize.ToPoints();

            public PdfCore.PdfStandardFont? DefaultFont => _resolvedOptions?.DefaultFont;

            /// <summary>True when the resolved options draw <paramref name="fontSlot"/> with an embedded font program.</summary>
            public bool HasEmbeddedFont(PdfCore.PdfStandardFont fontSlot) =>
                _resolvedOptions?.HasEmbeddedStandardFontFamily(fontSlot) == true;

            public double? MeasureText(PdfCore.PdfTextRun run) => run.InlineElement is { } inline ? inline.Width.ToPoints() : _resolvedOptions == null
                ? null : PdfCore.PdfWriter.MeasurePositionedText(run, _resolvedOptions);

            /// <summary>Whether a family is a symbol font with a glyph at a private-use code. A font that stands in for one has its characters, not its codes.</summary>
            public bool DrawsSymbolCode(string family, char code) => PdfCore.PdfSymbolicFontEncoding.ForFamily(family) != null && _resolvedOptions != null &&
                _resolvedOptions.TryResolveNamedFontFace(family, bold: false, italic: false, out PdfCore.PdfNamedFontFace face) &&
                _resolvedOptions.TryGetNamedFontProgram(face, out PdfCore.PdfTrueTypeFontProgram? program) &&
                program is { UsesSymbolCodes: true } && program.TryGetGlyphId(code, out int glyph) && glyph > 0;

            /// <summary>The size a run is painted at, which is smaller for subscript and superscript text.</summary>
            public double MeasureFontSize(PdfCore.PdfTextRun run, double defaultSize) =>
                run.Baseline == OfficeTextBaseline.Normal || run.FontSize == null || _resolvedOptions == null ? run.FontSize?.ToPoints() ?? defaultSize
                : PdfCore.PdfWriter.MeasureRenderedFontSize(run, _resolvedOptions);

            /// <summary>The parts of a bold run with what each of its characters gains when its font has no bold face, or null when none does.</summary>
            public IReadOnlyList<PdfCore.PdfTextRun>? WidenSyntheticBold(PdfCore.PdfTextRun run) => _resolvedOptions == null
                ? null : PdfCore.PdfWriter.WidenSyntheticBold(run, _resolvedOptions);

            /// <summary>
            /// The parts of a run with emoji that its font lacks, or null without one. Word for Mac draws those with Apple Color Emoji,
            /// whose glyphs are an em wide and whose line reaches 1 em above the baseline and 0.3125 em below it.
            /// </summary>
            public IReadOnlyList<PdfCore.PdfTextRun>? SquareMissingEmoji(PdfCore.PdfTextRun run) => _windowsEdition || _resolvedOptions == null
                ? null : PdfCore.PdfWriter.SquareMissingEmoji(run, 1D, 0.3125D, _resolvedOptions);

            /// <summary>The height that blocks take at a width, or null when it is not known before they are laid out.</summary>
            public double? MeasureFlowHeight(IReadOnlyList<PdfCore.IPdfBlock> blocks, double width) => _resolvedOptions == null
                ? null : PdfCore.PdfWriter.MeasureFlowHeight(blocks, width, _resolvedOptions);

            public PdfCore.PdfWriter.PositionedTextBoxMeasurement? MeasureTextBox(PdfCore.PdfTextRun run) => _resolvedOptions == null
                ? null : PdfCore.PdfWriter.MeasurePositionedTextBox(run, _resolvedOptions);

            public PdfCore.PdfWriter.TextDecorationMeasurement? MeasureStrikethrough(PdfCore.PdfTextRun run,
                double pointsPerPixel) => _resolvedOptions == null ? null :
                    PdfCore.PdfWriter.MeasureStrikethrough(run, _resolvedOptions, pointsPerPixel);

            public IReadOnlyList<(PdfCore.PdfWriter.TextDecorationMeasurement Band, OfficeTextDecorationStyle Style)>? MeasureUnderlineBands(PdfCore.PdfTextRun run,
                double pointsPerPixel, bool thick) => _resolvedOptions == null ? null :
                    PdfCore.PdfWriter.MeasureUnderlineBands(run, _resolvedOptions, pointsPerPixel, thick);

            public void ReportCheckBoxAppearanceFallback(string fieldName, bool isChecked) =>
                _report?.Add(new PdfCore.PdfConversionWarning("OfficeIMO.Word.Pdf",
                    "native-check-box-glyph-appearance-unavailable", "word:contentControl[" + fieldName + "]",
                    "The authored " + (isChecked ? "checked" : "unchecked") +
                    " glyph could not be represented by the available PDF fonts; the field uses the standard check box appearance for that state."));

            public void ReportInlineControlStaticBackground(string fieldName) =>
                _report?.Add(new PdfCore.PdfConversionWarning("OfficeIMO.Word.Pdf",
                    "native-inline-control-background-static", "word:contentControl[" + fieldName + "]",
                    "The content control retains static text so its run background stays beneath surrounding paragraph text; it is not an editable PDF field.",
                    severity: OfficeDiagnosticSeverity.Warning,
                    lossKind: OfficeIMO.OfficeConversionLossKind.Omission));

            public void PreferPdfDefaultForDocumentDefaultFont() =>
                UsePdfDefaultForDocumentDefaultFont = true;

            public void AttachResolvedOptions(PdfCore.PdfCreateOptions options) =>
                _resolvedOptions = options ?? throw new ArgumentNullException(nameof(options));

            public void Register(string familyName, PdfCore.PdfStandardFont fontSlot) {
                if (string.IsNullOrWhiteSpace(familyName)) {
                    return;
                }

                _fontSlots[NormalizeNativeFontFamily(familyName)] = PdfCore.PdfStandardFontMapper.GetFontFamily(fontSlot);
            }

            public bool TryGetFontSlot(string? familyName, out PdfCore.PdfStandardFont fontSlot) {
                fontSlot = PdfCore.PdfStandardFont.Helvetica;
                return !string.IsNullOrWhiteSpace(familyName) &&
                    _fontSlots.TryGetValue(NormalizeNativeFontFamily(familyName!), out fontSlot);
            }

            public void RegisterNamed(string familyName, string registeredFamilyName) {
                if (string.IsNullOrWhiteSpace(familyName) || string.IsNullOrWhiteSpace(registeredFamilyName)) {
                    return;
                }

                _namedFontFamilies[NormalizeNativeFontFamily(familyName)] = registeredFamilyName.Trim();
            }

            public bool TryGetNamedFontFamily(string? familyName, out string? registeredFamilyName) {
                registeredFamilyName = null;
                if (string.IsNullOrWhiteSpace(familyName) ||
                    !_namedFontFamilies.TryGetValue(NormalizeNativeFontFamily(familyName!), out string? rawFamilyName)) return false;
                // PDF font-family properties accept lists; a resolved document
                // family remains one literal name even when it contains a comma.
                registeredFamilyName = OfficeFontFamilyParser.Quote(rawFamilyName);
                return true;
            }

            /// <summary>
            /// Finds the family the resolved PDF settings draw <paramref name="familyName"/> with: a rendering profile's
            /// family, a configured substitution or a registered named family. Nothing is registered or reported.
            /// </summary>
            public bool TryResolveConfiguredFontFamily(string familyName, out string? registeredFamilyName) {
                registeredFamilyName = null;
                if (_resolvedOptions == null || string.IsNullOrWhiteSpace(familyName)) return false;
                string literalFamily = OfficeFontFamilyParser.Quote(familyName.Trim());
                if (_resolvedOptions.HasRenderingProfileFamilyPlanner(literalFamily)) {
                    registeredFamilyName = literalFamily;
                    return true;
                }
                if (!_resolvedOptions.TryResolveNamedOfficeFontFamily(literalFamily, out string? registered) || registered == null) return false;
                registeredFamilyName = OfficeFontFamilyParser.Quote(registered);
                return true;
            }

            public bool TryResolveLineSpacingRatio(string? familyName, bool bold, bool italic, bool complexScript, out double ratio) {
                ratio = 0D;
                if (_resolvedOptions == null || string.IsNullOrWhiteSpace(familyName)) {
                    return false;
                }

                if (_namedFontFamilies.TryGetValue(NormalizeNativeFontFamily(familyName!), out string? registeredFamilyName) &&
                    TryResolveNamedLineSpacingRatio(_resolvedOptions, registeredFamilyName, bold, italic,
                        OmitsEastAsianLeading(OfficeFontFamilyParser.Quote(registeredFamilyName), complexScript), out ratio)) {
                    return true;
                }

                if (TryGetFontSlot(familyName, out PdfCore.PdfStandardFont fontSlot) ||
                    PdfCore.PdfStandardFontMapper.TryMapFontFamily(OfficeFontFamilyParser.Quote(familyName!), out fontSlot)) {
                    return TryResolveSlotLineSpacingRatio(_resolvedOptions, fontSlot, out ratio);
                }

                return false;
            }

            public bool TryResolveDefaultLineSpacingRatio(out double ratio) {
                ratio = 0D;
                return _resolvedOptions != null &&
                       TryResolveSlotLineSpacingRatio(_resolvedOptions, _resolvedOptions.DefaultFont, out ratio);
            }

            private static bool TryResolveNamedLineSpacingRatio(
                PdfCore.PdfCreateOptions options,
                string? registeredFamilyName,
                bool bold,
                bool italic,
                bool omitsEastAsianLeading,
                out double ratio) {
                ratio = 0D;
                if (string.IsNullOrWhiteSpace(registeredFamilyName)) {
                    return false;
                }

                if (options.NamedFontFamilies.TryGetValue(
                        registeredFamilyName!,
                        out PdfCore.PdfEmbeddedFontFamily? family)) {
                    // The faces of a family can differ in height: Book Antiqua Bold has a shorter line than the regular face.
                    byte[]? face = bold && italic ? family.BoldItalicSnapshot : bold ? family.BoldSnapshot : italic ? family.ItalicSnapshot : null;
                    return TryResolveEmbeddedLineSpacingRatio(face ?? family.RegularSnapshot, options, out ratio, omitsEastAsianLeading);
                }

                if (!options.TryGetRenderingProfileFamilyFallbacks(
                        OfficeFontFamilyParser.Quote(registeredFamilyName!),
                        out PdfCore.PdfEmbeddedFontFallbackSet? planner)
                    || planner == null) {
                    return false;
                }

                bool resolved = false;
                double maximumRatio = 0D;
                foreach (PdfCore.PdfEmbeddedFontFallbackCandidate candidate in
                         planner.Candidates) {
                    if (TryResolveEmbeddedLineSpacingRatio(
                            candidate.DataSnapshot,
                            options,
                            out double candidateRatio)) {
                        maximumRatio = Math.Max(maximumRatio, candidateRatio);
                        resolved = true;
                    }
                }

                ratio = maximumRatio;
                return resolved;
            }

            private static bool TryResolveSlotLineSpacingRatio(
                PdfCore.PdfCreateOptions options,
                PdfCore.PdfStandardFont slot,
                out double ratio) {
                PdfCore.PdfStandardFont normalized = PdfCore.PdfStandardFontMapper.GetFontFamily(slot);
                if (options.TryGetEmbeddedStandardFont(normalized, out PdfCore.PdfEmbeddedFont? embedded) && embedded != null &&
                    TryResolveEmbeddedLineSpacingRatio(embedded.DataSnapshot, options, out ratio)) {
                    return true;
                }

                // Standard PDF fonts expose no portable font program to inspect.
                ratio = NativeDefaultParagraphLineHeight;
                return true;
            }

            // Embedded font data is an immutable snapshot, so its metrics are read once per array rather than per paragraph.
            private static readonly System.Runtime.CompilerServices.ConditionalWeakTable<byte[], StrongBox<OfficeOpenTypeLineMetrics?>> EmbeddedLineMetrics = new();

            private static bool TryResolveEmbeddedLineSpacingRatio(byte[] fontData, PdfCore.PdfCreateOptions options, out double ratio,
                bool omitsEastAsianLeading = false) {
                OfficeOpenTypeLineMetrics? metrics = EmbeddedLineMetrics.GetValue(fontData,
                    static data => new StrongBox<OfficeOpenTypeLineMetrics?>(OfficeOpenTypeLineMetrics.TryRead(data))).Value;
                if (options.UseHorizontalHeaderLineMetrics) metrics = metrics?.WithHorizontalHeaderLine();
                if (omitsEastAsianLeading) metrics = metrics?.WithoutEastAsianLeading();
                ratio = metrics?.HorizontalAdvanceRatio ?? 0D;
                return ratio >= 0.8D && ratio <= 2D;
            }

            public void ReportSlotExhaustion(string familyName, PdfCore.PdfStandardFont fallbackSlot, string? occupyingFontFamily) {
                string normalizedFamily = NormalizeNativeFontFamily(familyName);
                if (_report == null || !_reportedFontSubstitution.Add(normalizedFamily)) {
                    return;
                }

                PdfCore.PdfStandardFont normalizedSlot = PdfCore.PdfStandardFontMapper.GetFontFamily(fallbackSlot);
                string message = string.IsNullOrWhiteSpace(occupyingFontFamily)
                    ? "The installed font family could not receive a distinct embedded PDF family slot because all standard-family slots are occupied; runs use the mapped PDF family " + normalizedSlot + "."
                    : "The installed font family could not receive a distinct embedded PDF family slot because all standard-family slots are occupied; runs use the occupying embedded family '" + occupyingFontFamily + "' in the logical " + normalizedSlot + " slot.";
                var details = new Dictionary<string, string> {
                    ["fontFamily"] = familyName,
                    ["fallbackSlot"] = normalizedSlot.ToString()
                };
                if (!string.IsNullOrWhiteSpace(occupyingFontFamily)) {
                    details["occupyingFontFamily"] = occupyingFontFamily!;
                }

                _report.Add(new PdfCore.PdfConversionWarning(
                    "OfficeIMO.Word.Pdf",
                    "native-font-family-slot-exhausted",
                    "word:font[" + familyName + "]",
                    message,
                    details: details));
            }

            public void ReportFontSubstitution(
                PdfCore.PdfCreateOptions options,
                string familyName,
                PdfCore.PdfStandardFont? fallbackSlot,
                string? resolvedFontFamily = null,
                bool sourceFontEmbeddingAllowed = true,
                string? sourceFontFamilyRequest = null) {
                string normalizedFamily = NormalizeNativeFontFamily(familyName);
                if (_report == null || !_reportedFontSubstitution.Add(normalizedFamily)) {
                    return;
                }

                _report.Add(options.CreateFontFamilySubstitutionWarning(
                    "OfficeIMO.Word.Pdf",
                    "font-family-substitution",
                    "word:font[" + familyName + "]",
                    familyName,
                    fallbackSlot,
                    resolvedFontFamily,
                    sourceFontEmbeddingAllowed: sourceFontEmbeddingAllowed,
                    sourceFontFamilyRequest: sourceFontFamilyRequest));
            }
        }

        /// <summary>The fonts the mark of a paragraph without text names. A right-to-left mark has the complex-script font, as such text has.</summary>
        private static IEnumerable<string> GetNativeEmptyParagraphMarkFontFamilies(WordParagraph paragraph, IReadOnlyList<WordParagraph> runs) {
            if (runs.Any(run => IsNativeParagraphMetricBearingRun(run, paragraph,
                paragraph.Node().Ancestor(WordXml.W, "footnote").Exists || paragraph.Node().Ancestor(WordXml.W, "endnote").Exists))) return Array.Empty<string>();
            OfficeXmlNode mark = paragraph.Node().WChild("pPr").WChild("rPr");
            IEnumerable<string> named = EnumerateNativeRunFontFamilies(paragraph._document, mark.WChild("rFonts"));
            return IsNativeComplexScriptRun(paragraph, mark) && ResolveNativeComplexScriptFontFamily(paragraph, mark) is { } complexScript
                ? new[] { complexScript }.Concat(named) : named;
        }

        private static void RegisterNativeThemeStyleFonts(
            WordDocument document,
            PdfCore.PdfCreateOptions pdfOptions,
            HashSet<PdfCore.PdfStandardFont> registeredFontSlots,
            bool allowSystemFontEmbedding,
            NativeFontMap nativeFontMap) {
            var registeredFamilies = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (WordSection section in document.Sections) {
                foreach (WordElement element in EnumerateNativeTableOfContentsElements(section)) {
                    if (element is not WordParagraph paragraph ||
                        GetNativeTableOfContentsHeadingLevel(paragraph) <= 0) {
                        continue;
                    }

                    RegisterNativeFontCandidates(
                        ResolveNativeParagraphStyleFontFamilies(document, paragraph.StyleId),
                        pdfOptions,
                        registeredFamilies,
                        registeredFontSlots,
                        allowSystemFontEmbedding,
                        nativeFontMap);
                }
            }
        }

        private static IEnumerable<string> ResolveNativeParagraphStyleFontFamilies(WordDocument? document, string? styleId) {
            IReadOnlyList<OfficeXmlNode> styleChain = GetNativeParagraphStyleChain(document, styleId);
            NativeRunFontFamilies families = default;
            foreach (OfficeXmlNode style in styleChain) {
                OfficeXmlNode runFonts = style.WChild("rPr").WChild("rFonts");
                families = GetNativeRunFontFamilies(document, runFonts).Inherit(families);
            }

            return families.Enumerate();
        }

        private static string? ResolveNativeRunFontsFamily(WordDocument? document, OfficeXmlNode runFonts) =>
            EnumerateNativeRunFontFamilies(document, runFonts).FirstOrDefault();

        private static IEnumerable<string> EnumerateNativeRunFontFamilies(WordDocument? document, OfficeXmlNode runFonts) =>
            GetNativeRunFontFamilies(document, runFonts).Enumerate();

        private static string? ResolveNativeThemeFontFamily(WordDocument? document, params string?[] themeValues) {
            OfficeXmlNode fontScheme = document.ThemeNode().Child(WordXml.A, "themeElements").Child(WordXml.A, "fontScheme");
            if (fontScheme.IsNone) {
                return null;
            }

            foreach (string? themeValue in themeValues) {
                if (string.IsNullOrWhiteSpace(themeValue)) {
                    continue;
                }

                string normalized = NormalizeNativeFontFamily(themeValue!);
                // Latin text can name the theme's complex-script face, as headings in right-to-left documents do.
                if (normalized.EndsWith("bidi", StringComparison.OrdinalIgnoreCase) &&
                    ResolveNativeThemeScriptFontFamily(document, themeValue, "cs") is { Length: > 0 } complexScript) return complexScript;
                if (normalized.StartsWith("major", StringComparison.OrdinalIgnoreCase)) {
                    return fontScheme.Child(WordXml.A, "majorFont").Child(WordXml.A, "latin").Attr("typeface");
                }

                if (normalized.StartsWith("minor", StringComparison.OrdinalIgnoreCase)) {
                    return fontScheme.Child(WordXml.A, "minorFont").Child(WordXml.A, "latin").Attr("typeface");
                }
            }

            return null;
        }

        private static string? FirstNonWhiteSpace(params string?[] values) {
            foreach (string? value in values) {
                if (!string.IsNullOrWhiteSpace(value)) {
                    return value;
                }
            }

            return null;
        }

        private static string NormalizeNativeFontFamily(string familyName) {
            return PdfCore.PdfCreateOptions.NormalizeOfficeFontFamilyKey(familyName);
        }
    }
}
