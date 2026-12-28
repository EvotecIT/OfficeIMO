using System.Collections.ObjectModel;

namespace OfficeIMO.Pdf;

public sealed partial class PdfCreateOptions {
    internal const int MaximumNamedFontFamilies = 64;

    internal bool HasNamedFontFamilies => _namedFontFamilies is { Count: > 0 };

    /// <summary>
    /// Embedded named font families available to run-level text without consuming a standard-font slot.
    /// </summary>
    public IReadOnlyDictionary<string, PdfEmbeddedFontFamily> NamedFontFamilies {
        get {
            if (_namedFontFamilies == null || _namedFontFamilies.Count == 0) {
                return new ReadOnlyDictionary<string, PdfEmbeddedFontFamily>(
                    new Dictionary<string, PdfEmbeddedFontFamily>(StringComparer.OrdinalIgnoreCase));
            }

            var copy = new Dictionary<string, PdfEmbeddedFontFamily>(StringComparer.OrdinalIgnoreCase);
            foreach (PdfEmbeddedFontFamily family in _namedFontFamilies.Values.OrderBy(value => value.FamilyName, StringComparer.OrdinalIgnoreCase)) {
                copy[family.FamilyName] = family.Clone();
            }

            return new ReadOnlyDictionary<string, PdfEmbeddedFontFamily>(copy);
        }
    }

    /// <summary>
    /// Registers a reusable embedded family under its authored family name. Named families do not
    /// consume Helvetica, Times, or Courier compatibility slots and may be used together on one page.
    /// </summary>
    public PdfCreateOptions RegisterNamedFontFamily(PdfEmbeddedFontFamily fontFamily) {
        Guard.NotNull(fontFamily, nameof(fontFamily));
        ReleaseRenderingProfileFontOwnership(fontFamily.FamilyName);
        if (!TryRegisterNamedFontFamily(fontFamily)) {
            throw new InvalidOperationException(
                $"No more than {MaximumNamedFontFamilies} named font families can be registered.");
        }
        return this;
    }

    /// <summary>
    /// Registers or replaces a named family without throwing when the distinct-family budget is exhausted.
    /// </summary>
    /// <returns>True when the family was registered or replaced; otherwise false.</returns>
    internal bool TryRegisterNamedFontFamily(PdfEmbeddedFontFamily fontFamily) {
        Guard.NotNull(fontFamily, nameof(fontFamily));
        string key = NormalizeNamedFontFamilyKey(fontFamily.FamilyName);
        if (!PdfBlankSpaceFont.IsBlankFont(fontFamily) && CountNamedFontFamilies() >= MaximumNamedFontFamilies
            && _namedFontFamilies?.ContainsKey(key) != true) {
            return false;
        }
        (_namedFontFamilies ??= new PdfFontMembershipMap<string, PdfEmbeddedFontFamily>(StringComparer.Ordinal))[key] = fontFamily.Clone();
        _automaticFallbackOwnedNamedFamilyKeys?.Remove(key);
        RemoveNamedFontProgramCache(key);
        return true;
    }

    /// <summary>Adds the named families that <paramref name="target"/> does not have yet.</summary>
    internal void AddMissingNamedFontFamiliesTo(PdfCreateOptions target) {
        if (_namedFontFamilies == null) return;
        foreach (PdfEmbeddedFontFamily family in _namedFontFamilies.Values)
            if (!target.HasNamedFontFamily(family.FamilyName)) target.TryRegisterNamedFontFamily(family);
    }

    // Only a full registry needs the exact number, without the fonts for blank spaces.
    private int CountNamedFontFamilies() => _namedFontFamilies == null ? 0
        : _namedFontFamilies.Count < MaximumNamedFontFamilies ? _namedFontFamilies.Count
        : _namedFontFamilies.Values.Count(family => !PdfBlankSpaceFont.IsBlankFont(family));

    /// <summary>
    /// Loads and registers the first installed family in an Office/CSS family list.
    /// </summary>
    /// <param name="familyNames">Comma- or semicolon-separated installed family candidates.</param>
    /// <param name="registeredFamilyName">The registered installed family name when successful.</param>
    /// <returns>True when an installed embeddable family was found and registered.</returns>
    public bool TryRegisterNamedOfficeFontFamily(string? familyNames, out string? registeredFamilyName) {
        registeredFamilyName = null;
        if (string.IsNullOrWhiteSpace(familyNames) ||
            !TryLoadOfficeFontFamily(familyNames!, out PdfEmbeddedFontFamily? family) ||
            family == null) {
            return false;
        }

        string key = NormalizeNamedFontFamilyKey(family.FamilyName);
        if (_namedFontFamilies != null &&
            _namedFontFamilies.TryGetValue(key, out PdfEmbeddedFontFamily? registered)) {
            registeredFamilyName = registered.FamilyName;
            ReportInstalledOfficeFontSubstitution(familyNames!, registered, namedFamily: true);
            return true;
        }
        if (!TryRegisterNamedFontFamily(family)) return false;
        registeredFamilyName = family.FamilyName;
        ReportInstalledOfficeFontSubstitution(familyNames!, family, namedFamily: true);
        return true;
    }

    /// <summary>Reports whether an embedded named family is registered.</summary>
    public bool HasNamedFontFamily(string? familyName) =>
        TryGetNamedFontFamily(familyName, out _);

    internal bool TryResolveNamedOfficeFontFamily(string? familyNames, out string? registeredFamilyName) {
        registeredFamilyName = null;
        if (!TryGetNamedFontFamily(familyNames, out PdfEmbeddedFontFamily? family) || family == null) {
            return false;
        }

        registeredFamilyName = family.FamilyName;
        return true;
    }

    /// <summary>Removes every embedded named family and its parsed program cache.</summary>
    public PdfCreateOptions ClearNamedFontFamilies() {
        _namedFontFamilies?.Clear();
        _namedFallbackPlanBindings?.Clear();
        _namedFontPrograms?.Clear();
        _namedOpenTypeCffFontPrograms?.Clear();
        _namedFontProgramFailures?.Clear();
        _automaticFallbackOwnedNamedFamilyKeys?.Clear();
        if (_embeddedFontFallbacks?.UsesNamedFontFamilies == true) {
            _presetRunFonts = null;
            _embeddedFontFallbacks = null;
        }
        _renderingProfileFamilyFallbacks?.Clear();
        _renderingProfileDeclaredFallbackCandidates = null;
        _renderingProfileOwnedNamedFamilyNames?.Clear();
        _drawingProfileFonts = null;
        return this;
    }

    internal bool TryResolveNamedFontFace(string? familyName, bool bold, bool italic, out PdfNamedFontFace face,
        bool allowSubstitution = true) {
        if (!TryGetNamedFontFamily(familyName, out PdfEmbeddedFontFamily? family, out string? key, allowSubstitution)) {
            face = default;
            return false;
        }

        face = new PdfNamedFontFace(key!, family!.FamilyName, bold, italic);
        return true;
    }

    internal bool NeedsSyntheticOblique(PdfStandardFont font, PdfNamedFontFace? namedFont = null) {
        if (namedFont.HasValue) {
            PdfNamedFontFace face = namedFont.Value;
            if (_namedFontFamilies == null ||
                !_namedFontFamilies.TryGetValue(face.FamilyKey, out PdfEmbeddedFontFamily? family) ||
                !face.Italic) {
                return false;
            }

            return face.Bold
                ? family.BoldItalicSnapshot == null && (family.BoldSnapshot != null || family.ItalicSnapshot == null)
                : family.ItalicSnapshot == null;
        }

        ResolvePendingDefaultFontFamilies(font);
        return _embeddedFonts != null &&
               _embeddedFonts.TryGetValue(font, out PdfEmbeddedFont? embeddedFont) &&
               embeddedFont.SyntheticOblique;
    }

    internal bool TryGetNamedFontProgram(PdfNamedFontFace face, out PdfTrueTypeFontProgram? fontProgram) {
        if (_namedFontPrograms != null && _namedFontPrograms.TryGetValue(face, out PdfTrueTypeFontProgram? cached)) {
            fontProgram = cached.WithTextPlacement(TextPlacement);
            return true;
        }

        if (_namedFontProgramFailures?.Contains(face) == true ||
            !TryGetNamedFontData(face, out byte[]? data, out string? fontName) ||
            data == null ||
            IsOpenTypeCffFontData(data)) {
            fontProgram = null;
            return false;
        }

        try {
            fontProgram = PdfFontProgramCache.GetTrueType(data, fontName).WithTextPlacement(TextPlacement);
        } catch (Exception exception) when (PdfFontDiagnostics.IsFontProgramException(exception)) {
            AddNamedFontFailure(face, data, fontName, exception);
            (_namedFontProgramFailures ??= new HashSet<PdfNamedFontFace>()).Add(face);
            fontProgram = null;
            return false;
        }

        (_namedFontPrograms ??= new Dictionary<PdfNamedFontFace, PdfTrueTypeFontProgram>())[face] = fontProgram;
        return true;
    }

    internal bool TryGetNamedFontProgramForGeneration(PdfNamedFontFace face, out PdfTrueTypeFontProgram? fontProgram) {
        if (!TryGetNamedFontData(face, out byte[]? data, out string? fontName) ||
            data == null ||
            IsOpenTypeCffFontData(data)) {
            fontProgram = null;
            return false;
        }

        if (_namedFontPrograms != null && _namedFontPrograms.TryGetValue(face, out PdfTrueTypeFontProgram? cached)) {
            fontProgram = cached.WithTextPlacement(TextPlacement);
            return true;
        }

        try {
            fontProgram = PdfFontProgramCache.GetTrueType(data, fontName).WithTextPlacement(TextPlacement);
        } catch (Exception exception) when (PdfFontDiagnostics.IsFontProgramException(exception)) {
            AddNamedFontFailure(face, data, fontName, exception);
            throw;
        }

        (_namedFontPrograms ??= new Dictionary<PdfNamedFontFace, PdfTrueTypeFontProgram>())[face] = fontProgram;
        _namedFontProgramFailures?.Remove(face);
        return true;
    }

    internal bool TryGetNamedOpenTypeCffFontProgram(PdfNamedFontFace face, out PdfOpenTypeCffFontProgram? fontProgram) {
        if (_namedOpenTypeCffFontPrograms != null &&
            _namedOpenTypeCffFontPrograms.TryGetValue(face, out PdfOpenTypeCffFontProgram? cached)) {
            fontProgram = cached.WithTextPlacement(TextPlacement);
            return true;
        }

        // A face already parsed as TrueType holds no CFF outlines.
        if (_namedFontPrograms?.ContainsKey(face) == true ||
            _namedFontProgramFailures?.Contains(face) == true ||
            !TryGetNamedFontData(face, out byte[]? data, out string? fontName) ||
            data == null ||
            !IsOpenTypeCffFontData(data)) {
            fontProgram = null;
            return false;
        }

        try {
            fontProgram = PdfFontProgramCache.GetOpenTypeCff(data, fontName).WithTextPlacement(TextPlacement);
        } catch (Exception exception) when (PdfFontDiagnostics.IsFontProgramException(exception)) {
            AddNamedFontFailure(face, data, fontName, exception);
            (_namedFontProgramFailures ??= new HashSet<PdfNamedFontFace>()).Add(face);
            fontProgram = null;
            return false;
        }

        (_namedOpenTypeCffFontPrograms ??= new Dictionary<PdfNamedFontFace, PdfOpenTypeCffFontProgram>())[face] = fontProgram;
        return true;
    }

    internal bool TryGetNamedOpenTypeCffFontProgramForGeneration(PdfNamedFontFace face, out PdfOpenTypeCffFontProgram? fontProgram) {
        if (!TryGetNamedFontData(face, out byte[]? data, out string? fontName) ||
            data == null ||
            !IsOpenTypeCffFontData(data)) {
            fontProgram = null;
            return false;
        }

        if (_namedOpenTypeCffFontPrograms != null &&
            _namedOpenTypeCffFontPrograms.TryGetValue(face, out PdfOpenTypeCffFontProgram? cached)) {
            fontProgram = cached.WithTextPlacement(TextPlacement);
            return true;
        }

        try {
            fontProgram = PdfFontProgramCache.GetOpenTypeCff(data, fontName).WithTextPlacement(TextPlacement);
        } catch (Exception exception) when (PdfFontDiagnostics.IsFontProgramException(exception)) {
            AddNamedFontFailure(face, data, fontName, exception);
            throw;
        }

        (_namedOpenTypeCffFontPrograms ??= new Dictionary<PdfNamedFontFace, PdfOpenTypeCffFontProgram>())[face] = fontProgram;
        _namedFontProgramFailures?.Remove(face);
        return true;
    }

    internal void ResetNamedFontProgramUsage() {
        if (_namedFontPrograms != null) {
            foreach (PdfTrueTypeFontProgram program in _namedFontPrograms.Values) {
                program.ResetGlyphUsage();
            }
        }

        if (_namedOpenTypeCffFontPrograms != null) {
            foreach (PdfOpenTypeCffFontProgram program in _namedOpenTypeCffFontPrograms.Values) {
                program.ResetGlyphUsage();
            }
        }
    }

    private bool TryGetNamedFontFamily(string? familyName, out PdfEmbeddedFontFamily? family,
        bool allowSubstitution = true) => TryGetNamedFontFamily(familyName, out family, out _, allowSubstitution);

    private bool TryGetNamedFontFamily(string? familyName, out PdfEmbeddedFontFamily? family,
        out string? familyKey, bool allowSubstitution) {
        family = null;
        familyKey = null;
        if (string.IsNullOrEmpty(familyName) || _namedFontFamilies == null) {
            return false;
        }

        // Most documents configure no substitutions, so the name needs no quoting to look one up.
        allowSubstitution &= _fontFamilySubstitutions is { Count: > 0 };
        if (allowSubstitution) {
            if (!FindNamedFontFamily(familyName!, allowSubstitution: true, out family)) return false;
            familyKey = NormalizeNamedFontFamilyKey(family!.FamilyName);
            return true;
        }

        // Without substitutions the answer depends only on the registered families. Measuring and writing text ask
        // for the same few names again for every word, so those answers are kept until a registration changes.
        long stamp = _namedFontFamilies.Stamp;
        NamedFontFamilyLookups? lookups = _namedFontFamilyLookups;
        NamedFontFamilyLookup[] entries = lookups != null && lookups.Stamp == stamp ? lookups.Entries : Array.Empty<NamedFontFamilyLookup>();
        foreach (NamedFontFamilyLookup entry in entries) {
            if (!string.Equals(entry.Name, familyName, StringComparison.Ordinal)) continue;
            familyKey = entry.Key;
            return familyKey != null && _namedFontFamilies.TryGetValue(familyKey, out family);
        }
        if (FindNamedFontFamily(familyName!, allowSubstitution: false, out family)) familyKey = NormalizeNamedFontFamilyKey(family!.FamilyName);
        if (entries.Length < MaximumNamedFontFamilyLookups && familyName!.Length <= 256) {
            var grown = new NamedFontFamilyLookup[entries.Length + 1];
            Array.Copy(entries, grown, entries.Length);
            grown[entries.Length] = new NamedFontFamilyLookup(familyName, familyKey);
            _namedFontFamilyLookups = new NamedFontFamilyLookups(stamp, grown);
        }
        return family != null && familyKey != null;
    }

    // Replaced as a whole and never changed, so copies of these options can share it.
    // It holds keys only, because a family that is no longer registered must not stay in memory.
    private NamedFontFamilyLookups? _namedFontFamilyLookups;
    private const int MaximumNamedFontFamilyLookups = 16;

    private readonly record struct NamedFontFamilyLookup(string Name, string? Key);

    private sealed record NamedFontFamilyLookups(long Stamp, NamedFontFamilyLookup[] Entries);

    private bool FindNamedFontFamily(string familyName, bool allowSubstitution, out PdfEmbeddedFontFamily? family) {
        family = null;
        if (string.IsNullOrWhiteSpace(familyName)) return false;
        foreach (string candidate in EnumerateOfficeFontFamilyCandidates(familyName)) {
            if (_renderingProfileOwnedNamedFamilyNames?.Contains(candidate) == true
                && TryGetNamedFontFamilyDirect(candidate, out family)) {
                return true;
            }
            if (allowSubstitution && TryGetFontFamilySubstitution(
                    QuoteFontFamilyName(candidate), out PdfFontFamilySubstitution? substitution) &&
                substitution != null &&
                TryGetNamedFontFamilyDirect(substitution.TargetFontFamily, out family)) {
                return true;
            }
            if (TryGetNamedFontFamilyDirect(candidate, out family)) {
                return true;
            }
        }

        return false;
    }

    private bool TryGetNamedFontFamilyDirect(string familyName, out PdfEmbeddedFontFamily? family) {
        family = null;
        return _namedFontFamilies != null &&
               _namedFontFamilies.TryGetValue(NormalizeNamedFontFamilyKey(familyName), out family);
    }

    internal bool TryGetNamedFontData(PdfNamedFontFace face, out byte[]? data, out string? fontName) {
        data = null;
        fontName = null;
        if (_namedFontFamilies == null || !_namedFontFamilies.TryGetValue(face.FamilyKey, out PdfEmbeddedFontFamily? family)) {
            return false;
        }

        string faceName;
        if (face.Bold && face.Italic) {
            data = family.BoldItalicSnapshot ?? family.BoldSnapshot ?? family.ItalicSnapshot ?? family.RegularSnapshot;
            faceName = "BoldItalic";
        } else if (face.Bold) {
            data = family.BoldSnapshot ?? family.RegularSnapshot;
            faceName = "Bold";
        } else if (face.Italic) {
            data = family.ItalicSnapshot ?? family.RegularSnapshot;
            faceName = "Italic";
        } else {
            data = family.RegularSnapshot;
            faceName = "Regular";
        }

        fontName = family.UsesProgramFontNames ? null : BuildFontFamilyFaceName(family.FamilyName, faceName);
        return true;
    }

    private void AddNamedFontFailure(PdfNamedFontFace face, byte[] data, string? fontName, Exception exception) {
        AddFontDiagnostics(
            PdfStandardFont.Helvetica,
            PdfFontDiagnostics.AnalyzeEmbeddedFontFailure(data, "named-font:" + face.FaceKey, fontName, exception));
    }

    private void RemoveNamedFontProgramCache(string familyKey) {
        if (_namedFontPrograms != null) {
            foreach (PdfNamedFontFace face in _namedFontPrograms.Keys.Where(face => face.FamilyKey == familyKey).ToArray()) {
                _namedFontPrograms.Remove(face);
            }
        }

        if (_namedOpenTypeCffFontPrograms != null) {
            foreach (PdfNamedFontFace face in _namedOpenTypeCffFontPrograms.Keys.Where(face => face.FamilyKey == familyKey).ToArray()) {
                _namedOpenTypeCffFontPrograms.Remove(face);
            }
        }

        _namedFontProgramFailures?.RemoveWhere(face => face.FamilyKey == familyKey);
    }

    private static string NormalizeNamedFontFamilyKey(string familyName) {
        if (NormalizedFontFamilyKeys.TryGetValue(familyName, out string? key)) return key;
        key = familyName.Trim().ToUpperInvariant();
        if (familyName.Length <= 256 && NormalizedFontFamilyKeys.Count < MaximumParsedFontFamilyLists) NormalizedFontFamilyKeys.TryAdd(familyName, key);
        return key;
    }

    /// <summary>Quotes one parsed family name; text runs ask for the same few names repeatedly.</summary>
    private static string QuoteFontFamilyName(string familyName) {
        if (QuotedFontFamilyNames.TryGetValue(familyName, out string? quoted)) return quoted;
        quoted = OfficeIMO.Drawing.OfficeFontFamilyParser.Quote(familyName);
        if (familyName.Length <= 256 && QuotedFontFamilyNames.Count < MaximumParsedFontFamilyLists) QuotedFontFamilyNames.TryAdd(familyName, quoted);
        return quoted;
    }

    // Family keys depend only on the name, so these bounded tables are shared by all documents.
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> NormalizedFontFamilyKeys =
        new(StringComparer.Ordinal);
    private static readonly System.Collections.Concurrent.ConcurrentDictionary<string, string> QuotedFontFamilyNames =
        new(StringComparer.Ordinal);
}
