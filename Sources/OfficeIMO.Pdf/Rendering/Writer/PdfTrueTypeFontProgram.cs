using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfTrueTypeFontProgram {
    private const int MaxUnicodeCMapMappings = 131_072;

    private readonly byte[] _data;
    // Supplies the outlines of a variable font instance, whose data has only metrics and character mappings.
    private OfficeTrueTypeFont? _instanceSource;
    private readonly PdfFontUnitLayoutMetrics _fontUnitLayoutMetrics;
    // Immutable PDF-unit widths are shared by document forks.
    private readonly int[] _advanceWidths1000;
    private readonly Dictionary<int, int> _cmap;
    // The font's cmap plus typographic stand-ins, used only to find a glyph for a character;
    // the embedded program and its ToUnicode keep the font's own mappings.
    private readonly Dictionary<int, int> _glyphLookup;
    private readonly Dictionary<string, TableRecord> _tables;
    private readonly LazySubsetFontFingerprint _subsetFontFingerprint;
    private readonly OfficeOpenTypeTracking? _tracking;
    private readonly SortedSet<int> _usedGlyphIds = new();
    private readonly Dictionary<int, string> _usedGlyphToUnicode = new();
    // Cluster text for used glyphs that carry no text of their own; the last resort for ToUnicode.
    private readonly Dictionary<int, string> _clusterGlyphText = new();
    private readonly PdfCanonicalGlyphText _canonicalGlyphText;
    private readonly PdfGlyphTextPins _textPins;
    private readonly object _usageLock = new();
    // Replaced whenever usage is reset, so remembered shaped runs know to apply their usage again.
    private object _usageGeneration = new();
    // Cached so replaying a cached glyph run does not allocate a callback per text run.
    private Action<int, string>? _recordClusterGlyphTextHoldingLock;
    private readonly PdfShortTextCache<PdfGlyphRun> _shortGlyphRuns;
    private readonly PdfShortTextCache<PdfMeasuredText> _shortMeasurements;
    private readonly ScalarCoverageProofs _scalarCoverageProofs;

    private PdfTrueTypeFontProgram(byte[] data, Dictionary<string, TableRecord> tables, string fontName, int unitsPerEm, int xMin, int yMin, int xMax, int yMax, int ascent, int descent, int capHeight, double italicAngle, int flags, int stemV, int[] advanceWidths1000, Dictionary<int, int> cmap, bool symbolCmap, string? symbolEncoding) {
        _data = data.ToArray();
        _shortMeasurements = new();
        _shortGlyphRuns = new();
        _scalarCoverageProofs = new();
        _shapedRuns = new();
        _plainText = new(() => PdfPlainText.TryCreate(this));
        _nominalPlainText = new(() => PdfPlainText.TryCreateNominal(this));
        _fontUnitLayoutMetrics = new PdfFontUnitLayoutMetrics(_data);
        LineMetrics = OfficeOpenTypeLineMetrics.TryRead(_data);
        DecorationMetrics = OfficeOpenTypeDecorationMetrics.TryRead(_data);
        _tables = new Dictionary<string, TableRecord>(tables, StringComparer.Ordinal);
        _tracking = _tables.TryGetValue("trak", out TableRecord tracking)
            ? OfficeOpenTypeTracking.Parse(_data, tracking.Offset, tracking.Length) : null;
        FontName = fontName;
        UnitsPerEm = unitsPerEm;
        FontBBox = new[] { ScaleMetric(xMin, unitsPerEm), ScaleMetric(yMin, unitsPerEm), ScaleMetric(xMax, unitsPerEm), ScaleMetric(yMax, unitsPerEm) };
        Ascent = ScaleMetric(ascent, unitsPerEm);
        Descent = ScaleMetric(descent, unitsPerEm);
        CapHeight = ScaleMetric(capHeight, unitsPerEm);
        ItalicAngle = italicAngle;
        Flags = flags;
        StemV = stemV;
        _advanceWidths1000 = advanceWidths1000;
        _cmap = cmap;
        UsesSymbolCodes = symbolCmap;
        _glyphLookup = AddTypographicAliases(symbolCmap ? AddSymbolCodes(cmap) : cmap, symbolCmap);
        _canonicalGlyphText = new PdfCanonicalGlyphText(_cmap, this, symbolEncoding);
        _textPins = new PdfGlyphTextPins(_canonicalGlyphText, _advanceWidths1000.Length, allowAliases: true);
        _subsetFontFingerprint = new LazySubsetFontFingerprint(_data);
        SharedIdentity = new object();
        _colorGlyphSource = CreateColorGlyphSource(data, _data, _cmap);
    }

    private PdfTrueTypeFontProgram(PdfTrueTypeFontProgram source) {
        _data = source._data;
        _instanceSource = source._instanceSource;
        _fontUnitLayoutMetrics = source._fontUnitLayoutMetrics;
        LineMetrics = source.LineMetrics;
        DecorationMetrics = source.DecorationMetrics;
        _tables = source._tables;
        FontName = source.FontName;
        UnitsPerEm = source.UnitsPerEm;
        FontBBox = source.FontBBox;
        Ascent = source.Ascent;
        Descent = source.Descent;
        CapHeight = source.CapHeight;
        ItalicAngle = source.ItalicAngle;
        Flags = source.Flags;
        StemV = source.StemV;
        _advanceWidths1000 = source._advanceWidths1000;
        _cmap = source._cmap;
        _glyphLookup = source._glyphLookup;
        UsesSymbolCodes = source.UsesSymbolCodes;
        _canonicalGlyphText = source._canonicalGlyphText;
        _textPins = new PdfGlyphTextPins(_canonicalGlyphText, _advanceWidths1000.Length, allowAliases: true);
        _subsetFontFingerprint = source._subsetFontFingerprint;
        _tracking = source._tracking;
        // Nominal advances and glyph identities depend only on immutable font
        // data. Every hit still replays usage into this document's own subset.
        _shortGlyphRuns = source._shortGlyphRuns;
        _shortMeasurements = source._shortMeasurements;
        _scalarCoverageProofs = source._scalarCoverageProofs;
        _shapedRuns = source._shapedRuns;
        _plainText = source._plainText;
        _nominalPlainText = source._nominalPlainText;
        SharedIdentity = source.SharedIdentity;
        _colorGlyphSource = source._colorGlyphSource;
        SubsettingForbidden = source.SubsettingForbidden;
    }

    internal PdfTrueTypeFontProgram ForkForDocument() => new(this);

    public string FontName { get; }
    internal OfficeOpenTypeLineMetrics? LineMetrics { get; }
    internal OfficeOpenTypeDecorationMetrics? DecorationMetrics { get; }
    public int UnitsPerEm { get; }
    public int[] FontBBox { get; }
    public int Ascent { get; }
    public int Descent { get; }
    public int CapHeight { get; }
    public double ItalicAngle { get; }
    public int Flags { get; }
    public int StemV { get; }

    /// <summary>True when the font's fsType forbids subsetting, so every embedding writes the whole program.</summary>
    internal bool SubsettingForbidden { get; private init; }

    public double MeasureWinAnsiTextWidth(string? text, double fontSize) {
        if (string.IsNullOrEmpty(text)) {
            return 0D;
        }

        double width = 0D;
        for (int index = 0; index < text!.Length; index++) {
            width += GetWinAnsiGlyphWidth1000(text[index]) * fontSize / 1000D;
        }

        if (_tracking != null) width += _tracking.GetAdjustment(fontSize)
            * System.Globalization.StringInfo.ParseCombiningCharacters(text!).Length * fontSize / UnitsPerEm;
        return width;
    }

    public double MeasureTextWidth(string? text, double fontSize, PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, IOfficeTextShapingProvider? shapingProvider = null, string? language = null, OfficeTextFeatureSettings? featureSettings = null, bool useFontUnitAdvances = false) {
        if (string.IsNullOrEmpty(text)) {
            return 0D;
        }

        PdfTextShapingOptions options = PdfTextShapingOptions.ForRendering(FontName, shapingMode, shapingProvider, language: language, featureSettings: featureSettings)
            .ForText(text!, SharedIdentity, FontDataForInspection);
        shapingMode = options.ShapingMode;
        if (useFontUnitAdvances) return MeasureShapedTextWidth(text!, ShapeText(text!, options), fontSize,
            useFontUnitAdvances: true);
        if (_tracking != null) {
            return MeasureShapedTextWidth(text!, ShapeText(text!, options), fontSize);
        }
        if (PdfPlainText.Accepts(options) && TryMeasurePlainText(text!, options.ShapingMode, out int plainAdvance1000)) return plainAdvance1000 * fontSize / 1000D;
        // Skip the external shaper only where it would not engage (no provider, default features); the
        // width then comes from the scalar path with no glyph-run allocation.
        int advanceWidth1000;
        if (shapingProvider == null && options.FeatureSettings.IsDefault && !options.RetainPresentationForms && !PdfExternalTextShaper.RequiresManagedScriptShaping(text!, options)
            && (shapingMode != PdfTextShapingMode.OpenTypeLigatures || !PdfExternalTextShaper.RequiresCompleteDefaultLatinShaping(text!))) {
            advanceWidth1000 = shapingMode == PdfTextShapingMode.OpenTypeLigatures
                ? MeasureDefaultLatinAdvanceWidth1000(text!, options)
                : PdfUnicodeScalarTextShaper.MeasureAdvanceWidth1000(text!, this, options);
        } else {
            advanceWidth1000 = ShapeText(text!, options).TotalAdvanceWidth1000;
        }
        return advanceWidth1000 * fontSize / 1000D;
    }

    public double GetAscender(double fontSize) =>
        Ascent * fontSize / 1000D;

    public double GetDescender(double fontSize) =>
        Math.Abs(Descent) * fontSize / 1000D;

    public int GlyphCount => _advanceWidths1000.Length;

    internal byte[] FontDataForInspection => _data;

    // Identifies the immutable program shared by every document fork, so per-program
    // caches survive ForkForDocument.
    internal object SharedIdentity { get; }

    public bool TryGetGlyphId(int unicodeScalar, out int glyphId) =>
        _glyphLookup.TryGetValue(unicodeScalar, out glyphId);

    /// <summary>Finds an fi or fl style presentation form. Fixed-pitch faces keep the letters, because the form fills one cell instead of two or three.</summary>
    internal bool TryGetLigatureGlyphId(int ligatureScalar, out int glyphId) {
        if (TryGetGlyphId('f', out int narrow) && TryGetGlyphId('m', out int wide) && GetGlyphWidth1000(narrow) == GetGlyphWidth1000(wide)) {
            glyphId = 0;
            return false;
        }

        return TryGetGlyphId(ligatureScalar, out glyphId);
    }

    // A face chosen for layout must retain every glyph the regular face could paint later.
    internal bool HasCoverageWithin(PdfTrueTypeFontProgram other) {
        foreach (KeyValuePair<int, int> mapping in _cmap) {
            if (mapping.Value > 0
                && (!other._cmap.TryGetValue(mapping.Key, out int glyphId) || glyphId <= 0)) {
                return false;
            }
        }
        return true;
    }

    public int GetGlyphWidth1000(int glyphId) {
        if (glyphId < 0 || glyphId >= _advanceWidths1000.Length) {
            return _advanceWidths1000.Length == 0 ? 500 : _advanceWidths1000[_advanceWidths1000.Length - 1];
        }

        return _advanceWidths1000[glyphId];
    }

    public string EncodeTextAsGlyphHex(string text, PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, IOfficeTextShapingProvider? shapingProvider = null) {
        Guard.NotNull(text, nameof(text));
        return ShapeText(text, PdfTextShapingOptions.ForRendering(FontName, shapingMode, shapingProvider)).ToGlyphHex();
    }

    internal string EncodeTextAsGlyphHex(string text, PdfTextShapingMode shapingMode, IOfficeTextShapingProvider? shapingProvider, Action<string, string, bool, bool>? providerShapedTextRecorder, string? language = null) {
        Guard.NotNull(text, nameof(text));
        return ShapeText(text, PdfTextShapingOptions.ForRendering(FontName, shapingMode, shapingProvider, providerShapedTextRecorder, language)).ToGlyphHex();
    }

    internal PdfGlyphRun ShapeText(string text) {
        Guard.NotNull(text, nameof(text));
        return ShapeText(text, PdfTextShapingOptions.ForRendering(FontName));
    }

    internal PdfGlyphRun ShapeText(string text, PdfTextShapingMode shapingMode) {
        Guard.NotNull(text, nameof(text));
        return ShapeText(text, PdfTextShapingOptions.ForRendering(FontName, shapingMode));
    }

    internal PdfGlyphRun ShapeText(string text, PdfTextShapingOptions options) {
        Guard.NotNull(text, nameof(text));
        options = options.ForText(text, SharedIdentity, FontDataForInspection);
        if (TryShapePlainText(text, options, out PdfGlyphRun plain)) return plain;
        bool cacheable = PdfShortTextCache<PdfGlyphRun>.IsEligible(text, options);
        if (cacheable && _shortGlyphRuns.TryGet(text, options, out PdfGlyphRun cached)) {
            ReplayGlyphRunUsage(cached);
            if (cached.SourceShapingResult != null || cached.IsAutomaticallyShaped) options.ProviderShapedTextRecorder?.Invoke(text, FontName, false, true);
            return cached;
        }
        PdfGlyphRun result = ShapeAndRecordUsage(text, options, allowMemo: !cacheable);
        if (cacheable && !result.HasMissingGlyphs) _shortGlyphRuns.Add(text, options, result, result.Glyphs.Count);
        return result;
    }

    /// <summary>
    /// Returns the cached run for text that already passed <paramref name="document"/>'s encoding check in
    /// <paramref name="slot"/>, recording its usage as <see cref="ShapeText(string, PdfTextShapingOptions)"/> does.
    /// </summary>
    internal bool TryShapeVerifiedText(string text, PdfTextShapingOptions options, PdfCreateOptions document,
        PdfStandardFont slot, out PdfGlyphRun run) {
        options = options.ForText(text, SharedIdentity, FontDataForInspection);
        if (PdfShortTextCache<PdfGlyphRun>.IsEligible(text, options) && _shortGlyphRuns.TryGet(text, options, out run) &&
            document.IsVerifiedGlyphRun(run, slot)) {
            ReplayGlyphRunUsage(run);
            if (run.SourceShapingResult != null || run.IsAutomaticallyShaped) options.ProviderShapedTextRecorder?.Invoke(text, FontName, false, true);
            return true;
        }
        run = null!;
        return false;
    }

    private void ReplayGlyphRunUsage(PdfGlyphRun run) {
        // Recording the same glyphs again changes nothing until the usage is reset, which starts a new generation.
        object generation = Volatile.Read(ref _usageGeneration);
        if (ReferenceEquals(Volatile.Read(ref run.UsageRecordedIn), generation)) return;
        IReadOnlyList<PdfGlyphInfo> glyphs = run.Glyphs;
        // Same records as RecordGlyphUsage per glyph, under one acquisition of the usage lock.
        lock (_usageLock) {
            for (int index = 0; index < glyphs.Count; index++) {
                PdfGlyphInfo glyph = glyphs[index];
                if (glyph.GlyphId < 0) continue;
                RecordNormalizedGlyphUsage(glyph.GlyphId, OfficeArabicTextShaper.ToLogicalText(glyph.UnicodeText));
            }
            PdfGlyphClusters.ReportClusterText(glyphs, _recordClusterGlyphTextHoldingLock ??= RecordClusterGlyphTextHoldingLock);
        }
        Volatile.Write(ref run.UsageRecordedIn, generation);
    }

    private PdfGlyphRun ShapeUncachedText(string text, PdfTextShapingOptions options) {
        if (PdfExternalTextShaper.TryShapeText(text, this, options, out PdfGlyphRun glyphRun)) {
            return glyphRun;
        }

        return PdfUnicodeScalarTextShaper.Instance.ShapeText(text, this, options);
    }

    /// <summary>
    /// Glyphs this program actually painted. Unlike <see cref="GetGlyphToUnicodeMappings()"/>, an unused program
    /// yields nothing, so merging usage between sections never pulls the whole cmap into a subset.
    /// </summary>
    /// <remarks>Cluster text stays out of this list; <see cref="MergeTextPinsFrom"/> carries it at its own precedence.</remarks>
    internal IReadOnlyList<(int GlyphId, string UnicodeText)> GetUsedGlyphToUnicodeMappings() {
        lock (_usageLock) {
            if (_usedGlyphToUnicode.Count == 0) return Array.Empty<(int GlyphId, string UnicodeText)>();
        }
        return GetGlyphToUnicodeMappings(includeClusterText: false);
    }

    public IReadOnlyList<(int GlyphId, string UnicodeText)> GetGlyphToUnicodeMappings() => GetGlyphToUnicodeMappings(includeClusterText: true);

    private IReadOnlyList<(int GlyphId, string UnicodeText)> GetGlyphToUnicodeMappings(bool includeClusterText) {
        lock (_usageLock) {
            if (_usedGlyphToUnicode.Count > 0) {
                // Emitted pins own their glyph's entry, then the cmap's canonical text (a mirrored
                // bracket keeps its own character); glyphs outside the cmap keep usage text, and
                // glyphs that never carried text of their own take their cluster's text.
                var mappings = new List<(int GlyphId, string UnicodeText)>(_usedGlyphToUnicode.Count);
                foreach (int glyphId in _usedGlyphIds) {
                    if (_textPins.TryGetPinned(glyphId, out string text) || _canonicalGlyphText.TryGet(glyphId, out text) || _usedGlyphToUnicode.TryGetValue(glyphId, out text!)
                        || includeClusterText && _clusterGlyphText.TryGetValue(glyphId, out text!))
                        mappings.Add((glyphId, text));
                }
                return mappings;
            }
        }

        var glyphToUnicode = new Dictionary<int, string>();
        var glyphToScalar = new Dictionary<int, int>();
        foreach (var entry in _cmap) {
            if (entry.Value <= 0) {
                continue;
            }

            if (!glyphToScalar.TryGetValue(entry.Value, out int existingScalar) || entry.Key < existingScalar) {
                glyphToScalar[entry.Value] = entry.Key;
                glyphToUnicode[entry.Value] = char.ConvertFromUtf32(entry.Key);
            }
        }

        return glyphToUnicode
            .OrderBy(entry => entry.Key)
            .Select(entry => (entry.Key, entry.Value))
            .ToArray();
    }

    internal IReadOnlyList<int> GetUsedGlyphIds() {
        lock (_usageLock) {
            return _usedGlyphIds.Count == 0
                ? Array.Empty<int>()
                : _usedGlyphIds.ToArray();
        }
    }

    internal void ResetGlyphUsage() {
        lock (_usageLock) {
            _usedGlyphIds.Clear();
            _usedGlyphToUnicode.Clear();
            _clusterGlyphText.Clear();
            _textPins.Clear();
            Volatile.Write(ref _usageGeneration, new object());
        }
    }

    /// <summary>
    /// Records the text of the cluster a glyph was painted in, for a glyph that has no text of its own
    /// (a conjunct part or a reordered mark). It only fills ToUnicode entries nothing else provides.
    /// </summary>
    internal void RecordClusterGlyphText(int glyphId, string clusterText) {
        if (glyphId <= 0 || string.IsNullOrEmpty(clusterText)) return;
        if (TryCaptureClusterGlyphText(glyphId, clusterText)) return;
        lock (_usageLock) {
            RecordClusterGlyphTextHoldingLock(glyphId, clusterText);
        }
    }

    private void RecordClusterGlyphTextHoldingLock(int glyphId, string clusterText) {
        if (glyphId <= 0 || string.IsNullOrEmpty(clusterText)) return;
        clusterText = OfficeArabicTextShaper.ToLogicalText(clusterText);
        if (clusterText.Length == 0) return;
        _usedGlyphIds.Add(glyphId);
        // The shortest cluster is the most specific; ties keep the ordinal first so output is deterministic.
        if (!_clusterGlyphText.TryGetValue(glyphId, out string? existing) || clusterText.Length < existing.Length ||
            clusterText.Length == existing.Length && string.CompareOrdinal(clusterText, existing) < 0)
            _clusterGlyphText[glyphId] = clusterText;
    }

    /// <summary>Glyphs whose only ToUnicode source is cluster text, for usage merges between sections.</summary>
    private KeyValuePair<int, string>[] SnapshotClusterGlyphText() {
        lock (_usageLock) {
            return _clusterGlyphText.Count == 0 ? Array.Empty<KeyValuePair<int, string>>() : _clusterGlyphText.ToArray();
        }
    }

    /// <summary>Used glyph ids that would get no ToUnicode entry, for the PDF/UA and PDF/A pre-save checks.</summary>
    internal IReadOnlyList<int> GetUnmappedUsedGlyphIds() {
        lock (_usageLock) {
            List<int>? unmapped = null;
            foreach (int glyphId in _usedGlyphIds) {
                if (glyphId <= 0 || HasUnicodeTextUnderLock(glyphId)) continue;
                (unmapped ??= new List<int>()).Add(glyphId);
            }
            return unmapped ?? (IReadOnlyList<int>)Array.Empty<int>();
        }
    }

    /// <summary>Whether this program's usage gives the glyph ToUnicode text, so a font object sharing it maps the glyph.</summary>
    internal bool HasUnicodeText(int glyphId) {
        lock (_usageLock) return HasUnicodeTextUnderLock(glyphId);
    }

    private bool HasUnicodeTextUnderLock(int glyphId) =>
        _textPins.TryGetPinned(glyphId, out _) || _canonicalGlyphText.TryGet(glyphId, out _) ||
        _usedGlyphToUnicode.ContainsKey(glyphId) || _clusterGlyphText.ContainsKey(glyphId);

    internal void RecordGlyphUsage(int glyphId, int unicodeScalar) {
        if (glyphId < 0) {
            return;
        }

        if (TryCaptureGlyphUsage(glyphId, unicodeScalar, text: null)) return;

        lock (_usageLock) {
            RecordGlyphUsageHoldingLock(glyphId, unicodeScalar);
        }
    }

    /// <summary>Lets a caller that records a whole run enter the usage lock once instead of once per glyph.</summary>
    internal object GlyphUsageLock => _usageLock;

    /// <summary>Records one glyph occurrence; the caller holds <see cref="GlyphUsageLock"/>.</summary>
    internal void RecordGlyphUsageHoldingLock(int glyphId, int unicodeScalar) {
        if (glyphId < 0) {
            return;
        }

        bool hasMapping = _usedGlyphToUnicode.TryGetValue(glyphId, out string? existing);
        // A stored mapping already owns this glyph in the usage set; reset clears both.
        if (!hasMapping) _usedGlyphIds.Add(glyphId);
        if (glyphId <= 0) {
            return;
        }

        // This is called per glyph occurrence (measurement and drawing). The glyph -> unicode map only
        // needs the string once per unique glyph, so when the glyph already maps to this exact scalar
        // the ConvertFromUtf32 allocation is skipped. Any different/longer scalar still materializes and
        // runs the normal replacement check, so the stored map is unchanged.
        if (hasMapping && ScalarEqualsText(existing!, unicodeScalar)) {
            return;
        }

        string unicodeText = OfficeArabicTextShaper.ToLogicalText(char.ConvertFromUtf32(unicodeScalar));
        if (!string.IsNullOrEmpty(unicodeText) &&
            (!hasMapping || ShouldReplaceGlyphUnicodeText(unicodeText, existing!))) {
            _usedGlyphToUnicode[glyphId] = unicodeText;
        }
    }

    /// <summary>Records one ligature or cluster occurrence; the caller holds <see cref="GlyphUsageLock"/>.</summary>
    internal void RecordGlyphUsageHoldingLock(int glyphId, string unicodeText) {
        if (glyphId < 0) {
            return;
        }

        RecordNormalizedGlyphUsage(glyphId, OfficeArabicTextShaper.ToLogicalText(unicodeText));
    }

    private static bool ScalarEqualsText(string text, int unicodeScalar) {
        if (unicodeScalar <= 0xFFFF) {
            return text.Length == 1 && text[0] == (char)unicodeScalar;
        }

        if (text.Length != 2) {
            return false;
        }

        int offset = unicodeScalar - 0x10000;
        return text[0] == (char)(0xD800 + (offset >> 10)) && text[1] == (char)(0xDC00 + (offset & 0x3FF));
    }

    internal void RecordGlyphUsage(int glyphId, string unicodeText) {
        if (glyphId < 0) {
            return;
        }

        unicodeText = OfficeArabicTextShaper.ToLogicalText(unicodeText);
        if (TryCaptureGlyphUsage(glyphId, scalar: 0, unicodeText)) return;

        lock (_usageLock) {
            RecordNormalizedGlyphUsage(glyphId, unicodeText);
        }
    }

    // The caller owns _usageLock. This also serves token batches without entering it per glyph.
    private void RecordNormalizedGlyphUsage(int glyphId, string unicodeText) {
        bool hasMapping = _usedGlyphToUnicode.TryGetValue(glyphId, out string? existingText);
        if (!hasMapping) _usedGlyphIds.Add(glyphId);
        if (glyphId > 0 &&
            !string.IsNullOrEmpty(unicodeText) &&
            (!hasMapping || ShouldReplaceGlyphUnicodeText(unicodeText, existingText!))) {
            _usedGlyphToUnicode[glyphId] = unicodeText;
        }
    }

    private static bool ShouldReplaceGlyphUnicodeText(string candidate, string existing) {
        if (candidate.Length != existing.Length) {
            return candidate.Length > existing.Length;
        }

        return string.CompareOrdinal(candidate, existing) < 0;
    }

    public static PdfTrueTypeFontProgram Parse(byte[] data, string? fontNameOverride = null) {
        Guard.NotNull(data, nameof(data));
        if (data.Length < 12) {
            throw new NotSupportedException("TrueType font data is too small to embed.");
        }

        uint scalerType = ReadUInt32(data, 0);
        if (scalerType == 0x4F54544F) {
            throw new NotSupportedException("This font program parser handles TrueType fonts with glyf outlines. Use the OpenType/CFF parser path for fonts with an OTTO scaler.");
        }

        if (scalerType != 0x00010000 && scalerType != 0x74727565) {
            throw new NotSupportedException("Only TrueType fonts with glyf outlines can be embedded by OfficeIMO.Pdf at this stage.");
        }

        data = OfficeTrueTypeFont.AddOutlinesToBitmapOnlyFont(data);
        var tables = ReadTableDirectory(data);
        OfficeTrueTypeFont? instanceSource = null;
        if (tables.ContainsKey(OfficeTrueTypeFont.InstanceIdentityTable)) {
            if (!OfficeTrueTypeFont.TryGetStaticFontSource(data, out instanceSource))
                throw new NotSupportedException("This copy of a variable font instance does not contain its glyph outlines.");
        }
        var head = GetTable(tables, "head");
        var hhea = GetTable(tables, "hhea");
        var hmtx = GetTable(tables, "hmtx");
        var maxp = GetTable(tables, "maxp");
        var cmap = GetTable(tables, "cmap");
        var name = GetTable(tables, "name");
        TableRecord? os2 = tables.TryGetValue("OS/2", out TableRecord os2Record) ? os2Record : null;
        TableRecord? post = tables.TryGetValue("post", out TableRecord postRecord) ? postRecord : null;

        int unitsPerEm = ReadUInt16(data, head.Offset + 18);
        if (unitsPerEm <= 0) {
            throw new NotSupportedException("TrueType font has an invalid unitsPerEm value.");
        }

        int xMin = ReadInt16(data, head.Offset + 36);
        int yMin = ReadInt16(data, head.Offset + 38);
        int xMax = ReadInt16(data, head.Offset + 40);
        int yMax = ReadInt16(data, head.Offset + 42);
        int macStyle = ReadUInt16(data, head.Offset + 44);
        int ascent = ReadInt16(data, hhea.Offset + 4);
        int descent = ReadInt16(data, hhea.Offset + 6);
        int numberOfHMetrics = ReadUInt16(data, hhea.Offset + 34);
        int glyphCount = ReadUInt16(data, maxp.Offset + 4);
        if (numberOfHMetrics <= 0 || glyphCount <= 0) {
            throw new NotSupportedException("TrueType font horizontal metrics are invalid.");
        }

        int capHeight = ascent;
        int weightClass = 400;
        OfficeFontEmbeddingPermissions permissions = os2.HasValue
            ? OfficeFontEmbeddingPermissions.FromOs2Table(data, os2.Value.Offset, os2.Value.Length)
            : OfficeFontEmbeddingPermissions.Undeclared;
        if (permissions.OutlineEmbeddingRefusal is string refusal) {
            throw new NotSupportedException("TrueType font cannot be embedded: " + refusal + ".");
        }

        if (os2.HasValue) {
            weightClass = ReadUInt16(data, os2.Value.Offset + 4);
            if (os2.Value.Length >= 90 && ReadUInt16(data, os2.Value.Offset) >= 2) {
                capHeight = ReadInt16(data, os2.Value.Offset + 88);
            }
        }

        double italicAngle = 0D;
        bool fixedPitch = false;
        if (post.HasValue && post.Value.Length >= 16) {
            italicAngle = ReadFixed16Dot16(data, post.Value.Offset + 4);
            fixedPitch = ReadUInt32(data, post.Value.Offset + 12) != 0;
        }

        int[] widths = ReadAdvanceWidths1000(data, hmtx, numberOfHMetrics, glyphCount, unitsPerEm);
        Dictionary<int, int> charMap = ReadUnicodeCMap(data, cmap, out bool symbolCmap);
        string fontName = SanitizePdfName(string.IsNullOrWhiteSpace(fontNameOverride) ? ReadPostScriptName(data, name) : fontNameOverride!);
        string? symbolEncoding = symbolCmap
            ? PdfSymbolicFontEncoding.ForFontName(ReadPostScriptName(data, name)) ?? PdfSymbolicFontEncoding.ForFontName(fontName) : null;
        int flags = 32;
        if (fixedPitch) flags |= 1;
        if ((macStyle & 0x02) != 0 || Math.Abs(italicAngle) > 0.01D) flags |= 64;
        int stemV = Math.Max(50, Math.Min(220, 80 + ((weightClass - 400) / 10)));

        return new PdfTrueTypeFontProgram(data, tables, fontName, unitsPerEm, xMin, yMin, xMax, yMax, ascent, descent, capHeight, italicAngle, flags, stemV, widths, charMap, symbolCmap, symbolEncoding) {
            SubsettingForbidden = permissions.NoSubsetting,
            _instanceSource = instanceSource
        };
    }

    public int[] BuildWinAnsiWidths() {
        var widths = new int[224];
        for (int code = 32; code <= 255; code++) {
            widths[code - 32] = GetWinAnsiGlyphWidth1000(PdfWinAnsiEncoding.Decode((byte)code));
        }

        return widths;
    }

    private int GetWinAnsiGlyphWidth1000(char character) {
        if (!_glyphLookup.TryGetValue(character, out int glyphId)) {
            return 500;
        }

        return glyphId >= 0 && glyphId < _advanceWidths1000.Length ? _advanceWidths1000[glyphId] : _advanceWidths1000[_advanceWidths1000.Length - 1];
    }

    private static Dictionary<string, TableRecord> ReadTableDirectory(byte[] data) {
        int numTables = ReadUInt16(data, 4);
        var tables = new Dictionary<string, TableRecord>(StringComparer.Ordinal);
        int recordOffset = 12;
        for (int index = 0; index < numTables; index++) {
            int offset = recordOffset + index * 16;
            EnsureRange(data, offset, 16);
            string tag = Encoding.ASCII.GetString(data, offset, 4);
            uint checksum = ReadUInt32(data, offset + 4);
            uint tableOffset = ReadUInt32(data, offset + 8);
            uint tableLength = ReadUInt32(data, offset + 12);
            if (tableOffset > int.MaxValue || tableLength > int.MaxValue) {
                throw new NotSupportedException("TrueType font table offsets are too large.");
            }

            EnsureRange(data, (int)tableOffset, (int)tableLength);
            tables[tag] = new TableRecord((int)tableOffset, (int)tableLength, checksum);
        }

        return tables;
    }

    private static TableRecord GetTable(Dictionary<string, TableRecord> tables, string tag) {
        if (!tables.TryGetValue(tag, out TableRecord record)) {
            throw new NotSupportedException("TrueType font is missing required '" + tag + "' table.");
        }

        return record;
    }

    private static int[] ReadAdvanceWidths1000(byte[] data, TableRecord hmtx, int numberOfHMetrics, int glyphCount, int unitsPerEm) {
        var widths = new int[glyphCount];
        int lastAdvance = ScaleMetric(500, unitsPerEm);
        for (int glyph = 0; glyph < glyphCount; glyph++) {
            if (glyph < numberOfHMetrics) {
                int metricOffset = hmtx.Offset + glyph * 4;
                EnsureRange(data, metricOffset, 4);
                lastAdvance = ScaleMetric(ReadUInt16(data, metricOffset), unitsPerEm);
            }

            widths[glyph] = lastAdvance;
        }

        return widths;
    }

    private static Dictionary<int, int> ReadUnicodeCMap(byte[] data, TableRecord cmapTable, out bool symbolCmap) {
        int tableStart = cmapTable.Offset;
        int numTables = ReadUInt16(data, tableStart + 2);
        int selectedFormat12Offset = -1;
        int selectedOffset = -1;
        int fallbackOffset = -1;
        bool selectedSymbol = false;
        for (int i = 0; i < numTables; i++) {
            int record = tableStart + 4 + i * 8;
            EnsureRange(data, record, 8);
            int platformId = ReadUInt16(data, record);
            int encodingId = ReadUInt16(data, record + 2);
            int subtableOffset = checked(tableStart + (int)ReadUInt32(data, record + 4));
            EnsureRange(data, subtableOffset, 2);
            int format = ReadUInt16(data, subtableOffset);
            if (format == 12 && ((platformId == 3 && encodingId == 10) || platformId == 0)) {
                selectedFormat12Offset = subtableOffset;
                continue;
            }

            if (format == 4 && platformId == 3 && (encodingId == 1 || encodingId == 0) && selectedOffset < 0) {
                selectedOffset = subtableOffset;
                selectedSymbol = encodingId == 0;
                continue;
            }

            if (format == 4 && fallbackOffset < 0) {
                fallbackOffset = subtableOffset;
            } else if (format == 0 && fallbackOffset < 0) {
                fallbackOffset = subtableOffset;
            }
        }

        int offset = selectedFormat12Offset >= 0 ? selectedFormat12Offset : selectedOffset >= 0 ? selectedOffset : fallbackOffset;
        if (offset < 0) {
            throw new NotSupportedException("TrueType font does not contain a supported Unicode cmap subtable.");
        }
        symbolCmap = selectedSymbol && offset == selectedOffset;

        int selectedFormat = ReadUInt16(data, offset);
        return selectedFormat == 12 ? ReadFormat12CMap(data, offset) : selectedFormat == 4 ? ReadFormat4CMap(data, offset) : ReadFormat0CMap(data, offset);
    }

    private static Dictionary<int, int> ReadFormat0CMap(byte[] data, int offset) {
        EnsureRange(data, offset, 262);
        var map = new Dictionary<int, int>();
        for (int code = 0; code < 256; code++) {
            map[code] = data[offset + 6 + code];
        }

        return map;
    }

    private static Dictionary<int, int> ReadFormat4CMap(byte[] data, int offset) {
        int length = ReadUInt16(data, offset + 2);
        EnsureRange(data, offset, length);
        int segCount = ReadUInt16(data, offset + 6) / 2;
        int endCodeOffset = offset + 14;
        int startCodeOffset = endCodeOffset + segCount * 2 + 2;
        int idDeltaOffset = startCodeOffset + segCount * 2;
        int idRangeOffsetOffset = idDeltaOffset + segCount * 2;
        var map = new Dictionary<int, int>();

        for (int segment = 0; segment < segCount; segment++) {
            int endCode = ReadUInt16(data, endCodeOffset + segment * 2);
            int startCode = ReadUInt16(data, startCodeOffset + segment * 2);
            int idDelta = ReadInt16(data, idDeltaOffset + segment * 2);
            int idRangeOffsetAddress = idRangeOffsetOffset + segment * 2;
            int idRangeOffset = ReadUInt16(data, idRangeOffsetAddress);
            if (startCode == 0xFFFF && endCode == 0xFFFF) {
                continue;
            }

            for (int code = startCode; code <= endCode && code <= 0xFFFF; code++) {
                int glyphId;
                if (idRangeOffset == 0) {
                    glyphId = (code + idDelta) & 0xFFFF;
                } else {
                    int glyphAddress = idRangeOffsetAddress + idRangeOffset + (code - startCode) * 2;
                    if (glyphAddress + 2 > offset + length) {
                        continue;
                    }

                    glyphId = ReadUInt16(data, glyphAddress);
                    if (glyphId != 0) {
                        glyphId = (glyphId + idDelta) & 0xFFFF;
                    }
                }

                if (glyphId != 0) {
                    map[code] = glyphId;
                }
            }
        }

        return map;
    }

    private static Dictionary<int, int> ReadFormat12CMap(byte[] data, int offset) {
        EnsureRange(data, offset, 16);
        uint length = ReadUInt32(data, offset + 4);
        if (length > int.MaxValue) {
            throw new NotSupportedException("TrueType format 12 cmap table is too large.");
        }

        EnsureRange(data, offset, (int)length);
        uint groupCount = ReadUInt32(data, offset + 12);
        if (groupCount > (uint)((length - 16) / 12)) {
            throw new NotSupportedException("TrueType format 12 cmap group count is invalid.");
        }

        var map = new Dictionary<int, int>();
        int groupOffset = offset + 16;
        for (uint group = 0; group < groupCount; group++) {
            uint startCharCode = ReadUInt32(data, groupOffset);
            uint endCharCode = ReadUInt32(data, groupOffset + 4);
            uint startGlyphId = ReadUInt32(data, groupOffset + 8);
            groupOffset += 12;
            if (startCharCode > 0x10FFFF || endCharCode > 0x10FFFF || endCharCode < startCharCode) {
                continue;
            }

            uint mappingCount = endCharCode - startCharCode + 1U;
            if (mappingCount > MaxUnicodeCMapMappings || map.Count > MaxUnicodeCMapMappings - (int)mappingCount) {
                throw new NotSupportedException("TrueType Unicode cmap mapping count exceeds supported limits.");
            }

            for (uint code = startCharCode; code <= endCharCode; code++) {
                uint glyph = startGlyphId + (code - startCharCode);
                if (glyph <= int.MaxValue) {
                    map[(int)code] = (int)glyph;
                }
            }
        }

        return map;
    }

    private static string ReadPostScriptName(byte[] data, TableRecord nameTable) {
        int offset = nameTable.Offset;
        int count = ReadUInt16(data, offset + 2);
        int stringOffset = offset + ReadUInt16(data, offset + 4);
        string? fallback = null;
        for (int i = 0; i < count; i++) {
            int record = offset + 6 + i * 12;
            EnsureRange(data, record, 12);
            int platformId = ReadUInt16(data, record);
            int encodingId = ReadUInt16(data, record + 2);
            int nameId = ReadUInt16(data, record + 6);
            int length = ReadUInt16(data, record + 8);
            int valueOffset = stringOffset + ReadUInt16(data, record + 10);
            EnsureRange(data, valueOffset, length);
            if (nameId != 6 && nameId != 4) {
                continue;
            }

            string value;
            if (platformId == 3 || platformId == 0) {
                value = Encoding.BigEndianUnicode.GetString(data, valueOffset, length);
            } else if (platformId == 1 && encodingId == 0) {
                value = Encoding.ASCII.GetString(data, valueOffset, length);
            } else {
                continue;
            }

            if (nameId == 6 && !string.IsNullOrWhiteSpace(value)) {
                return value;
            }

            if (fallback == null && !string.IsNullOrWhiteSpace(value)) {
                fallback = value;
            }
        }

        return fallback ?? "OfficeIMOEmbeddedFont";
    }

    private static string SanitizePdfName(string name) {
        var sb = new StringBuilder(name.Length);
        foreach (char ch in name) {
            if (char.IsLetterOrDigit(ch) || ch == '-' || ch == '_' || ch == '+') {
                sb.Append(ch);
            }
        }

        return sb.Length == 0 ? "OfficeIMOEmbeddedFont" : sb.ToString();
    }

    private static int ScaleMetric(int value, int unitsPerEm) =>
        (int)Math.Round(value * 1000D / unitsPerEm, MidpointRounding.AwayFromZero);

    private static int ReadScalar(string text, ref int index) {
        char ch = text[index++];
        if (char.IsHighSurrogate(ch)) {
            if (index < text.Length && char.IsLowSurrogate(text[index])) {
                return char.ConvertToUtf32(ch, text[index++]);
            }

            throw new ArgumentException("Text contains an unmatched high surrogate at index " + (index - 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + ".", nameof(text));
        }

        if (char.IsLowSurrogate(ch)) {
            throw new ArgumentException("Text contains an unmatched low surrogate at index " + (index - 1).ToString(System.Globalization.CultureInfo.InvariantCulture) + ".", nameof(text));
        }

        return ch;
    }

    internal static ArgumentException CreateUnsupportedGlyphException(string text, int index, int scalar) {
        string codePoint = "U+" + scalar.ToString("X", System.Globalization.CultureInfo.InvariantCulture);
        string display = scalar <= 0x10FFFF ? char.ConvertFromUtf32(scalar) : string.Empty;
        string rendered = display.Length == 0 || char.IsControl(display, 0) ? string.Empty : " '" + display + "'";
        return new ArgumentException("Text contains character " + codePoint + rendered + " at index " + index.ToString(System.Globalization.CultureInfo.InvariantCulture) + " that is not covered by the embedded TrueType font.", nameof(text));
    }

    private static double ReadFixed16Dot16(byte[] data, int offset) {
        int raw = (int)ReadUInt32(data, offset);
        return raw / 65536D;
    }

    private static ushort ReadUInt16(byte[] data, int offset) {
        EnsureRange(data, offset, 2);
        return (ushort)((data[offset] << 8) | data[offset + 1]);
    }

    private static short ReadInt16(byte[] data, int offset) => unchecked((short)ReadUInt16(data, offset));

    private static uint ReadUInt32(byte[] data, int offset) {
        EnsureRange(data, offset, 4);
        return ((uint)data[offset] << 24) |
            ((uint)data[offset + 1] << 16) |
            ((uint)data[offset + 2] << 8) |
            data[offset + 3];
    }

    private static void EnsureRange(byte[] data, int offset, int length) {
        if (offset < 0 || length < 0 || offset > data.Length - length) {
            throw new NotSupportedException("TrueType font table data is truncated or invalid.");
        }
    }

    private readonly struct TableRecord {
        public TableRecord(int offset, int length, uint checksum = 0) {
            Offset = offset;
            Length = length;
            Checksum = checksum;
        }

        public int Offset { get; }
        public int Length { get; }
        public uint Checksum { get; }
    }
}
