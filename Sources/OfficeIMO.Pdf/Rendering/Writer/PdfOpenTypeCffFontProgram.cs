using System.Globalization;
using OfficeIMO.Drawing;

namespace OfficeIMO.Pdf;

internal sealed partial class PdfOpenTypeCffFontProgram {
    private const uint OpenTypeCffScalerType = 0x4F54544F;

    private readonly byte[] _data;
    // Supplies the outlines of a CFF2 instance, whose data has only metrics and character mappings.
    private OfficeOpenTypeCffFont? _instanceSource;
    private readonly PdfFontUnitLayoutMetrics _fontUnitLayoutMetrics;
    // Immutable PDF-unit widths are shared by document forks.
    private readonly int[] _advanceWidths1000;
    private readonly Dictionary<int, int> _cmap;
    private readonly Dictionary<string, TableRecord> _tables;
    private readonly SortedSet<int> _usedGlyphIds = new();
    private readonly Dictionary<int, string> _usedGlyphToUnicode = new();
    // Cluster text for used glyphs that carry no text of their own; the last resort for ToUnicode.
    private readonly Dictionary<int, string> _clusterGlyphText = new();
    private readonly PdfCanonicalGlyphText _canonicalGlyphText;
    private readonly PdfGlyphTextPins _textPins;
    private readonly object _usageLock = new();
    // Cached so replaying a cached glyph run does not allocate a callback per text run.
    private Action<int, string>? _recordClusterGlyphText;
    private readonly PdfShortTextCache<PdfGlyphRun> _shortGlyphRuns;
    private readonly PdfShortTextCache<PdfMeasuredText> _shortMeasurements;

    private PdfOpenTypeCffFontProgram(
        byte[] data,
        string fontName,
        int unitsPerEm,
        int xMin,
        int yMin,
        int xMax,
        int yMax,
        int ascent,
        int descent,
        int capHeight,
        double italicAngle,
        int flags,
        int stemV,
        int[] advanceWidths1000,
        Dictionary<int, int> cmap,
        Dictionary<string, TableRecord> tables,
        int cffTableLength) {
        _data = data.ToArray();
        _shortMeasurements = new();
        _shortGlyphRuns = new();
        _fontUnitLayoutMetrics = new PdfFontUnitLayoutMetrics(_data);
        LineMetrics = OfficeOpenTypeLineMetrics.TryRead(_data);
        DecorationMetrics = OfficeOpenTypeDecorationMetrics.TryRead(_data);
        _tables = new Dictionary<string, TableRecord>(tables, StringComparer.Ordinal);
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
        _canonicalGlyphText = new PdfCanonicalGlyphText(cmap);
        _textPins = new PdfGlyphTextPins(_canonicalGlyphText, _advanceWidths1000.Length, allowAliases: false);
        CffTableLength = cffTableLength;
        SharedIdentity = new object();
    }

    private PdfOpenTypeCffFontProgram(PdfOpenTypeCffFontProgram source) {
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
        _canonicalGlyphText = source._canonicalGlyphText;
        _textPins = new PdfGlyphTextPins(_canonicalGlyphText, _advanceWidths1000.Length, allowAliases: false);
        CffTableLength = source.CffTableLength;
        _shortGlyphRuns = source._shortGlyphRuns;
        _shortMeasurements = source._shortMeasurements;
        SharedIdentity = source.SharedIdentity;
        SubsettingForbidden = source.SubsettingForbidden;
    }

    internal PdfOpenTypeCffFontProgram ForkForDocument() => new(this);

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
    public int GlyphCount => _advanceWidths1000.Length;
    public int CffTableLength { get; }
    public int FontDataLength => _data.Length;
    internal byte[] FontDataForInspection => _data;

    // Identifies the immutable program shared by every document fork, so per-program
    // caches survive ForkForDocument.
    internal object SharedIdentity { get; }

    public static PdfOpenTypeCffFontProgram Parse(byte[] data, string? fontNameOverride = null) {
        Guard.NotNull(data, nameof(data));
        if (data.Length < 12) {
            throw new NotSupportedException("OpenType/CFF font data is too small to embed.");
        }

        uint scalerType = ReadUInt32(data, 0);
        if (scalerType != OpenTypeCffScalerType) {
            throw new NotSupportedException("Only OpenType/CFF fonts with an OTTO scaler can be parsed by this font program.");
        }

        PdfOpenTypeFontInfo info = PdfOpenTypeFontInspector.Inspect(data, fontNameOverride);
        if (!info.IsOpenTypeCff) {
            throw new NotSupportedException("OpenType font does not contain CFF outlines.");
        }

        Dictionary<string, TableRecord> tables = ReadTableDirectory(data);
        OfficeOpenTypeCffFont? instanceSource = null;
        if (tables.ContainsKey(OfficeTrueTypeFont.InstanceIdentityTable) && !OfficeOpenTypeCffFont.TryGetStaticFontSource(data, out instanceSource))
            throw new NotSupportedException("This copy of a CFF2 font instance does not contain its glyph outlines.");
        TableRecord head = GetTable(tables, "head");
        TableRecord hhea = GetTable(tables, "hhea");
        TableRecord hmtx = GetTable(tables, "hmtx");
        TableRecord cff = GetTable(tables, "CFF ");
        TableRecord? os2 = tables.TryGetValue("OS/2", out TableRecord os2Record) ? os2Record : null;
        TableRecord? post = tables.TryGetValue("post", out TableRecord postRecord) ? postRecord : null;

        int unitsPerEm = ReadUInt16(data, head.Offset + 18);
        if (unitsPerEm <= 0) {
            throw new NotSupportedException("OpenType/CFF font has an invalid unitsPerEm value.");
        }

        int xMin = ReadInt16(data, head.Offset + 36);
        int yMin = ReadInt16(data, head.Offset + 38);
        int xMax = ReadInt16(data, head.Offset + 40);
        int yMax = ReadInt16(data, head.Offset + 42);
        int macStyle = ReadUInt16(data, head.Offset + 44);
        int ascent = ReadInt16(data, hhea.Offset + 4);
        int descent = ReadInt16(data, hhea.Offset + 6);
        int numberOfHMetrics = ReadUInt16(data, hhea.Offset + 34);
        if (numberOfHMetrics <= 0 || info.GlyphCount <= 0) {
            throw new NotSupportedException("OpenType/CFF font horizontal metrics are invalid.");
        }

        int capHeight = ascent;
        int weightClass = 400;
        OfficeFontEmbeddingPermissions permissions = os2.HasValue
            ? OfficeFontEmbeddingPermissions.FromOs2Table(data, os2.Value.Offset, os2.Value.Length)
            : OfficeFontEmbeddingPermissions.Undeclared;
        if (permissions.OutlineEmbeddingRefusal is string refusal) {
            throw new NotSupportedException("OpenType/CFF font cannot be embedded: " + refusal + ".");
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

        int[] widths = ReadAdvanceWidths1000(data, hmtx, numberOfHMetrics, info.GlyphCount, unitsPerEm);
        int flags = 32;
        if (fixedPitch) flags |= 1;
        if ((macStyle & 0x02) != 0 || Math.Abs(italicAngle) > 0.01D) flags |= 64;
        int stemV = Math.Max(50, Math.Min(220, 80 + ((weightClass - 400) / 10)));

        return new PdfOpenTypeCffFontProgram(
            data,
            info.FontName,
            unitsPerEm,
            xMin,
            yMin,
            xMax,
            yMax,
            ascent,
            descent,
            capHeight,
            italicAngle,
            flags,
            stemV,
            widths,
            CopyUnicodeCMap(info.UnicodeCMap),
            tables,
            cff.Length) {
            SubsettingForbidden = permissions.NoSubsetting,
            _instanceSource = instanceSource
        };
    }

    public bool TryGetGlyphId(int unicodeScalar, out int glyphId) =>
        _cmap.TryGetValue(unicodeScalar, out glyphId);

    /// <summary>Finds an fi or fl style presentation form. Fixed-pitch faces keep the letters, because the form fills one cell instead of two or three.</summary>
    internal bool TryGetLigatureGlyphId(int ligatureScalar, out int glyphId) {
        if (TryGetGlyphId('f', out int narrow) && TryGetGlyphId('m', out int wide) && GetGlyphWidth1000(narrow) == GetGlyphWidth1000(wide)) {
            glyphId = 0;
            return false;
        }

        return TryGetGlyphId(ligatureScalar, out glyphId);
    }

    public int GetGlyphWidth1000(int glyphId) {
        if (glyphId < 0 || glyphId >= _advanceWidths1000.Length) {
            return _advanceWidths1000.Length == 0 ? 500 : _advanceWidths1000[_advanceWidths1000.Length - 1];
        }

        return _advanceWidths1000[glyphId];
    }

    internal double MeasureFontUnitAdvanceWidth1000(PdfGlyphRun run, double horizontalScaling = 100D) =>
        _fontUnitLayoutMetrics.MeasureAdvanceWidth1000(run, horizontalScaling);

    public double MeasureTextWidth(string? text, double fontSize, PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, IOfficeTextShapingProvider? shapingProvider = null, string? language = null, OfficeTextFeatureSettings? featureSettings = null, bool useFontUnitAdvances = false) {
        if (string.IsNullOrEmpty(text)) {
            return 0D;
        }

        PdfTextShapingOptions options = PdfTextShapingOptions.ForRendering(FontName, shapingMode, shapingProvider, language: language, featureSettings: featureSettings)
            .ForText(text!, SharedIdentity, FontDataForInspection);
        shapingMode = options.ShapingMode;
        if (useFontUnitAdvances) return MeasureFontUnitAdvanceWidth1000(ShapeText(text!, options)) * fontSize / 1000D;
        int advance = shapingProvider == null && options.FeatureSettings.IsDefault && !options.RetainPresentationForms && shapingMode == PdfTextShapingMode.OpenTypeLigatures &&
            !PdfExternalTextShaper.RequiresManagedScriptShaping(text!, options)
            && !PdfExternalTextShaper.RequiresCompleteDefaultLatinShaping(text!)
            ? MeasureDefaultLatinAdvanceWidth1000(text!, options)
            : ShapeText(text!, options).TotalAdvanceWidth1000;
        return advance * fontSize / 1000D;
    }

    public string EncodeTextAsGlyphHex(string text, PdfTextShapingMode shapingMode = PdfTextShapingMode.UnicodeScalar, IOfficeTextShapingProvider? shapingProvider = null) {
        Guard.NotNull(text, nameof(text));
        return ShapeText(text, PdfTextShapingOptions.ForRendering(FontName, shapingMode, shapingProvider)).ToGlyphHex();
    }

    internal string EncodeTextAsGlyphHex(string text, PdfTextShapingMode shapingMode, IOfficeTextShapingProvider? shapingProvider, Action<string, string, bool, bool>? providerShapedTextRecorder, string? language = null) {
        Guard.NotNull(text, nameof(text));
        return ShapeText(text, PdfTextShapingOptions.ForRendering(FontName, shapingMode, shapingProvider, providerShapedTextRecorder, language)).ToGlyphHex();
    }

    internal PdfGlyphRun ShapeText(string text, PdfTextShapingOptions options) {
        Guard.NotNull(text, nameof(text));
        options = options.ForText(text, SharedIdentity, FontDataForInspection);
        bool cacheable = PdfShortTextCache<PdfGlyphRun>.IsEligible(text, options);
        if (cacheable && _shortGlyphRuns.TryGet(text, options, out PdfGlyphRun cached)) {
            IReadOnlyList<PdfGlyphInfo> cachedGlyphs = cached.Glyphs;
            for (int index = 0; index < cachedGlyphs.Count; index++) RecordGlyphUsage(cachedGlyphs[index].GlyphId, cachedGlyphs[index].UnicodeText);
            if (options.RecordGlyphUsage) PdfGlyphClusters.ReportClusterText(cachedGlyphs, _recordClusterGlyphText ??= RecordClusterGlyphText);
            if (cached.SourceShapingResult != null || cached.IsAutomaticallyShaped) options.ProviderShapedTextRecorder?.Invoke(text, FontName, true, true);
            return cached;
        }
        PdfGlyphRun result = ShapeUncachedText(text, options);
        if (cacheable && !result.HasMissingGlyphs) _shortGlyphRuns.Add(text, options, result, result.Glyphs.Count);
        return result;
    }

    private PdfGlyphRun ShapeUncachedText(string text, PdfTextShapingOptions options) {
        if (PdfExternalTextShaper.TryShapeText(text, this, options, out PdfGlyphRun glyphRun)) {
            return glyphRun;
        }

        var glyphs = new List<PdfGlyphInfo>();
        bool mirrored = false;
        int scalarIndex = 0;
        for (int index = 0; index < text.Length;) {
            int scalarStart = index;
            int levelIndex = scalarIndex++;
            if (options.ShapingMode == PdfTextShapingMode.LatinLigatures &&
                OfficeTextLigatures.TryGetLatinPresentationForm(text, scalarStart, out int ligatureScalar, out int ligatureLength) &&
                TryGetLigatureGlyphId(ligatureScalar, out int ligatureGlyphId) &&
                ligatureGlyphId > 0) {
                string unicodeText = text.Substring(scalarStart, ligatureLength);
                if (options.RecordGlyphUsage) {
                    RecordGlyphUsage(ligatureGlyphId, unicodeText);
                }

                glyphs.Add(new PdfGlyphInfo(ligatureGlyphId, unicodeText, scalarStart, GetGlyphWidth1000(ligatureGlyphId)));
                scalarIndex += ligatureLength - 1;
                index += ligatureLength;
                continue;
            }

            int scalar = ReadScalar(text, ref index);
            int painted = PdfUnicodeScalarTextShaper.GetPaintedScalar(scalar, options.ParagraphBidiLevels, levelIndex);
            mirrored |= painted != scalar;
            if ((!TryGetGlyphId(painted, out int glyphId) || glyphId <= 0) &&
                (painted == scalar || !TryGetGlyphId(scalar, out glyphId) || glyphId <= 0)) {
                if (options.ThrowOnMissingGlyph) {
                    throw CreateUnsupportedGlyphException(text, scalarStart, scalar);
                }

                continue;
            }

            if (options.RecordGlyphUsage) {
                RecordGlyphUsage(glyphId, scalar);
            }

            glyphs.Add(new PdfGlyphInfo(glyphId, scalar, scalarStart, GetGlyphWidth1000(glyphId)));
        }

        // Right-to-left text is painted in visual order, as in the TrueType scalar fallback.
        bool reordered = !options.PreservesPaintedGlyphs && (options.ParagraphBidiLevels != null || OfficeUnicodeBidi.ContainsRightToLeft(text)) && glyphs.Count > 1;
        if (reordered) {
            glyphs = PdfUnicodeScalarTextShaper.ToVisualOrder(text, glyphs, options.ParagraphBidiLevels);
            if (options.ParagraphBidiLevels != null)
                return new PdfGlyphRun(glyphs, Array.Empty<PdfTextEncodingDiagnostic>(), actualText: text);
            if (PdfExternalTextShaper.IsReversedLogicalRun(text, glyphs)) {
                return new PdfGlyphRun(glyphs, Array.Empty<PdfTextEncodingDiagnostic>(), actualText: null, OfficeTextDirection.RightToLeft, preserveGlyphUnicode: true);
            }
        }
        // A mirrored glyph extracts as its mirror image, even alone in a run that is not reordered.
        string? actualText = !options.PreservesPaintedGlyphs && (reordered || mirrored || OfficeTextElements.ResolveBaseDirection(text) == OfficeTextDirection.RightToLeft)
            ? text
            : null;
        return new PdfGlyphRun(glyphs, Array.Empty<PdfTextEncodingDiagnostic>(), actualText, preserveGlyphUnicode:
            options.PreservesPaintedGlyphs || reordered || options.ShapingMode == PdfTextShapingMode.OpenTypeLigatures && options.ShapingProvider == null && !OfficeManagedTextShaper.RequiresComplexLayout(text),
            isScalarBidi: reordered);
    }

    public double GetAscender(double fontSize) =>
        Ascent * fontSize / 1000D;

    public double GetDescender(double fontSize) =>
        Math.Abs(Descent) * fontSize / 1000D;

    public byte[] BuildFullOpenTypeFontFile() =>
        _data.ToArray();

    // CIDs are glyph ids. Pins keep each emitted glyph's ToUnicode entry
    // deterministic, so ordinary runs need no ActualText for extraction.
    internal IPdfGlyphTextPinner TextPinner => _textPins;

    /// <summary>Sets the grid this document's glyphs snap to when painted.</summary>
    internal PdfOpenTypeCffFontProgram WithTextPlacement(PdfTextPlacement? placement) {
        _textPins.TextPlacement = placement;
        _textPins.LayoutMetrics = _fontUnitLayoutMetrics;
        return this;
    }

    internal PdfTextShowCommand ToTextShowCommand(PdfGlyphRun run) => run.ToTextShowCommand().WithPinner(_textPins);

    internal void MergeTextPinsFrom(PdfOpenTypeCffFontProgram source) {
        if (ReferenceEquals(this, source)) return;
        _textPins.MergeFrom(source._textPins);
        KeyValuePair<int, string>[] clusterText;
        lock (source._usageLock) {
            if (source._clusterGlyphText.Count == 0) return;
            clusterText = source._clusterGlyphText.ToArray();
        }
        foreach (KeyValuePair<int, string> entry in clusterText) RecordClusterGlyphText(entry.Key, entry.Value);
    }

    /// <summary>
    /// Glyphs this program actually painted. Unlike <see cref="GetGlyphToUnicodeMappings()"/>, an unused program
    /// yields nothing, so merging usage between sections never pulls the whole cmap into a subset.
    /// </summary>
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
                // bracket keeps its own character); glyphs outside the cmap keep usage text.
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
        foreach (KeyValuePair<int, int> entry in _cmap) {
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
        }
    }

    /// <summary>
    /// Records the text of the cluster a glyph was painted in, for a glyph that has no text of its own
    /// (a conjunct part or a reordered mark). It only fills ToUnicode entries nothing else provides.
    /// </summary>
    internal void RecordClusterGlyphText(int glyphId, string clusterText) {
        if (glyphId <= 0 || string.IsNullOrEmpty(clusterText)) return;
        clusterText = OfficeArabicTextShaper.ToLogicalText(clusterText);
        if (clusterText.Length == 0) return;
        lock (_usageLock) {
            _usedGlyphIds.Add(glyphId);
            // The shortest cluster is the most specific; ties keep the ordinal first so output is deterministic.
            if (!_clusterGlyphText.TryGetValue(glyphId, out string? existing) || clusterText.Length < existing.Length ||
                clusterText.Length == existing.Length && string.CompareOrdinal(clusterText, existing) < 0)
                _clusterGlyphText[glyphId] = clusterText;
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
        lock (_usageLock) {
            bool hasMapping = _usedGlyphToUnicode.TryGetValue(glyphId, out string? existing);
            // A stored mapping already owns this glyph in the usage set; reset clears both.
            if (!hasMapping) _usedGlyphIds.Add(glyphId);
            // Called per glyph occurrence; the glyph -> unicode map needs the string only once per unique
            // glyph, so skip the ConvertFromUtf32 allocation when the glyph already maps to this scalar.
            if (hasMapping && ScalarEqualsText(existing!, unicodeScalar)) {
                return;
            }

            string unicodeText = OfficeArabicTextShaper.ToLogicalText(char.ConvertFromUtf32(unicodeScalar));
            if (!string.IsNullOrEmpty(unicodeText) &&
                (!hasMapping || ShouldReplaceGlyphUnicodeText(unicodeText, existing!))) {
                _usedGlyphToUnicode[glyphId] = unicodeText;
            }
        }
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
        unicodeText = OfficeArabicTextShaper.ToLogicalText(unicodeText);
        lock (_usageLock) {
            bool hasMapping = _usedGlyphToUnicode.TryGetValue(glyphId, out string? existingText);
            if (!hasMapping) _usedGlyphIds.Add(glyphId);
            if (!string.IsNullOrEmpty(unicodeText) &&
                (!hasMapping || ShouldReplaceGlyphUnicodeText(unicodeText, existingText!))) {
                _usedGlyphToUnicode[glyphId] = unicodeText;
            }
        }
    }

    private static bool ShouldReplaceGlyphUnicodeText(string candidate, string existing) {
        if (candidate.Length != existing.Length) {
            return candidate.Length > existing.Length;
        }

        return string.CompareOrdinal(candidate, existing) < 0;
    }

    private static Dictionary<string, TableRecord> ReadTableDirectory(byte[] data) {
        int numTables = ReadUInt16(data, 4);
        var tables = new Dictionary<string, TableRecord>(StringComparer.Ordinal);
        int recordOffset = 12;
        for (int index = 0; index < numTables; index++) {
            int offset = recordOffset + index * 16;
            EnsureRange(data, offset, 16);
            string tag = Encoding.ASCII.GetString(data, offset, 4);
            uint tableOffset = ReadUInt32(data, offset + 8);
            uint tableLength = ReadUInt32(data, offset + 12);
            if (tableOffset > int.MaxValue || tableLength > int.MaxValue) {
                throw new NotSupportedException("OpenType/CFF font table offsets are too large.");
            }

            EnsureRange(data, (int)tableOffset, (int)tableLength);
            tables[tag] = new TableRecord((int)tableOffset, (int)tableLength);
        }

        return tables;
    }

    private static Dictionary<int, int> CopyUnicodeCMap(IReadOnlyDictionary<int, int> unicodeCMap) {
        var copy = new Dictionary<int, int>(unicodeCMap.Count);
        foreach (KeyValuePair<int, int> entry in unicodeCMap) {
            copy[entry.Key] = entry.Value;
        }

        return copy;
    }

    private static TableRecord GetTable(Dictionary<string, TableRecord> tables, string tag) {
        if (!tables.TryGetValue(tag, out TableRecord record)) {
            throw new NotSupportedException("OpenType/CFF font is missing required '" + tag + "' table.");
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

    private static int ScaleMetric(int value, int unitsPerEm) =>
        (int)Math.Round(value * 1000D / unitsPerEm, MidpointRounding.AwayFromZero);

    private static int ReadScalar(string text, ref int index) {
        char ch = text[index++];
        if (char.IsHighSurrogate(ch)) {
            if (index < text.Length && char.IsLowSurrogate(text[index])) {
                return char.ConvertToUtf32(ch, text[index++]);
            }

            throw new ArgumentException("Text contains an unmatched high surrogate at index " + (index - 1).ToString(CultureInfo.InvariantCulture) + ".", nameof(text));
        }

        if (char.IsLowSurrogate(ch)) {
            throw new ArgumentException("Text contains an unmatched low surrogate at index " + (index - 1).ToString(CultureInfo.InvariantCulture) + ".", nameof(text));
        }

        return ch;
    }

    private static ArgumentException CreateUnsupportedGlyphException(string text, int index, int scalar) {
        string codePoint = "U+" + scalar.ToString("X", CultureInfo.InvariantCulture);
        string display = scalar <= 0x10FFFF ? char.ConvertFromUtf32(scalar) : string.Empty;
        string rendered = display.Length == 0 || char.IsControl(display, 0) ? string.Empty : " '" + display + "'";
        return new ArgumentException("Text contains character " + codePoint + rendered + " at index " + index.ToString(CultureInfo.InvariantCulture) + " that is not covered by the embedded OpenType/CFF font.", nameof(text));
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
            throw new NotSupportedException("OpenType/CFF font table data is truncated or invalid.");
        }
    }

    private readonly struct TableRecord {
        public TableRecord(int offset, int length) {
            Offset = offset;
            Length = length;
        }

        public int Offset { get; }
        public int Length { get; }
    }
}
