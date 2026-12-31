using System.Security.Cryptography;
using System.Text;
using OfficeIMO.Internal;

namespace OfficeIMO.Drawing;

/// <summary>
/// Small managed reader for sfnt fonts that use TrueType <c>glyf</c> outlines, used for dependency-free text rasterization.
/// </summary>
/// <remarks>
/// This type reads font files directly and does not call operating-system graphics or font APIs.
/// It supports the simple glyf/cmap/hmtx path needed by OfficeIMO renderers and falls back
/// cleanly when no suitable platform font file is available.
/// </remarks>
public sealed partial class OfficeTrueTypeFont : IOfficeBoundedFontProgram, IOfficeFontBaselineMetrics, IOfficeVariableFontProgram, IOfficeColorFontProgram, IOfficeMathFontProgram, IOfficeMathGlyphProgram {
    private const uint MaxTrueTypeCollectionFonts = 256;
    private const int MaxFontTableRecords = 512;
    private const int MaxFontCacheEntries = 1024;
    private static readonly object FontCacheLock = new();
    private static readonly Dictionary<string, OfficeTrueTypeFont?> FontCache = new(StringComparer.OrdinalIgnoreCase);
    private static readonly Dictionary<string, FontFamilyResolution> FontFamilyCache = new(StringComparer.OrdinalIgnoreCase);
    private readonly byte[] _data;
    private readonly int _cmap;
    private readonly int _cmapLength;
    private readonly int _glyf;
    private readonly int _head;
    private readonly int _hhea;
    private readonly int _hmtx;
    private readonly OfficeOpenTypeKerning _kerning;
    private readonly OfficeOpenTypeTracking? _tracking;
    // Few documents paint color glyphs, so their paint graphs are read when a glyph first asks for them.
    private readonly Lazy<OfficeOpenTypeColorGlyphs?>? _colorGlyphs;
    private OfficeOpenTypeColorGlyphs? ColorGlyphs => _colorGlyphs?.Value;
    private readonly int _loca;
    private readonly int _maxp;
    private readonly int _name;
    private readonly HashSet<int> _validFormat4Subtables;
    private readonly HashSet<int> _validFormat12Subtables;
    private readonly HashSet<int> _paintedNotdefScalars;
    private readonly OfficeTrueTypeVariations? _variations;
    private readonly OfficeFontVariationModel _variationModel;
    private readonly int _unitsPerEm;
    private readonly int _ascender;
    private readonly int _descender;
    private readonly int _lineGap;
    private readonly ushort _numGlyphs;
    private readonly ushort _numHMetrics;
    private readonly short _indexToLocFormat;
    private readonly int? _collectionIndex;
    // Hashing the whole program is deferred until a caller asks for the identity; many loads only validate a face.
    private string? _fingerprint;
    // Portable scalar-text projections require the original static face, including default-axis rejection.
    internal bool IsVariableFont => _variationModel.IsVariable;
    /// <summary>Static font math design metrics, when the selected face supplies a valid MATH table.</summary>
    public OfficeMathFontConstants? MathConstants { get; }
    OfficeMathGlyphData? IOfficeMathGlyphProgram.MathGlyphData => _mathGlyphData;
    private readonly OfficeMathGlyphData? _mathGlyphData;

    private OfficeTrueTypeFont(
        byte[] data,
        Dictionary<string, int> tables,
        IReadOnlyDictionary<string, int> tableLengths,
        int? collectionIndex,
        OfficeFontVariationModel? variationModel = null) {
        _data = data;
        _collectionIndex = collectionIndex;
        _variationModel = variationModel ?? OfficeFontVariationModel.None;
        _cmap = tables["cmap"];
        _cmapLength = tableLengths["cmap"];
        _glyf = tables["glyf"];
        _head = tables["head"];
        _hhea = tables["hhea"];
        _hmtx = tables["hmtx"];
        int gpos = tables.TryGetValue("GPOS", out int gposOffset) ? gposOffset : -1;
        int kern = tables.TryGetValue("kern", out int kernOffset) ? kernOffset : -1;
        OfficeOpenTypeReader? reader = collectionIndex == null ? OfficeOpenTypeReader.TryCreate(data) : null;
        if (_variationModel.IsVariable && reader == null) {
            reader = OfficeOpenTypeReader.TryCreate(data)
                ?? throw new InvalidDataException("The variable TrueType font table directory is invalid.");
        }
        _kerning = reader != null
            ? OfficeOpenTypeKerning.FromReader(reader, _variationModel)
            : new OfficeOpenTypeKerning(_data, kern, gpos, includeExtendedGpos: true);
        _loca = tables["loca"];
        _maxp = tables["maxp"];
        _name = tables.TryGetValue("name", out var name) ? name : -1;
        _faceDescriptor = WithNamedBold(ReadFaceDescriptor(data, tables, tableLengths, FaceStyle));
        _validFormat4Subtables = OfficeOpenTypeCmap.CollectValidFormat4Subtables(
            _data,
            _cmap,
            _cmapLength,
            OfficeOpenTypeCmap.MaximumSubtables);
        _validFormat12Subtables = OfficeOpenTypeCmap.CollectValidFormat12Subtables(
            _data,
            _cmap,
            _cmapLength,
            OfficeOpenTypeCmap.MaximumSubtables,
            OfficeOpenTypeCmap.MaximumFormat12Groups);
        _paintedNotdefScalars = tables.TryGetValue(OfficeOpenTypeCmap.PaintedNotdefTable, out int provenance) &&
            tableLengths.TryGetValue(OfficeOpenTypeCmap.PaintedNotdefTable, out int provenanceLength)
                ? OfficeOpenTypeCmap.ReadPaintedNotdefScalars(_data, provenance, provenanceLength) : new HashSet<int>();
        _tracking = tables.TryGetValue("trak", out int trackingOffset)
            ? OfficeOpenTypeTracking.Parse(data, trackingOffset, tableLengths["trak"]) : null;
        _unitsPerEm = ReadUInt16(_data, _head + 18);
        MathConstants = !_variationModel.IsVariable && tables.TryGetValue("MATH", out int mathOffset)
            ? OfficeOpenTypeMathConstants.TryRead(data, mathOffset, tableLengths["MATH"], _unitsPerEm)
            : null;
        _indexToLocFormat = ReadInt16(_data, _head + 50);
        OfficeOpenTypeMvarMetrics? mvar = reader != null && _variationModel.IsVariable
            ? OfficeOpenTypeMvarMetrics.TryParse(reader, _variationModel)
            : null;
        _ascender = checked(ReadInt16(_data, _hhea + 4) + (mvar?.HorizontalAscenderDelta ?? 0));
        _descender = checked(ReadInt16(_data, _hhea + 6) + (mvar?.HorizontalDescenderDelta ?? 0));
        _lineGap = checked(ReadInt16(_data, _hhea + 8) + (mvar?.HorizontalLineGapDelta ?? 0));
        _numHMetrics = ReadUInt16(_data, _hhea + 34);
        _numGlyphs = ReadUInt16(_data, _maxp + 4);
        _fixedGlyphTables = new FixedGlyphTables(tables, tableLengths);
        _mathGlyphData = !_variationModel.IsVariable && tables.TryGetValue("MATH", out int glyphMathOffset)
            ? OfficeOpenTypeMathGlyphs.TryRead(data, glyphMathOffset, tableLengths["MATH"], _numGlyphs) : null;
        _colorGlyphs = reader == null || !tables.ContainsKey("COLR") ? null : OfficeOpenTypeColorGlyphs.ReadLater(reader,
            varies: _variationModel.NormalizedCoordinates.Any(static coordinate => coordinate != 0D));
        _bitmapGlyphs = reader == null ? null : OfficeOpenTypeBitmapGlyphs.TryCreate(reader, _unitsPerEm, GetOutlineOrigin);
        _svgGlyphs = reader == null ? null : OfficeOpenTypeSvgGlyphs.TryCreate(reader);
        _hasUnreadColorTable = tables.ContainsKey("sbix") || tables.ContainsKey("CBDT") || tables.ContainsKey("SVG ");
        _hasColorTable = tables.ContainsKey("COLR");
        _variations = variationModel != null && variationModel.IsVariable
            ? OfficeTrueTypeVariations.Parse(data, tables, variationModel, _numGlyphs)
            : null;
    }

    /// <inheritdoc />
    public string Fingerprint => _trackingEvaluationScale == 1D ? BaseFingerprint
        : BaseFingerprint + ":tracking-scale=" + OfficeIMO.Core.Internal.OfficeRoundTripText.Format(_trackingEvaluationScale, System.Globalization.CultureInfo.InvariantCulture);
    IReadOnlyDictionary<string, float> IOfficeVariableFontProgram.VariationCoordinatesForShaping =>
        _variationModel?.DesignCoordinates ?? OfficeFontVariationModel.None.DesignCoordinates;

    private string BaseFingerprint => _fingerprint ??= ComputeFingerprint(_data, _collectionIndex)
        + (_variationModel.IsVariable ? ":axes=" + _variationModel.Identity : string.Empty);

    private static string ComputeFingerprint(byte[] data, int? collectionIndex) {
        using HashAlgorithm hash = SHA256.Create();
        byte[] digest = hash.ComputeHash(data);
        return "sha256:" + OfficeRuntimeCompatibility.ToLowerHexString(digest) + ":face="
            + (collectionIndex.HasValue
                ? collectionIndex.Value.ToString(System.Globalization.CultureInfo.InvariantCulture)
                : "auto");
    }

    /// <summary>Full path of the font file this face was loaded from, or null when it was decoded from bytes.</summary>
    public string? SourcePath { get; private set; }

    /// <summary>Attempts to load a common platform font without using operating-system font APIs.</summary>
    /// <param name="font">The first suitable font found. <see cref="SourcePath"/> names its file.</param>
    /// <returns><see langword="true"/> when a suitable font was loaded.</returns>
    public static bool TryLoadDefault(
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeTrueTypeFont? font) {
        font = LoadDefaultOrNull();
        return font != null;
    }

    internal static OfficeTrueTypeFont? LoadDefaultOrNull() {
        foreach (var path in CandidatePaths()) {
            var font = LoadOrNull(path);
            if (font != null && font.HasGlyphs("OfficeIMO 0123456789")) return font;
        }

        return null;
    }

    /// <summary>
    /// Attempts to load the first resolvable font from a CSS/Office-style font-family fallback list.
    /// </summary>
    /// <param name="fontFamily">CSS/Office-style font-family fallback list.</param>
    /// <param name="font">The resolved font. <see cref="SourcePath"/> names its file.</param>
    /// <returns><see langword="true"/> when a family in the list was loaded.</returns>
    public static bool TryLoadFontFamily(string? fontFamily,
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeTrueTypeFont? font) {
        font = LoadFontFamilyOrNull(fontFamily);
        return font != null;
    }

    internal static OfficeTrueTypeFont? LoadFontFamilyOrNull(string? fontFamily) {
        string cacheKey = NormalizeFontFamilyCacheKey(fontFamily);
        lock (FontCacheLock) {
            if (FontFamilyCache.TryGetValue(cacheKey, out FontFamilyResolution cached)) return cached.Font;
        }

        FontFamilyResolution resolved = ResolveFontFamily(fontFamily);
        lock (FontCacheLock) {
            if (FontFamilyCache.Count >= MaxFontCacheEntries) FontFamilyCache.Clear();
            FontFamilyCache[cacheKey] = resolved;
        }

        return resolved.Font;
    }

    /// <summary>Attempts to load a font face from a file, optionally selecting a collection index and face name.</summary>
    /// <param name="path">Path to a TrueType font file or collection, including OpenType fonts that use TrueType <c>glyf</c> outlines.</param>
    /// <param name="collectionIndex">Zero-based collection face index, or <see langword="null"/> to search the collection for the first suitable face.</param>
    /// <param name="faceName">Preferred family, full, or PostScript face name; <see langword="null"/> accepts any suitable face.</param>
    /// <param name="font">The matching font.</param>
    /// <returns><see langword="false"/> when the file cannot be read or no matching supported face exists.</returns>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static bool TryLoad(string? path,
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeTrueTypeFont? font, int? collectionIndex = null, string? faceName = null) {
#pragma warning restore RS0026
        font = LoadOrNull(path, collectionIndex, faceName);
        return font != null;
    }

    internal static OfficeTrueTypeFont? LoadOrNull(string? path, int? collectionIndex = null, string? faceName = null) {
        if (collectionIndex.HasValue && collectionIndex.Value < 0) return null;
        if (string.IsNullOrWhiteSpace(path)) return null;
        try {
            var fullPath = Path.GetFullPath(path);
            var cacheKey = fullPath + "#" + (collectionIndex.HasValue ? collectionIndex.Value.ToString(System.Globalization.CultureInfo.InvariantCulture) : "auto") + "#" + (faceName ?? string.Empty);
            lock (FontCacheLock) {
                if (FontCache.TryGetValue(cacheKey, out var cached)) return cached;
            }

            var font = File.Exists(fullPath) ? LoadOrNull(File.ReadAllBytes(fullPath), collectionIndex, faceName) : null;
            if (font != null) font.SourcePath = fullPath;
            lock (FontCacheLock) {
                if (FontCache.Count >= MaxFontCacheEntries) FontCache.Clear();
                FontCache[cacheKey] = font;
            }
            return font;
        } catch (IOException) {
        } catch (UnauthorizedAccessException) {
        } catch (ArgumentException) {
        } catch (NotSupportedException) {
        } catch (IndexOutOfRangeException) {
        }

        return null;
    }

    /// <summary>Attempts to decode a font face from memory, optionally selecting a collection index and face name.</summary>
    /// <param name="data">Complete TrueType font or collection data, including OpenType fonts that use TrueType <c>glyf</c> outlines.</param>
    /// <param name="collectionIndex">Zero-based collection face index, or <see langword="null"/> to search the collection for the first suitable face.</param>
    /// <param name="faceName">Preferred family, full, or PostScript face name; <see langword="null"/> accepts any suitable face.</param>
    /// <param name="font">The matching font.</param>
    /// <returns><see langword="false"/> when the data is malformed, unsupported, or contains no matching face.</returns>
#pragma warning disable RS0026 // Overloads differ by required parameters; optional ones stay last.
    public static bool TryLoad(byte[] data,
#if NETCOREAPP3_0_OR_GREATER
            [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
            out OfficeTrueTypeFont? font, int? collectionIndex = null, string? faceName = null) {
#pragma warning restore RS0026
        font = LoadOrNull(data, collectionIndex, faceName);
        return font != null;
    }

    internal static OfficeTrueTypeFont? LoadOrNull(byte[] data, int? collectionIndex = null, string? faceName = null) {
        if (collectionIndex.HasValue && collectionIndex.Value < 0) return null;
        try {
            if (data.Length < 12) return null;
            var scaler = ReadUInt32(data, 0);
            if (scaler == 0x74746366) {
                var fontCount = ReadUInt32(data, 8);
                if (fontCount == 0 || fontCount > MaxTrueTypeCollectionFonts) return null;
                if (data.Length < 12 + fontCount * 4) return null;
                if (collectionIndex.HasValue) {
                    if (collectionIndex.Value >= fontCount) return null;
                    var indexedFont = LoadOrNull(data, CheckedOffset(data, ReadUInt32(data, 12 + collectionIndex.Value * 4)), collectionIndex.Value);
                    return indexedFont != null && indexedFont.MatchesName(faceName) ? indexedFont : null;
                }

                for (var i = 0; i < fontCount; i++) {
                    var directoryOffset = CheckedOffset(data, ReadUInt32(data, 12 + i * 4));
                    var font = LoadOrNull(data, directoryOffset, (int)i);
                    if (font != null && font.HasGlyphs("OfficeIMO 0123456789") && font.MatchesName(faceName)) return font;
                }

                return null;
            }

            if (collectionIndex.HasValue && collectionIndex.Value > 0) return null;
            var standalone = LoadOrNull(data, 0, null);
            return standalone != null && standalone.MatchesName(faceName) ? standalone : null;
        } catch (InvalidDataException) {
            return null;
        } catch (ArgumentOutOfRangeException) {
            return null;
        } catch (IndexOutOfRangeException) {
            return null;
        }
    }

    internal static OfficeTrueTypeFont? LoadOrNull(
        byte[] data,
        OfficeFontVariationModel variationModel,
        out string? error) {
        ArgumentNullException.ThrowIfNull(variationModel);
        error = null;
        try {
            return LoadOrNull(data, 0, null, variationModel);
        } catch (Exception exception) when (exception is InvalidDataException
                                            || exception is NotSupportedException
                                            || exception is OverflowException
                                            || exception is ArgumentOutOfRangeException
                                            || exception is IndexOutOfRangeException) {
            error = exception.Message;
            return null;
        }
    }

    private static OfficeTrueTypeFont? LoadOrNull(byte[] data, int directoryOffset, int? collectionIndex) {
        return LoadOrNull(data, directoryOffset, collectionIndex, null);
    }

    private static OfficeTrueTypeFont? LoadOrNull(
        byte[] data,
        int directoryOffset,
        int? collectionIndex,
        OfficeFontVariationModel? variationModel) {
        if (directoryOffset < 0 || directoryOffset + 12 > data.Length) return null;
        var scaler = ReadUInt32(data, directoryOffset);
        if (scaler != 0x00010000 && scaler != 0x74727565) return null;
        var count = ReadUInt16(data, directoryOffset + 4);
        if (count == 0 || count > MaxFontTableRecords) return null;
        if (data.Length < directoryOffset + 12 + count * 16) return null;
        var tables = new Dictionary<string, int>(StringComparer.Ordinal);
        var tableLengths = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var i = 0; i < count; i++) {
            var record = directoryOffset + 12 + i * 16;
            if (record + 16 > data.Length) return null;
            var tag = ((char)data[record]).ToString() + (char)data[record + 1] + (char)data[record + 2] + (char)data[record + 3];
            uint offsetValue = ReadUInt32(data, record + 8);
            uint lengthValue = ReadUInt32(data, record + 12);
            if (offsetValue > int.MaxValue || lengthValue > int.MaxValue || tables.ContainsKey(tag)) return null;
            // Optional empty tables carry no data. An empty glyf table is different:
            // a space-only subset can have no outlines, with every loca entry zero.
            if (lengthValue == 0 && offsetValue <= (uint)data.Length) {
                if (tag == "glyf") {
                    tables[tag] = (int)offsetValue;
                    tableLengths[tag] = 0;
                }
                continue;
            }
            var offset = CheckedOffset(data, offsetValue);
            int length = checked((int)lengthValue);
            if (offset > data.Length - length) return null;
            tables[tag] = offset;
            tableLengths[tag] = length;
        }

        if (directoryOffset == 0 && !tables.ContainsKey("glyf") && tables.ContainsKey("CBDT")) {
            byte[] complete = AddOutlinesToBitmapOnlyFont(data);
            return ReferenceEquals(complete, data) ? null : LoadOrNull(complete, 0, collectionIndex, variationModel);
        }
        foreach (var required in new[] { "cmap", "glyf", "head", "hhea", "hmtx", "loca", "maxp" }) if (!tables.ContainsKey(required)) return null;
        // Advance-width reads must stay inside the declared tables, including fonts
        // whose directory is valid but whose long horizontal metrics are truncated.
        if (tableLengths["head"] < 54 || tableLengths["hhea"] < 36 || tableLengths["maxp"] < 6) return null;
        int glyphCount = ReadUInt16(data, tables["maxp"] + 4);
        int metricCount = ReadUInt16(data, tables["hhea"] + 34);
        if (glyphCount == 0 || metricCount == 0 || metricCount > glyphCount
            || tableLengths["hmtx"] < metricCount * 4) return null;
        if (tableLengths["glyf"] == 0 && !OfficeTrueTypeGlyphData.HasOnlyEmptyLocations(
                data, tables["loca"], tableLengths["loca"], glyphCount,
                ReadInt16(data, tables["head"] + 50))) return null;
        return new OfficeTrueTypeFont(data, tables, tableLengths, collectionIndex, variationModel);
    }

    /// <inheritdoc />
    public double Measure(string text, double fontSize) {
        if (_variations != null || text.Length > MaximumMeasuredTextLength) return MeasureText(text, fontSize);
        var key = (text, fontSize, _trackingEvaluationScale);
        if (_measuredWidths.TryGetValue(key, out double measured)) return measured;
        measured = MeasureText(text, fontSize);
        _measuredWidths.TryAdd(key, measured);
        return measured;
    }

    // Layout measures the same words repeatedly, for intrinsic sizes and again for line breaking.
    private const int MaximumMeasuredTextLength = 128;
    private const int MaximumMeasuredTexts = 8192;
    private readonly OfficeBoundedCache<(string, double, double), double> _measuredWidths =
        new OfficeBoundedCache<(string, double, double), double>(MaximumMeasuredTexts);

    private double MeasureText(string text, double fontSize) {
        var scale = ScaleFor(fontSize);
        if (TryMeasurePlainText(text, fontSize, out double plainWidth)) return plainWidth;
        var width = 0.0;
        double tracking = HorizontalTracking(fontSize);
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget = _variations?.CreateWorkBudget();
        // Sized for an ordinary run; long text can consist of characters that map to no glyph.
        int capacity = Math.Min(text.Length, 256);
        var glyphs = new List<int>(capacity);
        var scalars = new List<int>(capacity);
        List<int>? textIndexes = _tracking == null ? null : new List<int>(capacity);
        for (int index = 0; index < text.Length;) {
            int textIndex = index;
            int glyph = ReadMappedGlyph(text, ref index, out int scalar);
            if (glyph < 0) continue;
            textIndexes?.Add(textIndex);
            glyphs.Add(glyph);
            scalars.Add(scalar);
        }
        bool[]? boundaries = textIndexes == null ? null : TrackingBoundaries(text, textIndexes);
        bool[]? missingSpaces = FindMissingEmSpaces(glyphs, scalars);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphs, scalars, synthesizedSpaces: missingSpaces);
        for (int index = 0; index < glyphs.Count; index++) {
            width += checked(TextAdvanceWidth((ushort)glyphs[index], OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index),
                             variationWorkBudget, CancellationToken.None) +
                             positioning[index].XAdvance) * scale + (boundaries == null || boundaries[index] ? tracking : 0D);
        }
        return width;
    }

    internal IReadOnlyList<double> MeasureTextElements(IReadOnlyList<string> elements, double fontSize) {
        var widths = new double[elements.Count];
        double scale = ScaleFor(fontSize);
        double tracking = HorizontalTracking(fontSize);
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget = _variations?.CreateWorkBudget();
        var glyphs = new List<int>();
        var scalars = new List<int>();
        var elementIndexes = new List<int>();
        var textIndexes = new List<int>();
        int sourceOffset = 0;
        for (int elementIndex = 0; elementIndex < elements.Count; elementIndex++) {
            string text = elements[elementIndex];
            for (int textIndex = 0; textIndex < text.Length;) {
                int sourceIndex = sourceOffset + textIndex;
                int glyph = ReadMappedGlyph(text, ref textIndex, out int scalar);
                if (glyph < 0) continue;
                textIndexes.Add(sourceIndex);
                glyphs.Add(glyph);
                scalars.Add(scalar);
                elementIndexes.Add(elementIndex);
            }
            sourceOffset += text.Length;
        }
        bool[]? boundaries = TrackingBoundaries(string.Concat(elements), textIndexes);
        bool[]? missingSpaces = FindMissingEmSpaces(glyphs, scalars);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphs, scalars, synthesizedSpaces: missingSpaces);
        for (int index = 0; index < glyphs.Count; index++) {
            widths[elementIndexes[index]] += checked(
                TextAdvanceWidth((ushort)glyphs[index], OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index),
                    variationWorkBudget, CancellationToken.None) +
                positioning[index].XAdvance) * scale + (boundaries == null || boundaries[index] ? tracking : 0D);
        }
        return widths;
    }

    /// <inheritdoc />
    public double LineHeight(double fontSize) {
        return Math.Max(1, _ascender - _descender) * ScaleFor(fontSize);
    }

    /// <inheritdoc />
    public double BaselineOffset(double fontSize) => _ascender * ScaleFor(fontSize);

    internal double LineSpacingRatio =>
        Math.Max(1, _ascender - _descender + _lineGap) / (double)_unitsPerEm;

    /// <summary>
    /// Reads flattened fill contours for the supplied text at a top-left baseline box.
    /// </summary>
    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContours(string text, double x, double y, double fontSize) {
        return GetTextContoursBounded(text, x, y, fontSize, int.MaxValue, CancellationToken.None);
    }

    /// <inheritdoc />
    public IReadOnlyList<IReadOnlyList<OfficePoint>> GetTextContoursBounded(
        string text,
        double x,
        double y,
        double fontSize,
        int maxPointCount,
        CancellationToken cancellationToken) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxPointCount);
        if (string.IsNullOrEmpty(text)) {
            return new List<List<OfficePoint>>();
        }

        var scale = ScaleFor(fontSize);
        var cursor = x;
        double tracking = HorizontalTracking(fontSize);
        var baseline = y + _ascender * scale;
        int pointCount = 0;
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget = _variations?.CreateWorkBudget();
        // Sized for an ordinary run; long text can consist of characters that map to no glyph or paint nothing.
        int capacity = Math.Min(text.Length, 256);
        var glyphIds = new List<int>(capacity);
        var scalars = new List<int>(capacity);
        List<int>? textIndexes = tracking == 0D ? null : new List<int>(capacity);
        for (int index = 0; index < text.Length;) {
            cancellationToken.ThrowIfCancellationRequested();
            int textIndex = index;
            int glyph = ReadMappedGlyph(text, ref index, out int scalar);
            if (glyph < 0) continue;
            textIndexes?.Add(textIndex);
            glyphIds.Add(checked((ushort)glyph));
            scalars.Add(scalar);
        }
        bool[]? boundaries = textIndexes == null ? null : TrackingBoundaries(text, textIndexes);
        bool[]? missingSpaces = FindMissingEmSpaces(glyphIds, scalars);
        OfficeOpenTypeGlyphPositioning[] positioning = _kerning.PositionRun(glyphIds, scalars, synthesizedSpaces: missingSpaces);

        var contours = new List<List<OfficePoint>>(Math.Min(glyphIds.Count, capacity) * 2);
        for (int index = 0; index < glyphIds.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            ushort glyph = (ushort)glyphIds[index];
            double glyphX = cursor + positioning[index].XPlacement * scale;
            if (glyph != 0 || HasPaintedNotdefMapping(scalars[index])) {
                AppendGlyphContours(contours, glyph, new FontTransform(scale, 0, 0, -scale, glyphX, baseline),
                    variationWorkBudget, maxPointCount, ref pointCount, cancellationToken);
            }
            int positionedAdvance = checked(
                TextAdvanceWidth(glyph, OfficeMissingSpaceMetrics.IsSynthesized(missingSpaces, index),
                    variationWorkBudget, cancellationToken) +
                positioning[index].XAdvance);
            cursor += positionedAdvance * scale + (boundaries == null || boundaries[index] ? tracking : 0D);
        }

        return contours;
    }

    /// <summary>Best-effort display name read from the font name table.</summary>
    public string? DisplayName => FirstName(4) ?? FirstName(1) ?? FirstName(6) ?? FirstName(2);

    /// <summary>Collection index when the font was loaded from a TrueType collection.</summary>
    public int? CollectionIndex => _collectionIndex;

    internal bool HasGlyphs(string value) =>
        OfficeOpenTypeCmap.HasGlyphs(value, GlyphMapper, VariationGlyphMapper, PaintedNotdefTest);

    private int ReadMappedGlyph(string text, ref int index, out int scalar) =>
        OfficeOpenTypeCmap.ReadMappedGlyph(text, ref index, GlyphMapper, VariationGlyphMapper, out scalar);

    // Glyph mapping runs for every text check, so its delegates are created once.
    private Func<int, int>? _glyphMapper;
    private Func<int, int, int>? _variationGlyphMapper;
    private Func<int, bool>? _paintedNotdefTest;
    private Func<int, int> GlyphMapper => _glyphMapper ??= scalar => MapGlyph(scalar);
    private Func<int, int, int> VariationGlyphMapper => _variationGlyphMapper ??= MapVariationGlyph;
    private Func<int, bool> PaintedNotdefTest => _paintedNotdefTest ??= HasPaintedNotdefMapping;

    private int MapVariationGlyph(int scalar, int selector) => OfficeOpenTypeCmap.MapVariationSequence(
        _data,
        _cmap,
        _cmapLength,
        _numGlyphs,
        scalar,
        selector,
        GlyphMapper);

    private bool MatchesName(string? faceName) {
        if (string.IsNullOrWhiteSpace(faceName)) return true;
        var requested = faceName!;
        foreach (var name in ReadNames()) {
            if (name.Equals(requested, StringComparison.OrdinalIgnoreCase)) return true;
            if (name.IndexOf(requested, StringComparison.OrdinalIgnoreCase) >= 0) return true;
        }

        return false;
    }

    private IEnumerable<string> ReadNames() {
        if (_name < 0 || _name + 6 > _data.Length) yield break;
        var count = ReadUInt16(_data, _name + 2);
        var stringOffset = _name + ReadUInt16(_data, _name + 4);
        for (var i = 0; i < count; i++) {
            var record = _name + 6 + i * 12;
            if (record + 12 > _data.Length) yield break;
            var nameId = ReadUInt16(_data, record + 6);
            if (nameId != 1 && nameId != 2 && nameId != 4 && nameId != 6) continue;
            var platform = ReadUInt16(_data, record);
            var length = ReadUInt16(_data, record + 8);
            var offset = stringOffset + ReadUInt16(_data, record + 10);
            if (offset < 0 || length == 0 || offset + length > _data.Length) continue;
            var value = DecodeName(platform, offset, length).Trim();
            if (value.Length > 0) yield return value;
        }
    }

    private string DecodeName(ushort platform, int offset, int length) {
        if (platform == 0 || platform == 3) return Encoding.BigEndianUnicode.GetString(_data, offset, length);
        return Encoding.ASCII.GetString(_data, offset, length);
    }

    private string? FirstName(ushort requestedNameId) {
        if (_name < 0 || _name + 6 > _data.Length) return null;
        var count = ReadUInt16(_data, _name + 2);
        var stringOffset = _name + ReadUInt16(_data, _name + 4);
        for (var i = 0; i < count; i++) {
            var record = _name + 6 + i * 12;
            if (record + 12 > _data.Length) return null;
            if (ReadUInt16(_data, record + 6) != requestedNameId) continue;
            var platform = ReadUInt16(_data, record);
            var length = ReadUInt16(_data, record + 8);
            var offset = stringOffset + ReadUInt16(_data, record + 10);
            if (offset < 0 || length == 0 || offset + length > _data.Length) continue;
            var value = DecodeName(platform, offset, length).Trim();
            if (value.Length > 0) return value;
        }

        return null;
    }

    private double ScaleFor(double fontSize) {
        return fontSize / Math.Max(1, _unitsPerEm);
    }

    private static int ReadScalar(string value, ref int index) {
        char first = value[index++];
        if (char.IsHighSurrogate(first) && index < value.Length && char.IsLowSurrogate(value[index])) {
            return char.ConvertToUtf32(first, value[index++]);
        }

        return first;
    }

    private static bool IsWhitespaceScalar(int scalar) => scalar <= char.MaxValue && char.IsWhiteSpace((char)scalar);

    // A PDF may explicitly map a character to an inked .notdef glyph. A cmap lookup returns
    // zero for both that mapping and an absent character, so coverage must inspect the cmap
    // entry before treating the painted placeholder as missing.
    private bool HasPaintedNotdefMapping(int scalar) {
        if (!_paintedNotdefScalars.Contains(scalar) || _numGlyphs == 0 ||
            GlyphOffset(0) == GlyphOffset(1) && ColorGlyphs?.HasColorGlyph(0) != true || _cmapLength < 4)
            return false;
        int end = checked(_cmap + _cmapLength);
        int count = ReadUInt16(_data, _cmap + 2);
        if (count == 0 || count > OfficeOpenTypeCmap.MaximumSubtables || _cmap + 4 > end - count * 8)
            return false;
        for (int index = 0; index < count; index++) {
            int record = _cmap + 4 + index * 8;
            if (!OfficeOpenTypeCmap.IsUnicodeEncoding(ReadUInt16(_data, record), ReadUInt16(_data, record + 2))) continue;
            uint relative = ReadUInt32(_data, record + 4);
            if (relative > (uint)(_cmapLength - 2)) continue;
            int table = _cmap + checked((int)relative);
            int format = ReadUInt16(_data, table);
            if (format == 4 && scalar <= char.MaxValue && _validFormat4Subtables.Contains(table)) {
                int segments = ReadUInt16(_data, table + 6) / 2;
                int endCodes = table + 14;
                int starts = endCodes + segments * 2 + 2;
                int low = 0;
                int high = segments - 1;
                while (low <= high) {
                    int segment = low + (high - low) / 2;
                    int first = ReadUInt16(_data, starts + segment * 2);
                    int last = ReadUInt16(_data, endCodes + segment * 2);
                    if (scalar < first) high = segment - 1;
                    else if (scalar > last) low = segment + 1;
                    else {
                        if (scalar != 0xffff && MapFormat4(table, end, scalar) == 0) return true;
                        break;
                    }
                }
            } else if (format == 12 && _validFormat12Subtables.Contains(table)) {
                uint groups = ReadUInt32(_data, table + 12);
                int firstGroup = table + 16;
                uint low = 0;
                uint high = groups;
                while (low < high) {
                    uint group = low + (high - low) / 2;
                    int entry = firstGroup + checked((int)group * 12);
                    uint first = ReadUInt32(_data, entry);
                    if (first < scalar) low = group + 1;
                    else if (first > scalar) high = group;
                    else return ReadUInt32(_data, entry + 8) == 0;
                }
            }
        }
        return false;
    }

    // Layout, coverage checks and painting ask for the same characters many times over. The mapping is a
    // fixed fact of the immutable font data, so answers for the first 0x3000 characters are kept with the
    // font, one page of 256 at a time. An entry holds the glyph plus one; racing writers store equal values.
    private const int RememberedScalars = 0x3000;
    private readonly int[]?[] _mappedGlyphPages = new int[RememberedScalars >> 8][];

    private ushort MapGlyph(int scalar) {
        if ((uint)scalar >= RememberedScalars) return MapGlyphFromCmap(scalar);
        int[]? page = Volatile.Read(ref _mappedGlyphPages[scalar >> 8]);
        if (page == null) {
            page = new int[256];
            page = Interlocked.CompareExchange(ref _mappedGlyphPages[scalar >> 8], page, null) ?? page;
        }
        int entry = page[scalar & 0xFF];
        if (entry != 0) return (ushort)(entry - 1);
        ushort glyph = MapGlyphFromCmap(scalar);
        page[scalar & 0xFF] = glyph + 1;
        return glyph;
    }

    private ushort MapGlyphFromCmap(int scalar) {
        if (scalar < 0 || scalar > 0x10FFFF) return 0;
        var cmapOffset = _cmap;
        int cmapEnd = checked(cmapOffset + _cmapLength);
        if (_cmapLength < 4) return 0;
        var subtableCount = ReadUInt16(_data, cmapOffset + 2);
        if (subtableCount == 0 || subtableCount > OfficeOpenTypeCmap.MaximumSubtables) return 0;
        if (cmapOffset + 4 > cmapEnd - subtableCount * 8) return 0;
        var best = 0;
        var bestScore = 0;
        for (var i = 0; i < subtableCount; i++) {
            var record = cmapOffset + 4 + i * 8;
            var platform = ReadUInt16(_data, record);
            var encoding = ReadUInt16(_data, record + 2);
            uint offsetValue = ReadUInt32(_data, record + 4);
            if (offsetValue > (uint)(_cmapLength - 2)) continue;
            int offset = checked((int)offsetValue);
            var absolute = cmapOffset + offset;
            if (absolute < cmapOffset || absolute > cmapEnd - 2) continue;
            var format = ReadUInt16(_data, absolute);
            if (!OfficeOpenTypeCmap.IsUnicodeEncoding(platform, encoding)) continue;
            if (format == 4 && !_validFormat4Subtables.Contains(absolute)) continue;
            if (format == 12 && !_validFormat12Subtables.Contains(absolute)) continue;
            var score = OfficeOpenTypeCmap.ScoreSubtable(
                format,
                platform,
                encoding,
                preferFormat12: scalar > 0xFFFF);
            if ((format == 4 || format == 12) && score > bestScore) {
                best = absolute;
                bestScore = score;
            }
        }

        if (best != 0) {
            ushort glyph = MapCmapSubtable(best, cmapEnd, scalar);
            if (glyph == 0) glyph = MapFallbackCmapSubtable(best, cmapEnd, scalar, subtableCount);
            if (glyph != 0) return glyph;
        }
        return MapSymbolCmapSubtable(cmapEnd, scalar, subtableCount);
    }

    // Symbol and Wingdings list their glyphs by character code in a (3,0) table, usually at U+F000 plus the code.
    // Documents store that text either as the plain code or as the private-use character, except that U+00A0 is the
    // space it is in every other font.
    private ushort MapSymbolCmapSubtable(int cmapEnd, int scalar, int subtableCount) {
        if (scalar < 0x20 || scalar > 0xFF && (scalar < 0xF020 || scalar > 0xF0FF)) return 0;
        for (int index = 0; index < subtableCount; index++) {
            int record = _cmap + 4 + index * 8;
            if (ReadUInt16(_data, record) != 3 || ReadUInt16(_data, record + 2) != 0) continue;
            uint offsetValue = ReadUInt32(_data, record + 4);
            if (offsetValue > (uint)(_cmapLength - 2)) continue;
            int table = _cmap + checked((int)offsetValue);
            if (!_validFormat4Subtables.Contains(table)) continue;
            ushort glyph = MapFormat4(table, cmapEnd, scalar);
            return glyph != 0 || scalar > 0xFF || scalar == 0xA0 ? glyph : MapFormat4(table, cmapEnd, 0xF000 | scalar);
        }
        return 0;
    }

    private ushort MapCmapSubtable(int table, int cmapEnd, int scalar) =>
        ReadUInt16(_data, table) == 12
            ? MapFormat12(table, cmapEnd, scalar)
            : MapFormat4(table, cmapEnd, scalar);

    private ushort MapFallbackCmapSubtable(int selectedTable, int cmapEnd, int scalar, int subtableCount) {
        int bestScore = 0;
        ushort bestGlyph = 0;
        for (int index = 0; index < subtableCount; index++) {
            int record = _cmap + 4 + index * 8;
            int platform = ReadUInt16(_data, record);
            int encoding = ReadUInt16(_data, record + 2);
            uint offsetValue = ReadUInt32(_data, record + 4);
            if (offsetValue > (uint)(_cmapLength - 2)) continue;
            int table = _cmap + checked((int)offsetValue);
            if (table == selectedTable || table < _cmap || table > cmapEnd - 2 ||
                !OfficeOpenTypeCmap.IsUnicodeEncoding(platform, encoding)) continue;
            int format = ReadUInt16(_data, table);
            if (format == 4 && (scalar > 0xFFFF || !_validFormat4Subtables.Contains(table))) continue;
            if (format == 12 && !_validFormat12Subtables.Contains(table)) continue;
            if (format != 4 && format != 12) continue;
            int score = OfficeOpenTypeCmap.ScoreSubtable(
                format,
                platform,
                encoding,
                preferFormat12: scalar > 0xFFFF);
            if (score <= bestScore) continue;
            ushort glyph = MapCmapSubtable(table, cmapEnd, scalar);
            if (glyph == 0) continue;
            bestGlyph = glyph;
            bestScore = score;
        }
        return bestGlyph;
    }

    private ushort MapFormat4(int table, int cmapEnd, int scalar) {
        if (!_validFormat4Subtables.Contains(table)) return 0;
        if (scalar > char.MaxValue) return 0;
        if (table < _cmap || table > cmapEnd - 16) return 0;
        var length = ReadUInt16(_data, table + 2);
        if (length < 16 || table > cmapEnd - length) return 0;
        var code = scalar;
        var segCount = ReadUInt16(_data, table + 6) / 2;
        if (segCount == 0 || segCount > OfficeOpenTypeCmap.MaximumFormat4Segments) return 0;
        var endCodes = table + 14;
        var startCodes = endCodes + segCount * 2 + 2;
        var idDeltas = startCodes + segCount * 2;
        var idRangeOffsets = idDeltas + segCount * 2;
        if (idRangeOffsets < table || idRangeOffsets + segCount * 2 > table + length) return 0;

        int low = 0;
        int high = segCount - 1;
        while (low <= high) {
            int i = low + (high - low) / 2;
            int end = ReadUInt16(_data, endCodes + i * 2);
            int start = ReadUInt16(_data, startCodes + i * 2);
            if (code < start) {
                high = i - 1;
                continue;
            }
            if (code > end) {
                low = i + 1;
                continue;
            }
            int delta = ReadInt16(_data, idDeltas + i * 2);
            int rangeOffset = ReadUInt16(_data, idRangeOffsets + i * 2);
            if (rangeOffset == 0) return ValidateMappedGlyph((ushort)((code + delta) & 0xffff));
            int glyphOffset = idRangeOffsets + i * 2 + rangeOffset + (code - start) * 2;
            if (glyphOffset < table || glyphOffset > table + length - 2) return 0;
            ushort glyph = ReadUInt16(_data, glyphOffset);
            return glyph == 0 ? (ushort)0 : ValidateMappedGlyph((ushort)((glyph + delta) & 0xffff));
        }

        return 0;
    }

    private ushort MapFormat12(int table, int cmapEnd, int scalar) {
        if (!_validFormat12Subtables.Contains(table)) return 0;
        if (table < _cmap || table > cmapEnd - 16) return 0;
        var length = ReadUInt32(_data, table + 4);
        if (length < 16 || length > int.MaxValue || table > cmapEnd - (int)length) return 0;
        uint code = (uint)scalar;
        var groups = ReadUInt32(_data, table + 12);
        if (groups > OfficeOpenTypeCmap.MaximumFormat12Groups || groups > (length - 16U) / 12U) return 0;
        var groupOffset = table + 16;
        uint low = 0;
        uint high = groups;
        while (low < high) {
            uint middle = low + (high - low) / 2;
            int current = checked(groupOffset + (int)middle * 12);
            uint start = ReadUInt32(_data, current);
            uint end = ReadUInt32(_data, current + 4);
            if (code < start) {
                high = middle;
                continue;
            }
            if (code > end) {
                low = middle + 1;
                continue;
            }
            ulong glyph = (ulong)ReadUInt32(_data, current + 8) + code - start;
            return glyph < _numGlyphs ? checked((ushort)glyph) : (ushort)0;
        }

        return 0;
    }

    private ushort ValidateMappedGlyph(ushort glyph) => glyph > 0 && glyph < _numGlyphs ? glyph : (ushort)0;

    private int BaseAdvanceWidth(ushort glyph) => glyph < _numHMetrics
            ? ReadUInt16(_data, _hmtx + glyph * 4)
            : ReadUInt16(_data, _hmtx + (_numHMetrics - 1) * 4);

    private int AdvanceWidth(ushort glyph) => AdvanceWidth(glyph, null, CancellationToken.None);

    private int Kerning(ushort left, ushort right, int leftScalar, int rightScalar) =>
        _kerning.Adjustment(left, right, leftScalar, rightScalar);

    private int AdvanceWidth(
        ushort glyph,
        OfficeTrueTypeVariations.WorkBudget? workBudget,
        CancellationToken cancellationToken) {
        int advance = BaseAdvanceWidth(glyph);
        return checked(advance + VariationAdvanceWidthDelta(glyph, advance, workBudget, cancellationToken));
    }

    // Counts every listed component and every glyph it leads to while one outline is read.
    private const int MaximumComponentVisits = 131072;

    private List<List<OfficePoint>> ReadGlyphContours(
        ushort glyph,
        FontTransform transform,
        int depth,
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget,
        int maximumPointCount,
        ref int expandedPointCount,
        CancellationToken cancellationToken,
        List<OfficePoint>? attachmentPoints) {
        int componentVisits = 0;
        var contours = new List<List<OfficePoint>>();
        ReadGlyphContoursCore(contours, glyph, transform, depth, variationWorkBudget, maximumPointCount,
            ref expandedPointCount, ref componentVisits, cancellationToken, attachmentPoints);
        return contours;
    }

    /// <summary>Appends the outline of one glyph of a run.</summary>
    private void AppendGlyphContours(
        List<List<OfficePoint>> contours,
        ushort glyph,
        FontTransform transform,
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget,
        int maximumPointCount,
        ref int expandedPointCount,
        CancellationToken cancellationToken) {
        int componentVisits = 0;
        ReadGlyphContoursCore(contours, glyph, transform, 0, variationWorkBudget, maximumPointCount,
            ref expandedPointCount, ref componentVisits, cancellationToken, attachmentPoints: null);
    }

    private void ReadGlyphContoursCore(
        List<List<OfficePoint>> contours,
        ushort glyph,
        FontTransform transform,
        int depth,
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget,
        int maximumPointCount,
        ref int expandedPointCount,
        ref int componentVisits,
        CancellationToken cancellationToken,
        List<OfficePoint>? attachmentPoints,
        bool keepCurves = false) {
        cancellationToken.ThrowIfCancellationRequested();
        // Empty glyphs do not consume the point budget, but can expand exponentially
        // when repeatedly referenced by nested composite glyphs.
        if (++componentVisits > MaximumComponentVisits)
            throw OfficeFontOutlineLimit.Exceeded(maximumPointCount);
        if (glyph >= _numGlyphs || depth > 8) return;
        var glyphStart = GlyphOffset(glyph);
        var glyphEnd = GlyphOffset((ushort)(glyph + 1));
        if (glyphStart >= glyphEnd) return;
        var offset = _glyf + glyphStart;
        if (offset + 10 > _data.Length) return;
        var contourCount = ReadInt16(_data, offset);
        if (contourCount < 0) {
            ReadCompositeGlyphContours(
                glyph,
                offset,
                transform,
                depth,
                contours,
                variationWorkBudget,
                maximumPointCount,
                ref expandedPointCount,
                ref componentVisits,
                cancellationToken,
                attachmentPoints,
                keepCurves);
            return;
        }

        if (contourCount <= 0) return;
        // A damaged glyph (truncated data, contour ends out of order) has no drawable outline.
        if (offset + 12 + contourCount * 2 > _data.Length) return;

        SimpleGlyphOutline? cached = _variations == null ? GetCachedSimpleGlyph(glyph) : null;
        ushort[] endPts;
        if (cached != null) endPts = cached.EndPoints;
        else {
            endPts = new ushort[contourCount];
            for (var i = 0; i < contourCount; i++) {
                endPts[i] = ReadUInt16(_data, offset + 10 + i * 2);
                if (i > 0 && endPts[i] <= endPts[i - 1]) return;
            }
        }
        var rawPointCount = endPts[contourCount - 1] + 1;
        if (rawPointCount > maximumPointCount - expandedPointCount) {
            throw OfficeFontOutlineLimit.Exceeded(maximumPointCount);
        }
        if (cached != null) {
            AddSimpleGlyphContours(cached.EndPoints, cached.OnCurve, cached.Xs, cached.Ys, transform, contours,
                ref expandedPointCount, maximumPointCount, attachmentPoints, keepCurves);
            return;
        }
        var instructionLengthOffset = offset + 10 + contourCount * 2;
        var instructionLength = ReadUInt16(_data, instructionLengthOffset);
        var p = instructionLengthOffset + 2 + instructionLength;
        var flags = new byte[rawPointCount];
        for (var i = 0; i < rawPointCount; i++) {
            if (p >= _data.Length) return;
            var flag = _data[p++];
            flags[i] = flag;
            if ((flag & 8) == 0) continue;
            if (p >= _data.Length) return;
            var repeat = _data[p++];
            for (var r = 0; r < repeat && i + 1 < rawPointCount; r++) flags[++i] = flag;
        }

        var xs = new short[rawPointCount];
        var ys = new short[rawPointCount];
        if (!TryDecodeCoordinates(_data, flags, xs, ref p, true) ||
            !TryDecodeCoordinates(_data, flags, ys, ref p, false)) return;
        double[] variedXs;
        double[] variedYs;
        if (_variations != null) {
            variedXs = new double[rawPointCount];
            variedYs = new double[rawPointCount];
            for (int index = 0; index < rawPointCount; index++) {
                variedXs[index] = xs[index];
                variedYs[index] = ys[index];
            }
            _variations.ApplySimpleGlyph(
                glyph,
                variedXs,
                variedYs,
                endPts,
                variationWorkBudget ?? _variations.CreateWorkBudget(),
                cancellationToken);
        } else {
            variedXs = new double[rawPointCount];
            variedYs = new double[rawPointCount];
            for (int index = 0; index < rawPointCount; index++) {
                variedXs[index] = xs[index];
                variedYs[index] = ys[index];
            }
        }

        var onCurve = new bool[rawPointCount];
        for (int index = 0; index < rawPointCount; index++) onCurve[index] = (flags[index] & 1) != 0;
        if (_variations == null) CacheSimpleGlyph(glyph, new SimpleGlyphOutline(endPts, onCurve, variedXs, variedYs));
        AddSimpleGlyphContours(endPts, onCurve, variedXs, variedYs, transform, contours,
            ref expandedPointCount, maximumPointCount, attachmentPoints, keepCurves);
    }

    private static void AddSimpleGlyphContours(ushort[] endPts, bool[] onCurve, double[] xs, double[] ys, FontTransform transform,
        List<List<OfficePoint>> contours, ref int expandedPointCount, int maximumPointCount, List<OfficePoint>? attachmentPoints, bool keepCurves) {
        int rawPointCount = endPts[endPts.Length - 1] + 1;
        if (attachmentPoints != null) {
            for (var index = 0; index < rawPointCount; index++) {
                attachmentPoints.Add(transform.Apply(xs[index], ys[index]));
            }
        }

        // One scratch list per thread holds the placed points of the contour being flattened.
        List<GlyphPoint> points = t_contourPoints ?? new List<GlyphPoint>();
        t_contourPoints = null;
        var start = 0;
        for (var c = 0; c < endPts.Length; c++) {
            var end = endPts[c];
            points.Clear();
            for (var i = start; i <= end; i++) {
                var point = transform.Apply(xs[i], ys[i]);
                points.Add(new GlyphPoint(point.X, point.Y, onCurve[i]));
            }

            if (keepCurves) AddCurveContour(points, contours, ref expandedPointCount, maximumPointCount);
            else AddFlattenedContour(points, contours, ref expandedPointCount, maximumPointCount);
            start = end + 1;
        }
        if (points.Capacity <= MaximumRetainedContourPoints) t_contourPoints = points;
    }

    private const int MaximumRetainedContourPoints = 4096;
    private const int MaximumCachedSimpleGlyphs = 4096;
    // About 17 MB of decoded coordinates per font; outlines beyond it are decoded on each use.
    private const int MaximumCachedSimpleGlyphPoints = 1 << 20;
    [ThreadStatic] private static List<GlyphPoint>? t_contourPoints;
    private readonly object _simpleGlyphSync = new();
    private Dictionary<ushort, SimpleGlyphOutline>? _simpleGlyphs;
    private int _cachedSimpleGlyphPoints;

    // Decoded outlines depend only on the font program, so repeated glyphs skip the glyf
    // decoding. Variable fonts apply instance deltas and are decoded every time.
    private SimpleGlyphOutline? GetCachedSimpleGlyph(ushort glyph) {
        lock (_simpleGlyphSync) {
            return _simpleGlyphs != null && _simpleGlyphs.TryGetValue(glyph, out SimpleGlyphOutline? outline) ? outline : null;
        }
    }

    private void CacheSimpleGlyph(ushort glyph, SimpleGlyphOutline outline) {
        lock (_simpleGlyphSync) {
            _simpleGlyphs ??= new Dictionary<ushort, SimpleGlyphOutline>();
            int points = outline.Xs.Length;
            if (_simpleGlyphs.Count >= MaximumCachedSimpleGlyphs ||
                points > MaximumCachedSimpleGlyphPoints - _cachedSimpleGlyphPoints ||
                _simpleGlyphs.ContainsKey(glyph)) return;
            _simpleGlyphs.Add(glyph, outline);
            _cachedSimpleGlyphPoints += points;
        }
    }

    private sealed class SimpleGlyphOutline {
        internal SimpleGlyphOutline(ushort[] endPoints, bool[] onCurve, double[] xs, double[] ys) {
            EndPoints = endPoints; OnCurve = onCurve; Xs = xs; Ys = ys;
        }
        internal ushort[] EndPoints { get; }
        internal bool[] OnCurve { get; }
        internal double[] Xs { get; }
        internal double[] Ys { get; }
    }

    private void ReadCompositeGlyphContours(
        ushort glyph,
        int glyphOffset,
        FontTransform transform,
        int depth,
        List<List<OfficePoint>> contours,
        OfficeTrueTypeVariations.WorkBudget? variationWorkBudget,
        int maximumPointCount,
        ref int expandedPointCount,
        ref int componentVisits,
        CancellationToken cancellationToken,
        List<OfficePoint>? attachmentPoints,
        bool keepCurves) {
        const ushort argWords = 1;
        const ushort argsAreXy = 2;
        const ushort haveScale = 8;
        const ushort moreComponents = 32;
        const ushort haveXyScale = 64;
        const ushort haveTwoByTwo = 128;

        var p = glyphOffset + 10;
        ushort flags;
        // A nested composite glyph finds the thread's list taken and uses its own; a damaged glyph just drops it.
        List<GlyphComponent> components = _spareComponents ?? new List<GlyphComponent>();
        _spareComponents = null;
        components.Clear();
        do {
            cancellationToken.ThrowIfCancellationRequested();
            // A list that turns out damaged draws nothing, but another composite glyph can name it thousands of times.
            if (++componentVisits > MaximumComponentVisits) throw OfficeFontOutlineLimit.Exceeded(maximumPointCount);
            if (p + 4 > _data.Length) return;
            flags = ReadUInt16(_data, p);
            if (OfficeOpenTypeCompositeGlyph.HasConflictingTransformFlags(flags) ||
                OfficeOpenTypeCompositeGlyph.HasConflictingOffsetFlags(flags)) return;
            var componentGlyph = ReadUInt16(_data, p + 2);
            p += 4;
            int arg1;
            int arg2;
            if ((flags & argWords) != 0) {
                if (p + 4 > _data.Length) return;
                if ((flags & argsAreXy) != 0) {
                    arg1 = ReadInt16(_data, p);
                    arg2 = ReadInt16(_data, p + 2);
                } else {
                    arg1 = ReadUInt16(_data, p);
                    arg2 = ReadUInt16(_data, p + 2);
                }
                p += 4;
            } else {
                if (p + 2 > _data.Length) return;
                if ((flags & argsAreXy) != 0) {
                    arg1 = (sbyte)_data[p];
                    arg2 = (sbyte)_data[p + 1];
                } else {
                    arg1 = _data[p];
                    arg2 = _data[p + 1];
                }
                p += 2;
            }

            var dx = (flags & argsAreXy) != 0 ? arg1 : 0;
            var dy = (flags & argsAreXy) != 0 ? arg2 : 0;
            int parentPointIndex = (flags & argsAreXy) == 0 ? arg1 : -1;
            int componentPointIndex = (flags & argsAreXy) == 0 ? arg2 : -1;
            var a = 1.0;
            var b = 0.0;
            var c = 0.0;
            var d = 1.0;
            if ((flags & haveScale) != 0) {
                if (p + 2 > _data.Length) return;
                a = d = ReadF2Dot14(_data, p);
                p += 2;
            } else if ((flags & haveXyScale) != 0) {
                if (p + 4 > _data.Length) return;
                a = ReadF2Dot14(_data, p);
                d = ReadF2Dot14(_data, p + 2);
                p += 4;
            } else if ((flags & haveTwoByTwo) != 0) {
                if (p + 8 > _data.Length) return;
                a = ReadF2Dot14(_data, p);
                // Stored as xscale, scale01, scale10, yscale: scale01 adds x to y, scale10 adds y to x.
                c = ReadF2Dot14(_data, p + 2);
                b = ReadF2Dot14(_data, p + 4);
                d = ReadF2Dot14(_data, p + 6);
                p += 8;
            }

            components.Add(new GlyphComponent(
                componentGlyph,
                a,
                b,
                c,
                d,
                dx,
                dy,
                flags,
                (flags & argsAreXy) != 0,
                parentPointIndex,
                componentPointIndex));
        } while ((flags & moreComponents) != 0);

        if (_variations != null && components.Count > 0) {
            var xs = new double[components.Count];
            var ys = new double[components.Count];
            for (int index = 0; index < components.Count; index++) {
                xs[index] = components[index].Dx;
                ys[index] = components[index].Dy;
            }
            _variations.ApplyCompositeGlyph(
                glyph,
                xs,
                ys,
                variationWorkBudget ?? _variations.CreateWorkBudget(),
                cancellationToken);
            for (int index = 0; index < components.Count; index++) {
                components[index] = components[index].WithOffset(xs[index], ys[index]);
            }
        }

        // The unflattened points matter only to a component placed by point numbers, here or in the enclosing glyph.
        bool needsPoints = attachmentPoints != null;
        for (int index = 0; index < components.Count && !needsPoints; index++) needsPoints = !components[index].UsesXyOffsets;
        int compositeStart = contours.Count;
        List<OfficePoint>? compositePoints = needsPoints ? new List<OfficePoint>() : null;
        foreach (GlyphComponent component in components) {
            List<OfficePoint>? componentPoints = needsPoints ? new List<OfficePoint>() : null;
            int componentStart = contours.Count;
            ReadGlyphContoursCore(
                contours,
                component.Glyph,
                transform.Compose(component.A, component.B, component.C, component.D, 0, 0),
                depth + 1,
                variationWorkBudget,
                maximumPointCount,
                ref expandedPointCount,
                ref componentVisits,
                cancellationToken,
                componentPoints,
                keepCurves);

            OfficePoint translation;
            if (component.UsesXyOffsets) {
                OfficePoint offset = OfficeOpenTypeCompositeGlyph.ResolveXyOffset(
                    component.Flags,
                    component.A,
                    component.B,
                    component.C,
                    component.D,
                    component.Dx,
                    component.Dy);
                translation = transform.ApplyVector(offset.X, offset.Y);
            } else {
                if (!OfficeOpenTypeCompositeGlyph.TryResolvePointAttachment(
                    compositePoints!,
                    component.ParentPointIndex,
                    componentPoints!,
                    component.ComponentPointIndex,
                    out translation)) {
                    contours.RemoveRange(compositeStart, contours.Count - compositeStart);
                    return;
                }

                OfficePoint variationTranslation = transform.ApplyVector(component.Dx, component.Dy);
                translation = OfficeOpenTypeCompositeGlyph.ApplyComponentVariation(translation, variationTranslation);
            }

            for (int index = componentStart; index < contours.Count; index++) TranslatePoints(contours[index], translation);
            if (componentPoints != null) {
                TranslatePoints(componentPoints, translation);
                compositePoints!.AddRange(componentPoints);
            }
        }

        attachmentPoints?.AddRange(compositePoints!);
        _spareComponents = components;
    }

    [ThreadStatic] private static List<GlyphComponent>? _spareComponents;

    private static void TranslatePoints(List<OfficePoint> points, OfficePoint translation) {
        for (int index = 0; index < points.Count; index++) {
            OfficePoint point = points[index];
            points[index] = new OfficePoint(point.X + translation.X, point.Y + translation.Y);
        }
    }

    // An entry outside the loca table or pointing past the font data reads as offset 0, so a damaged
    // location table yields empty glyphs rather than reads past the font.
    private int GlyphOffset(ushort glyph) {
        if (_indexToLocFormat == 0) {
            int shortEntry = _loca + glyph * 2;
            return InBounds(shortEntry, 2) ? ReadUInt16(_data, shortEntry) * 2 : 0;
        }
        int longEntry = _loca + glyph * 4;
        return InBounds(longEntry, 4) && TryCheckedOffset(_data, ReadUInt32(_data, longEntry), out int offset) ? offset : 0;
    }

    private static bool TryDecodeCoordinates(byte[] data, byte[] flags, short[] values, ref int p, bool xAxis) {
        var shortFlag = xAxis ? 2 : 4;
        var sameOrPositiveFlag = xAxis ? 16 : 32;
        var current = 0;
        for (var i = 0; i < flags.Length; i++) {
            var flag = flags[i];
            int delta;
            if ((flag & shortFlag) != 0) {
                if (p >= data.Length) return false;
                delta = data[p++];
                if ((flag & sameOrPositiveFlag) == 0) delta = -delta;
            } else if ((flag & sameOrPositiveFlag) != 0) {
                delta = 0;
            } else {
                if (p + 2 > data.Length) return false;
                delta = ReadInt16(data, p);
                p += 2;
            }

            current += delta;
            values[i] = (short)current;
        }
        return true;
    }

    private static void AddFlattenedContour(
        List<GlyphPoint> source,
        List<List<OfficePoint>> contours,
        ref int expandedPointCount,
        int maximumPointCount) {
        if (source.Count == 0) return;
        // Flattened curves have an unknown point count, so they grow in a reused buffer and are kept at their exact size.
        // The buffer goes back only after a completed contour of ordinary size, so a rejected outline leaves nothing behind.
        List<OfficePoint> result = t_flattenedContour ?? new List<OfficePoint>(256);
        t_flattenedContour = null;
        result.Clear();
        var last = source[source.Count - 1];
        var first = source[0];
        var current = first.OnCurve ? first : last.OnCurve ? last : Mid(last, first);
        AddBoundedOutlinePoint(result, current.Point, ref expandedPointCount, maximumPointCount);
        var index = first.OnCurve ? 1 : 0;

        while (index < source.Count) {
            var point = source[index % source.Count];
            if (point.OnCurve) {
                AddBoundedOutlinePoint(result, point.Point, ref expandedPointCount, maximumPointCount);
                current = point;
                index++;
                continue;
            }

            var next = source[(index + 1) % source.Count];
            var end = next.OnCurve ? next : Mid(point, next);
            FlattenQuadratic(current, point, end, result, ref expandedPointCount, maximumPointCount);
            current = end;
            index += next.OnCurve ? 2 : 1;
        }

        if (result.Count >= 3) {
            List<OfficePoint> contour = OfficeContourPool.Rent(result.Count);
            contour.AddRange(result);
            contours.Add(contour);
        }
        if (result.Capacity <= MaximumRetainedContourPoints) t_flattenedContour = result;
    }

    [ThreadStatic]
    private static List<OfficePoint>? t_flattenedContour;

    private static void FlattenQuadratic(
        GlyphPoint start,
        GlyphPoint control,
        GlyphPoint end,
        List<OfficePoint> output,
        ref int expandedPointCount,
        int maximumPointCount) {
        // Simple and composite glyph control points already carry the output transform.
        // Flatten in those coordinates so small text and enlarged outlines share a pixel tolerance.
        var steps = OfficeCurveFlattening.QuadraticSegments(new OfficePoint(start.X, start.Y),
            new OfficePoint(control.X, control.Y), new OfficePoint(end.X, end.Y), 1D);
        for (var i = 1; i <= steps; i++) {
            var t = i / (double)steps;
            var mt = 1 - t;
            AddBoundedOutlinePoint(
                output,
                new OfficePoint(mt * mt * start.X + 2 * mt * t * control.X + t * t * end.X, mt * mt * start.Y + 2 * mt * t * control.Y + t * t * end.Y),
                ref expandedPointCount,
                maximumPointCount);
        }
    }

    private static void AddBoundedOutlinePoint(
        ICollection<OfficePoint> target,
        OfficePoint point,
        ref int expandedPointCount,
        int maximumPointCount) {
        if (expandedPointCount >= maximumPointCount) {
            throw OfficeFontOutlineLimit.Exceeded(maximumPointCount);
        }
        expandedPointCount++;
        target.Add(point);
    }

    private static GlyphPoint Mid(GlyphPoint left, GlyphPoint right) => new((left.X + right.X) / 2.0, (left.Y + right.Y) / 2.0, true);

    private static FontFamilyResolution ResolveFontFamily(string? fontFamily) {
        if (string.IsNullOrEmpty(fontFamily)) {
            OfficeTrueTypeFont? defaultFont = LoadDefaultOrNull();
            return new FontFamilyResolution(defaultFont, defaultFont?.SourcePath);
        }

        foreach (string family in ExpandFontFamilyFallbacks(fontFamily!)) {
            foreach (FontFamilyResolution resolved in OrderedNumericFamily(family, OfficeFontFaceDescriptor.Regular)) {
                if (resolved.Font!.HasGlyphs("OfficeIMO 0123456789")) return resolved;
            }
        }

        return new FontFamilyResolution(null, null);
    }

    private static string NormalizeFontFamilyCacheKey(string? fontFamily) {
        if (string.IsNullOrEmpty(fontFamily)) {
            return "__default";
        }

        var builder = new StringBuilder();
        foreach (string family in ExpandFontFamilyFallbacks(fontFamily!)) {
            if (builder.Length > 0) {
                builder.Append('|');
            }

            builder.Append(family);
        }

        return builder.Length == 0 ? "__empty" : builder.ToString();
    }

    private static IEnumerable<string> ExpandFontFamilyFallbacks(string fontFamily) {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        int emitted = 0;
        foreach (string family in OfficeFontFamilyParser.Parse(fontFamily)) {
            foreach (string expanded in ExpandGenericFontFamily(family)) {
                if (seen.Add(expanded)) {
                    yield return expanded;
                    emitted++;
                    if (emitted >= OfficeFontFamilyParser.DefaultMaximumCandidates) yield break;
                }
            }
        }
    }

    private static IEnumerable<string> ExpandGenericFontFamily(string family) {
        family = OfficeFontFaceCollection.GetInstalledFamilyName(family);
        if (OfficeSystemFontFamilyAliases.IsSystemUi(family) || OfficeSystemFontFamilyAliases.IsMath(family)) {
            foreach (string candidate in OfficeSystemFontFamilyAliases.Expand(family)) yield return candidate;
            yield break;
        }
        string key = NormalizeFontFamilyKey(family);
        string[]? cjk = CjkSubstituteFamilies(key);
        if (cjk != null) {
            yield return family;
            foreach (string candidate in cjk) yield return candidate;
            yield break;
        }
        if (key == "sansserif" || key == "sans") {
            yield return "Aptos";
            yield return "Calibri";
            yield return "Arial";
            yield return "Segoe UI";
            yield return "Liberation Sans";
            yield return "DejaVu Sans";
            yield break;
        }

        if (key == "serif") {
            yield return "Times New Roman";
            yield return "Georgia";
            yield return "Liberation Serif";
            yield return "DejaVu Serif";
            yield break;
        }

        // PDF standard fonts are drawn with their installed or metric-compatible substitutes.
        if (key == "helvetica") {
            yield return family;
            yield return "Arial";
            yield return "Liberation Sans";
            yield break;
        }

        if (key == "times" || key == "timesroman") {
            yield return family;
            yield return "Times New Roman";
            yield return "Liberation Serif";
            yield break;
        }

        if (key == "courier") {
            yield return family;
            yield return "Courier New";
            yield return "Liberation Mono";
            yield break;
        }

        if (key == "monospace" || key == "mono") {
            yield return "Consolas";
            yield return "Courier New";
            yield return "Liberation Mono";
            yield return "DejaVu Sans Mono";
            yield break;
        }

        yield return family;
    }

    internal static IEnumerable<string> CandidateFamilyPaths(string family, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        string key = NormalizeFontFamilyKey(family);
        foreach (string path in CandidateKnownFamilyPaths(key)) {
            yield return path;
        }

        foreach (string path in CandidateFontDirectoryPaths(key, cancellationToken)) {
            yield return path;
        }
    }

    // Office can add cloud fonts while a process runs, so the paths are looked up again as often as its font catalog.
    private static readonly long FamilyPathsLifetime = 60 * System.Diagnostics.Stopwatch.Frequency;
    private static readonly Dictionary<string, (long Created, string[] Paths)> FamilyPaths = new(StringComparer.Ordinal);

    /// <summary>The first distinct candidate paths, kept for a short time because finding them lists every font folder.</summary>
    internal static IReadOnlyList<string> RecentCandidateFamilyPaths(string family, CancellationToken cancellationToken = default) {
        string key = NormalizeFontFamilyKey(family);
        long now = System.Diagnostics.Stopwatch.GetTimestamp();
        lock (FontCacheLock) {
            if (FamilyPaths.TryGetValue(key, out var recent) && now - recent.Created <= FamilyPathsLifetime) return recent.Paths;
        }
        string[] paths = CandidateFamilyPaths(family, cancellationToken).Distinct(StringComparer.Ordinal).ToArray();
        if (paths.Length > OfficeFontFaceCollection.MaximumInstalledCffCandidates) {
            // Relatives with longer file names must not push the family's own files past the limit.
            paths = paths.OrderBy(path => OfficeFontNameMetadata.ReadFamilyKeys(path, cancellationToken, ownNameOnly: true).Contains(key) ? 0 : 1)
                .Take(OfficeFontFaceCollection.MaximumInstalledCffCandidates).ToArray();
        }
        lock (FontCacheLock) {
            if (FamilyPaths.Count >= MaxFontCacheEntries) FamilyPaths.Clear();
            FamilyPaths[key] = (now, paths);
        }
        return paths;
    }

    private static IEnumerable<string> CandidateKnownFamilyPaths(string key) {
        foreach (string path in CandidateCjkFamilyPaths(key)) yield return path;
        if (key == "sfns") yield return "/System/Library/Fonts/SFNS.ttf";
        string windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
        if (!string.IsNullOrEmpty(windows)) {
            string fonts = Path.Combine(windows, "Fonts");
            if (key == "cambria" || key == "cambriamath") {
                yield return Path.Combine(fonts, "cambria.ttc");
            }
            if (key == "aptos") {
                yield return Path.Combine(fonts, "aptos.ttf");
            } else if (key == "aptosdisplay") {
                yield return Path.Combine(fonts, "aptosdisplay.ttf");
            } else if (key == "aptosnarrow") {
                yield return Path.Combine(fonts, "aptosnarrow.ttf");
            } else if (key == "calibri") {
                yield return Path.Combine(fonts, "calibri.ttf");
            } else if (key == "arial") {
                yield return Path.Combine(fonts, "arial.ttf");
            } else if (key == "timesnewroman") {
                yield return Path.Combine(fonts, "times.ttf");
            } else if (key == "couriernew") {
                yield return Path.Combine(fonts, "cour.ttf");
            } else if (key == "segoeui") {
                yield return Path.Combine(fonts, "segoeui.ttf");
            } else if (key == "consolas") {
                yield return Path.Combine(fonts, "consola.ttf");
            } else if (key == "tahoma") {
                yield return Path.Combine(fonts, "tahoma.ttf");
            } else if (key == "verdana") {
                yield return Path.Combine(fonts, "verdana.ttf");
            } else if (key == "georgia") {
                yield return Path.Combine(fonts, "georgia.ttf");
            } else if (key == "trebuchetms") {
                yield return Path.Combine(fonts, "trebuc.ttf");
            } else if (key == "nirmalaui") {
                // Newer releases of Windows keep every weight in one collection.
                yield return Path.Combine(fonts, "Nirmala.ttc");
            }
        }

        if (key == "arial") {
            yield return "/Library/Fonts/Arial.ttf";
            yield return "/System/Library/Fonts/Supplemental/Arial.ttf";
        } else if (key == "helvetica" || key == "helveticaneue") {
            yield return "/System/Library/Fonts/Helvetica.ttc";
            yield return "/System/Library/Fonts/HelveticaNeue.ttc";
        } else if (key == "timesnewroman") {
            yield return "/Library/Fonts/Times New Roman.ttf";
            yield return "/System/Library/Fonts/Supplemental/Times New Roman.ttf";
        } else if (key == "couriernew") {
            yield return "/Library/Fonts/Courier New.ttf";
            yield return "/System/Library/Fonts/Supplemental/Courier New.ttf";
        } else if (key == "dejavusans") {
            yield return "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf";
            yield return "/usr/share/fonts/dejavu/DejaVuSans.ttf";
        } else if (key == "dejavuserif") {
            yield return "/usr/share/fonts/truetype/dejavu/DejaVuSerif.ttf";
            yield return "/usr/share/fonts/dejavu/DejaVuSerif.ttf";
        } else if (key == "dejavusansmono") {
            yield return "/usr/share/fonts/truetype/dejavu/DejaVuSansMono.ttf";
            yield return "/usr/share/fonts/dejavu/DejaVuSansMono.ttf";
        } else if (key == "liberationsans") {
            yield return "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf";
            yield return "/usr/share/fonts/liberation/LiberationSans-Regular.ttf";
        } else if (key == "liberationserif") {
            yield return "/usr/share/fonts/truetype/liberation2/LiberationSerif-Regular.ttf";
            yield return "/usr/share/fonts/liberation/LiberationSerif-Regular.ttf";
        } else if (key == "liberationmono") {
            yield return "/usr/share/fonts/truetype/liberation2/LiberationMono-Regular.ttf";
            yield return "/usr/share/fonts/liberation/LiberationMono-Regular.ttf";
        }
    }

    private static IEnumerable<string> CandidateFontDirectoryPaths(string key, CancellationToken cancellationToken = default) {
        foreach (string directory in CandidateFontDirectories(cancellationToken)) {
            cancellationToken.ThrowIfCancellationRequested();
            if (!Directory.Exists(directory)) {
                continue;
            }

            foreach (string path in SafeEnumerateFontFiles(directory)) {
                cancellationToken.ThrowIfCancellationRequested();
                string fileKey = NormalizeFontFamilyKey(Path.GetFileNameWithoutExtension(path));
                string fileHint = key == "calibrilight" ? "calibri" : key;
                if (fileKey == key || fileKey.StartsWith(fileHint, StringComparison.OrdinalIgnoreCase) || fileKey.Contains(key)) {
                    yield return path;
                }
            }
        }
        foreach (string path in OfficeCloudFontFiles.GetFamilyFiles(key, cancellationToken)) yield return path;
    }

    private static string NormalizeFontFamilyKey(string family) {
        var builder = new StringBuilder(family.Length);
        for (int i = 0; i < family.Length; i++) {
            char value = family[i];
            if (char.IsLetterOrDigit(value)) {
                builder.Append(char.ToLowerInvariant(value));
            }
        }

        return builder.ToString();
    }

    private static IEnumerable<string> CandidatePaths() {
        // Prefer a conventional embeddable TrueType face on macOS. The variable SF system
        // faces are useful for measurement but cannot satisfy every PDF font-program route.
        yield return "/System/Library/Fonts/Supplemental/Arial.ttf";
        yield return "/Library/Fonts/Arial.ttf";
        yield return "/System/Library/Fonts/SFNS.ttf";
        yield return "/System/Library/Fonts/SFCompact.ttf";
        yield return "/System/Library/Fonts/HelveticaNeue.ttc";
        yield return "/System/Library/Fonts/Geneva.ttf";
        if (IsIos) {
            foreach (string path in NestedDefaultFontPaths(AppleSystemFonts)) yield return path;
        }
        yield return "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf";
        yield return "/usr/share/fonts/truetype/liberation2/LiberationSans-Regular.ttf";
        var windows = Environment.GetFolderPath(Environment.SpecialFolder.Windows);
        if (!string.IsNullOrEmpty(windows)) {
            yield return Path.Combine(windows, "Fonts", "arial.ttf");
            yield return Path.Combine(windows, "Fonts", "segoeui.ttf");
        }
    }

    private static ushort ReadUInt16(byte[] data, int offset) => (ushort)((data[offset] << 8) | data[offset + 1]);
    private static short ReadInt16(byte[] data, int offset) => (short)ReadUInt16(data, offset);
    private static double ReadF2Dot14(byte[] data, int offset) => ReadInt16(data, offset) / 16384.0;
    private static uint ReadUInt32(byte[] data, int offset) => ((uint)data[offset] << 24) | ((uint)data[offset + 1] << 16) | ((uint)data[offset + 2] << 8) | data[offset + 3];
    private bool InBounds(int offset, int length) => offset >= 0 && length >= 0 && offset <= _data.Length - length;
    private static int CheckedOffset(byte[] data, uint offset) {
        if (offset > int.MaxValue || offset >= data.Length) throw new ArgumentOutOfRangeException(nameof(offset));
        return (int)offset;
    }

    private static bool TryCheckedOffset(byte[] data, uint offset, out int checkedOffset) {
        if (offset > int.MaxValue || offset >= data.Length) {
            checkedOffset = 0;
            return false;
        }

        checkedOffset = (int)offset;
        return true;
    }

    private static string? FullPathOrNull(string? path) {
        if (string.IsNullOrWhiteSpace(path)) return null;
        try {
            return Path.GetFullPath(path);
        } catch (ArgumentException) {
        } catch (NotSupportedException) {
        }

        return path;
    }

    private readonly struct FontFamilyResolution {
        public FontFamilyResolution(OfficeTrueTypeFont? font, string? path) {
            Font = font;
            Path = path;
        }

        public OfficeTrueTypeFont? Font { get; }

        public string? Path { get; }
    }

    private readonly struct FontTransform {
        public FontTransform(double xx, double xy, double yx, double yy, double dx, double dy) {
            Xx = xx;
            Xy = xy;
            Yx = yx;
            Yy = yy;
            Dx = dx;
            Dy = dy;
        }

        private double Xx { get; }
        private double Xy { get; }
        private double Yx { get; }
        private double Yy { get; }
        private double Dx { get; }
        private double Dy { get; }

        public OfficePoint Apply(double x, double y) => new(Dx + Xx * x + Xy * y, Dy + Yx * x + Yy * y);

        public OfficePoint ApplyVector(double x, double y) => new(Xx * x + Xy * y, Yx * x + Yy * y);

        public FontTransform Compose(double xx, double xy, double yx, double yy, double dx, double dy) {
            return new FontTransform(
                Xx * xx + Xy * yx,
                Xx * xy + Xy * yy,
                Yx * xx + Yy * yx,
                Yx * xy + Yy * yy,
                Dx + Xx * dx + Xy * dy,
                Dy + Yx * dx + Yy * dy);
        }
    }

    private readonly struct GlyphPoint {
        public GlyphPoint(double x, double y, bool onCurve) {
            X = x;
            Y = y;
            OnCurve = onCurve;
            Point = new OfficePoint(x, y);
        }

        public double X { get; }
        public double Y { get; }
        public bool OnCurve { get; }
        public OfficePoint Point { get; }
    }

    private readonly struct GlyphComponent {
        internal GlyphComponent(
            ushort glyph,
            double a,
            double b,
            double c,
            double d,
            double dx,
            double dy,
            ushort flags,
            bool usesXyOffsets,
            int parentPointIndex,
            int componentPointIndex) {
            Glyph = glyph;
            A = a;
            B = b;
            C = c;
            D = d;
            Dx = dx;
            Dy = dy;
            Flags = flags;
            UsesXyOffsets = usesXyOffsets;
            ParentPointIndex = parentPointIndex;
            ComponentPointIndex = componentPointIndex;
        }

        internal ushort Glyph { get; }
        internal double A { get; }
        internal double B { get; }
        internal double C { get; }
        internal double D { get; }
        internal double Dx { get; }
        internal double Dy { get; }
        internal ushort Flags { get; }
        internal bool UsesXyOffsets { get; }
        internal int ParentPointIndex { get; }
        internal int ComponentPointIndex { get; }
        internal GlyphComponent WithOffset(double dx, double dy) =>
            new(Glyph, A, B, C, D, dx, dy, Flags, UsesXyOffsets, ParentPointIndex, ComponentPointIndex);
    }
}
