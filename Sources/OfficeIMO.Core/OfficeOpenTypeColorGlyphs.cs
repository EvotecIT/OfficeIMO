using System.Collections.ObjectModel;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Drawing;

internal interface IOfficeColorFontProgram {
    bool HasColorGlyph(int glyphId);
    bool IsColorGlyphApproximated(int glyphId, CancellationToken cancellationToken = default);
    bool TryGetColorLayers(int glyphId, string? palette, OfficeColor foreground, out IReadOnlyList<OfficeColorGlyphLayer> layers);
}

internal readonly struct OfficeColorGlyphLayer {
    internal OfficeColorGlyphLayer(int glyphId, OfficeColor color, LayerTransform? transform = null, bool isForeground = false) {
        GlyphId = glyphId;
        Color = color;
        Transform = transform;
        IsForeground = isForeground;
    }

    internal int GlyphId { get; }
    internal OfficeColor Color { get; }

    /// <summary>Whether the layer paints with the text color (CPAL entry 0xFFFF) rather than a palette color.</summary>
    internal bool IsForeground { get; }

    /// <summary>Font-unit placement of this layer's outline; COLR v0 layers have none.</summary>
    internal LayerTransform? Transform { get; }
}

/// <summary>Bounded COLR v0/v1 and CPAL v0/v1 reader shared by raster and vector renderers.</summary>
internal sealed partial class OfficeOpenTypeColorGlyphs {
    private const int MaximumBaseGlyphs = 65535;
    private const int MaximumLayers = 262144;
    private const int MaximumExpandedLayers = 262144;
    private const int MaximumPalettes = 4096;
    // CPAL counts are 16-bit: Segoe UI Emoji uses tens of thousands of entries in one palette.
    // MaximumExpandedLayers still bounds the total palette storage.
    private const int MaximumPaletteEntries = ushort.MaxValue;

    private readonly IReadOnlyDictionary<int, LayerRecord[]> _layers;
    private readonly OfficeColor[][] _palettes;
    private readonly uint[] _paletteTypes;
    private readonly HashSet<int> _approximatedGlyphs;
    private readonly Dictionary<int, PaintNode[]> _graphs;
    private readonly OfficeOpenTypeReader _reader;
    private readonly int _colr, _colrEnd;

    private OfficeOpenTypeColorGlyphs(
        OfficeOpenTypeReader reader,
        int colr,
        int colrEnd,
        IReadOnlyDictionary<int, LayerRecord[]> layers,
        Dictionary<int, PaintNode[]> graphs,
        HashSet<int> approximatedGlyphs,
        OfficeColor[][] palettes,
        uint[] paletteTypes) {
        _reader = reader;
        _colr = colr;
        _colrEnd = colrEnd;
        _layers = layers;
        _graphs = graphs;
        _approximatedGlyphs = approximatedGlyphs;
        _palettes = palettes;
        _paletteTypes = paletteTypes;
    }

    // Several readers load the same font bytes for one document: shaping, measuring, glyph checks and PDF embedding.
    private static readonly ConditionalWeakTable<byte[], SharedTables> Shared = new();

    private sealed class SharedTables {
        internal SharedTables(OfficeOpenTypeReader reader) {
            Default = new Lazy<OfficeOpenTypeColorGlyphs?>(() => TryParse(reader, varies: false));
            Varied = new Lazy<OfficeOpenTypeColorGlyphs?>(() => TryParse(reader, varies: true));
        }

        internal Lazy<OfficeOpenTypeColorGlyphs?> Default { get; }
        internal Lazy<OfficeOpenTypeColorGlyphs?> Varied { get; }
    }

    /// <summary>The color glyphs of a font, read on first use and shared by every font loaded from the same bytes.</summary>
    internal static Lazy<OfficeOpenTypeColorGlyphs?> ReadLater(OfficeOpenTypeReader reader, bool varies) {
        SharedTables tables = Shared.GetValue(reader.Data, _ => new SharedTables(reader));
        return varies ? tables.Varied : tables.Default;
    }

    internal static OfficeOpenTypeColorGlyphs? TryParse(OfficeOpenTypeReader reader, bool varies) {
        ArgumentNullException.ThrowIfNull(reader);
        try {
            if (!reader.TryGetTable("COLR", out int colr, out int colrLength) || colrLength < 14 ||
                !reader.TryGetTable("CPAL", out int cpal, out int cpalLength) || cpalLength < 12) {
                return null;
            }

            int colrEnd = checked(colr + colrLength);
            int cpalEnd = checked(cpal + cpalLength);
            ushort colrVersion = reader.ReadUInt16(colr);
            if (colrVersion > 1) return null;

            int baseGlyphCount = reader.ReadUInt16(colr + 2);
            int baseRecords = Relative32(reader, colr, colr + 4, colr, colrEnd, 6);
            int layerRecords = Relative32(reader, colr, colr + 8, colr, colrEnd, 4);
            int layerCount = reader.ReadUInt16(colr + 12);
            if (baseGlyphCount > MaximumBaseGlyphs || layerCount > MaximumLayers) {
                throw new InvalidDataException("The COLR table exceeds the managed color-glyph limits.");
            }
            EnsureRange(baseRecords, checked(baseGlyphCount * 6), colr, colrEnd);
            EnsureRange(layerRecords, checked(layerCount * 4), colr, colrEnd);

            var layerMap = new Dictionary<int, LayerRecord[]>(baseGlyphCount);
            int previousBaseGlyph = -1;
            int expandedLayers = 0;
            for (int index = 0; index < baseGlyphCount; index++) {
                int record = baseRecords + index * 6;
                int glyphId = reader.ReadUInt16(record);
                int firstLayer = reader.ReadUInt16(record + 2);
                int glyphLayerCount = reader.ReadUInt16(record + 4);
                if (glyphId <= previousBaseGlyph || glyphId >= reader.GlyphCount ||
                    glyphLayerCount <= 0 || firstLayer > layerCount - glyphLayerCount) {
                    throw new InvalidDataException("The COLR base-glyph records are invalid.");
                }
                if (glyphLayerCount > MaximumExpandedLayers - expandedLayers) {
                    throw new InvalidDataException("The COLR layer expansion exceeds the managed color-glyph limit.");
                }
                expandedLayers += glyphLayerCount;
                previousBaseGlyph = glyphId;
                var glyphLayers = new LayerRecord[glyphLayerCount];
                for (int layerIndex = 0; layerIndex < glyphLayerCount; layerIndex++) {
                    int layer = layerRecords + (firstLayer + layerIndex) * 4;
                    int layerGlyph = reader.ReadUInt16(layer);
                    int paletteEntry = reader.ReadUInt16(layer + 2);
                    if (layerGlyph <= 0 || layerGlyph >= reader.GlyphCount) {
                        throw new InvalidDataException("A COLR layer references an invalid glyph.");
                    }
                    glyphLayers[layerIndex] = new LayerRecord(layerGlyph, paletteEntry);
                }
                layerMap.Add(glyphId, glyphLayers);
            }
            var approximatedGlyphs = new HashSet<int>();
            var graphMap = new Dictionary<int, PaintNode[]>();
            if (colrVersion == 1) PaintGraph.Flatten(reader, colr, colrEnd, layerMap, graphMap, approximatedGlyphs, varies);

            ushort cpalVersion = reader.ReadUInt16(cpal);
            if (cpalVersion > 1) return null;
            int entriesPerPalette = reader.ReadUInt16(cpal + 2);
            int paletteCount = reader.ReadUInt16(cpal + 4);
            int colorRecordCount = reader.ReadUInt16(cpal + 6);
            int colorRecords = Relative32(reader, cpal, cpal + 8, cpal, cpalEnd, 4);
            if (entriesPerPalette <= 0 || entriesPerPalette > MaximumPaletteEntries ||
                paletteCount <= 0 || paletteCount > MaximumPalettes ||
                colorRecordCount <= 0 || colorRecordCount > MaximumLayers ||
                (long)entriesPerPalette * paletteCount > MaximumExpandedLayers) {
                throw new InvalidDataException("The CPAL table exceeds the managed palette limits.");
            }
            int paletteIndexes = cpal + 12;
            EnsureRange(paletteIndexes, checked(paletteCount * 2), cpal, cpalEnd);
            EnsureRange(colorRecords, checked(colorRecordCount * 4), cpal, cpalEnd);

            var palettes = new OfficeColor[paletteCount][];
            for (int paletteIndex = 0; paletteIndex < paletteCount; paletteIndex++) {
                int firstColor = reader.ReadUInt16(paletteIndexes + paletteIndex * 2);
                if (firstColor > colorRecordCount - entriesPerPalette) {
                    throw new InvalidDataException("A CPAL palette range is invalid.");
                }
                var colors = new OfficeColor[entriesPerPalette];
                for (int entry = 0; entry < entriesPerPalette; entry++) {
                    int color = colorRecords + (firstColor + entry) * 4;
                    colors[entry] = OfficeColor.FromRgba(
                        reader.Data[color + 2],
                        reader.Data[color + 1],
                        reader.Data[color],
                        reader.Data[color + 3]);
                }
                palettes[paletteIndex] = colors;
            }

            var paletteTypes = new uint[paletteCount];
            if (cpalVersion == 1) {
                int versionOneHeader = checked(paletteIndexes + paletteCount * 2);
                EnsureRange(versionOneHeader, 12, cpal, cpalEnd);
                uint typesRelative = reader.ReadUInt32(versionOneHeader);
                if (typesRelative != 0) {
                    if (typesRelative > int.MaxValue) throw new InvalidDataException("The CPAL palette-type offset is invalid.");
                    int types = checked(cpal + (int)typesRelative);
                    EnsureRange(types, checked(paletteCount * 4), cpal, cpalEnd);
                    for (int index = 0; index < paletteCount; index++) paletteTypes[index] = reader.ReadUInt32(types + index * 4);
                }
            }

            return new OfficeOpenTypeColorGlyphs(
                reader,
                colr,
                colrEnd,
                new ReadOnlyDictionary<int, LayerRecord[]>(layerMap),
                graphMap,
                approximatedGlyphs,
                palettes,
                paletteTypes);
        } catch (Exception exception) when (exception is InvalidDataException
                                            || exception is OverflowException
                                            || exception is ArgumentOutOfRangeException
                                            || exception is IndexOutOfRangeException) {
            return null;
        }
    }

    internal bool HasColorGlyph(int glyphId) => _layers.ContainsKey(glyphId) || _graphs.ContainsKey(glyphId);

    /// <summary>Whether a glyph needs gradients, nested clips or compositing, so it has a drawing instead of layers.</summary>
    internal bool HasPaintGraph(int glyphId) => _graphs.ContainsKey(glyphId);

    internal bool HasPaintGraphs => _graphs.Count > 0;

    internal bool IsApproximated(int glyphId) {
        lock (_approximatedGlyphs) if (_approximatedGlyphs.Contains(glyphId)) return true;
        return MixesTranslucentOperands(glyphId);
    }

    internal bool TryGetLayers(
        int glyphId,
        string? palette,
        OfficeColor foreground,
        out IReadOnlyList<OfficeColorGlyphLayer> layers,
        bool flattenGraph = false) {
        if (!_layers.TryGetValue(glyphId, out LayerRecord[]? records)) {
            if (flattenGraph) return TryFlattenGraph(glyphId, palette, foreground, out layers);
            layers = Array.Empty<OfficeColorGlyphLayer>();
            return false;
        }

        int paletteIndex = ResolvePaletteIndex(palette);
        OfficeColor[] colors = _palettes[paletteIndex];
        var resolved = new OfficeColorGlyphLayer[records.Length];
        for (int index = 0; index < records.Length; index++) {
            LayerRecord record = records[index];
            resolved[index] = new OfficeColorGlyphLayer(record.GlyphId, record.Color.Resolve(colors, foreground), record.Transform,
                record.Color.UsesForeground);
        }
        layers = Array.AsReadOnly(resolved);
        return true;
    }

    private int ResolvePaletteIndex(string? value) {
        string palette = string.IsNullOrWhiteSpace(value) ? "normal" : value!.Trim().ToLowerInvariant();
        const uint UsableWithLightBackground = 0x00000001;
        const uint UsableWithDarkBackground = 0x00000002;
        uint requestedType = palette == "light"
            ? UsableWithLightBackground
            : palette == "dark"
                ? UsableWithDarkBackground
                : 0;
        if (requestedType != 0) {
            for (int index = 0; index < _paletteTypes.Length; index++) {
                if ((_paletteTypes[index] & requestedType) != 0) return index;
            }
        }
        return 0;
    }

    private static int Relative32(
        OfficeOpenTypeReader reader,
        int origin,
        int offsetLocation,
        int start,
        int end,
        int minimumLength) {
        uint relative = reader.ReadUInt32(offsetLocation);
        if (relative > int.MaxValue) throw new InvalidDataException("An OpenType color-table offset is invalid.");
        int offset = checked(origin + (int)relative);
        EnsureRange(offset, minimumLength, start, end);
        return offset;
    }

    private static void EnsureRange(int offset, int length, int start, int end) {
        if (offset < start || length < 0 || offset > end - length) {
            throw new InvalidDataException("An OpenType color table is truncated.");
        }
    }

    private readonly struct LayerRecord {
        internal LayerRecord(int glyphId, int paletteEntry) : this(glyphId, new ColorStop(paletteEntry, 1D), null) {
        }

        internal LayerRecord(int glyphId, ColorStop color, LayerTransform? transform) {
            GlyphId = glyphId;
            Color = color;
            Transform = transform;
        }

        internal int GlyphId { get; }
        internal ColorStop Color { get; }
        internal LayerTransform? Transform { get; }
    }
}
