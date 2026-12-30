using System.Text;

namespace OfficeIMO.Drawing;

/// <summary>Validated shared reader for sfnt table directories, cmap data, names, and horizontal metrics.</summary>
internal sealed class OfficeOpenTypeReader {
    private const int MaximumTables = 512;
    private readonly byte[] _data;
    private readonly Dictionary<uint, TableRecord> _tables;
    private readonly TableRecord _cmap;
    private readonly TableRecord _head;
    private readonly TableRecord _hhea;
    private readonly TableRecord _hmtx;
    private readonly TableRecord _maxp;
    private readonly TableRecord? _name;
    private readonly HashSet<int> _validFormat4Subtables;
    private readonly HashSet<int> _validFormat12Subtables;

    private OfficeOpenTypeReader(byte[] data, Dictionary<uint, TableRecord> tables) {
        _data = data;
        _tables = tables;
        _cmap = GetRequiredTable(Tag("cmap"));
        _head = GetRequiredTable(Tag("head"));
        _hhea = GetRequiredTable(Tag("hhea"));
        _hmtx = GetRequiredTable(Tag("hmtx"));
        _maxp = GetRequiredTable(Tag("maxp"));
        _name = tables.TryGetValue(Tag("name"), out TableRecord name) ? name : null;
        if (_head.Length < 54 || _hhea.Length < 36 || _maxp.Length < 6) {
            throw new InvalidDataException("The OpenType metrics tables are truncated.");
        }
        UnitsPerEm = ReadUInt16(_head.Offset + 18);
        Ascender = ReadInt16(_hhea.Offset + 4);
        Descender = ReadInt16(_hhea.Offset + 6);
        LineGap = ReadInt16(_hhea.Offset + 8);
        GlyphCount = ReadUInt16(_maxp.Offset + 4);
        HorizontalMetricCount = ReadUInt16(_hhea.Offset + 34);
        if (UnitsPerEm <= 0 || GlyphCount <= 0 || HorizontalMetricCount <= 0 || HorizontalMetricCount > GlyphCount) {
            throw new InvalidDataException("The OpenType font metrics are invalid.");
        }
        int requiredHmtxLength = checked(HorizontalMetricCount * 4 + (GlyphCount - HorizontalMetricCount) * 2);
        if (_hmtx.Length < requiredHmtxLength) throw new InvalidDataException("The OpenType hmtx table is truncated.");
        _validFormat4Subtables = OfficeOpenTypeCmap.CollectValidFormat4Subtables(
            _data,
            _cmap.Offset,
            _cmap.Length,
            OfficeOpenTypeCmap.MaximumSubtables);
        _validFormat12Subtables = OfficeOpenTypeCmap.CollectValidFormat12Subtables(
            _data,
            _cmap.Offset,
            _cmap.Length,
            OfficeOpenTypeCmap.MaximumSubtables,
            OfficeOpenTypeCmap.MaximumFormat12Groups);
    }

    internal byte[] Data => _data;
    internal int UnitsPerEm { get; }
    internal short Ascender { get; }
    internal short Descender { get; }
    internal short LineGap { get; }
    internal int GlyphCount { get; }
    internal int HorizontalMetricCount { get; }

    internal static OfficeOpenTypeReader? TryCreate(byte[] data) {
        ArgumentNullException.ThrowIfNull(data);
        return TryCreateAt(data, 0);
    }

    /// <summary>
    /// Reads one face in place. A collection face's table offsets are relative to the start of the collection, so the shared
    /// tables stay in the original buffer and nothing is copied.
    /// </summary>
    internal static OfficeOpenTypeReader? TryCreateFace(byte[] data, int faceIndex) {
        ArgumentNullException.ThrowIfNull(data);
        if (!OfficeTrueTypeCollection.IsTrueTypeCollection(data)) return faceIndex == 0 ? TryCreateAt(data, 0) : null;
        int count = GetCollectionFaceCount(data);
        if (faceIndex < 0 || faceIndex >= count) return null;
        uint directory = ReadUInt32(data, 12 + faceIndex * 4);
        return directory > int.MaxValue ? null : TryCreateAt(data, (int)directory);
    }

    /// <summary>The number of faces in a collection, 1 for a single font, or 0 when a collection header is invalid.</summary>
    internal static int GetCollectionFaceCount(byte[] data) {
        ArgumentNullException.ThrowIfNull(data);
        if (!OfficeTrueTypeCollection.IsTrueTypeCollection(data)) return 1;
        if (data.Length < 12) return 0;
        uint count = ReadUInt32(data, 8);
        return count == 0 || count > OfficeTrueTypeCollection.MaxTrueTypeCollectionFontsToInspect || data.Length < 12 + count * 4 ? 0 : (int)count;
    }

    private static OfficeOpenTypeReader? TryCreateAt(byte[] data, int directoryOffset) {
        try {
            if (directoryOffset < 0 || directoryOffset > data.Length - 12) return null;
            uint flavor = ReadUInt32(data, directoryOffset);
            if (flavor != 0x00010000 && flavor != 0x74727565 && flavor != 0x4F54544F) return null;
            int tableCount = ReadUInt16(data, directoryOffset + 4);
            if (tableCount <= 0 || tableCount > MaximumTables || data.Length - directoryOffset < 12 + tableCount * 16) return null;
            int directoryEnd = checked(directoryOffset + 12 + tableCount * 16);
            var tables = new Dictionary<uint, TableRecord>(tableCount);
            var ranges = new List<TableRecord>(tableCount);
            for (int index = 0; index < tableCount; index++) {
                int recordOffset = directoryOffset + 12 + index * 16;
                uint tag = ReadUInt32(data, recordOffset);
                uint offsetValue = ReadUInt32(data, recordOffset + 8);
                uint lengthValue = ReadUInt32(data, recordOffset + 12);
                if (offsetValue > int.MaxValue || lengthValue > int.MaxValue) return null;
                int offset = (int)offsetValue;
                int length = (int)lengthValue;
                if (offset < 0 || length < 0 || offset > data.Length - length || tables.ContainsKey(tag) ||
                    (offset & 3) != 0 || length > 0 && offset < directoryEnd && offset + length > directoryOffset) return null;
                var record = new TableRecord(offset, length);
                if (length > 0) {
                    foreach (TableRecord range in ranges) {
                        if (offset < range.Offset + range.Length && range.Offset < offset + length) return null;
                    }
                    ranges.Add(record);
                }
                tables.Add(tag, record);
            }
            return new OfficeOpenTypeReader(data, tables);
        } catch (Exception exception) when (exception is InvalidDataException
                                            || exception is OverflowException
                                            || exception is ArgumentOutOfRangeException
                                            || exception is IndexOutOfRangeException) {
            return null;
        }
    }

    /// <summary>The tags of all tables, in no particular order.</summary>
    internal IEnumerable<string> TableTags => _tables.Keys.Select(static tag =>
        new string(new[] { (char)(tag >> 24), (char)(tag >> 16 & 0xFF), (char)(tag >> 8 & 0xFF), (char)(tag & 0xFF) }));

    internal bool TryGetTable(string tag, out int offset, out int length) => TryGetTable(Tag(tag), out offset, out length);

    internal bool TryGetTable(uint tag, out int offset, out int length) {
        if (_tables.TryGetValue(tag, out TableRecord record)) {
            offset = record.Offset;
            length = record.Length;
            return true;
        }
        offset = 0;
        length = 0;
        return false;
    }

    internal int AdvanceWidth(int glyphId) {
        ArgumentOutOfRangeException.ThrowIfNegative(glyphId);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(glyphId, GlyphCount);
        int metricIndex = Math.Min(glyphId, HorizontalMetricCount - 1);
        return ReadUInt16(_hmtx.Offset + metricIndex * 4);
    }

    internal int MapGlyph(int scalar) {
        if (scalar < 0 || scalar > 0x10FFFF) return 0;
        int table = SelectCmapSubtable(preferFormat12: scalar > 0xFFFF, out int cmapEnd);
        if (table < 0) return 0;
        int glyph = MapCmapSubtable(table, cmapEnd, scalar);
        return glyph != 0 ? glyph : MapFallbackCmapSubtable(table, cmapEnd, scalar);
    }

    internal bool HasGlyphs(string text) => OfficeOpenTypeCmap.HasGlyphs(
        text,
        MapGlyph,
        MapVariationGlyph,
        scalar => PaintedNotdefScalars.Contains(scalar));

    private HashSet<int>? _paintedNotdefScalars;
    private HashSet<int> PaintedNotdefScalars => _paintedNotdefScalars ??=
        TryGetTable(OfficeOpenTypeCmap.PaintedNotdefTable, out int offset, out int length)
            ? OfficeOpenTypeCmap.ReadPaintedNotdefScalars(_data, offset, length) : new HashSet<int>();

    internal int ReadMappedGlyph(string text, ref int index, out int scalar) =>
        OfficeOpenTypeCmap.ReadMappedGlyph(text, ref index, MapGlyph, MapVariationGlyph, out scalar);

    /// <summary>Maps a base and variation selector through cmap format 14, or returns 0 when the font lists neither form.</summary>
    internal int MapVariationSequenceGlyph(int scalar, int selector) => MapVariationGlyph(scalar, selector);

    private int MapVariationGlyph(int scalar, int selector) =>
        OfficeOpenTypeCmap.MapVariationSequence(
            _data,
            _cmap.Offset,
            _cmap.Length,
            GlyphCount,
            scalar,
            selector,
            MapGlyph);

    private int MapCmapSubtable(int table, int cmapEnd, int scalar) {
        int format = ReadUInt16(table);
        return format == 12
            ? MapFormat12(table, cmapEnd, scalar)
            : format == 4 && scalar <= 0xFFFF
                ? MapFormat4(table, cmapEnd, scalar)
                : 0;
    }

    /// <summary>Prefers the typographic family name for exact installed-face matching.</summary>
    internal string? ReadFamilyName() => ReadFirstName(16) ?? ReadFirstName(1);

    /// <summary>Reads the declared static face attributes for installed-font selection.</summary>
    internal OfficeFontFaceDescriptor ReadFaceDescriptor() {
        int flags = ReadUInt16(_head.Offset + 44);
        int weight = (flags & 1) != 0 ? 700 : 400;
        double stretch = 100D;
        OfficeFontSlant slant = (flags & 2) != 0 ? OfficeFontSlant.Italic : OfficeFontSlant.Normal;
        if (TryGetTable("OS/2", out int offset, out int length) && length >= 8) {
            int declared = ReadUInt16(offset + 4), width = ReadUInt16(offset + 6);
            if (declared >= 1 && declared <= 1000) weight = declared;
            if (width >= 1 && width <= 9) stretch = new[] { 50D, 62.5D, 75D, 87.5D, 100D, 112.5D, 125D, 150D, 200D }[width - 1];
            if (length >= 64) {
                int selection = ReadUInt16(offset + 62);
                if ((selection & 512) != 0) slant = OfficeFontSlant.Oblique;
                else if ((selection & 1) != 0) slant = OfficeFontSlant.Italic;
            }
        }
        return new OfficeFontFaceDescriptor(weight, stretch, slant);
    }

    internal string? ReadDisplayName() => ReadFirstName(4) ?? ReadFirstName(1) ?? ReadFirstName(6) ?? ReadFirstName(2);

    internal ushort ReadUInt16(int offset) {
        EnsureAvailable(offset, 2);
        return ReadUInt16(_data, offset);
    }

    internal short ReadInt16(int offset) => unchecked((short)ReadUInt16(offset));

    internal uint ReadUInt32(int offset) {
        EnsureAvailable(offset, 4);
        return ReadUInt32(_data, offset);
    }

    internal int ReadInt32(int offset) => unchecked((int)ReadUInt32(offset));

    internal double ReadFixed16_16(int offset) => ReadInt32(offset) / 65536D;

    internal double ReadF2Dot14(int offset) => ReadInt16(offset) / 16384D;

    internal byte[] Slice(int offset, int length) {
        EnsureAvailable(offset, length);
        var result = new byte[length];
        Buffer.BlockCopy(_data, offset, result, 0, length);
        return result;
    }

    internal void EnsureAvailable(int offset, int length) {
        if (offset < 0 || length < 0 || offset > _data.Length - length) throw new InvalidDataException("The OpenType font data is truncated.");
    }

    private int SelectCmapSubtable(bool preferFormat12, out int cmapEnd) {
        cmapEnd = checked(_cmap.Offset + _cmap.Length);
        if (_cmap.Length < 4) return -1;
        int count = ReadUInt16(_cmap.Offset + 2);
        if (count <= 0 || count > OfficeOpenTypeCmap.MaximumSubtables || _cmap.Length < 4 + count * 8) return -1;
        int best = -1;
        int bestScore = int.MinValue;
        for (int index = 0; index < count; index++) {
            int record = _cmap.Offset + 4 + index * 8;
            int platform = ReadUInt16(record);
            int encoding = ReadUInt16(record + 2);
            uint relativeValue = ReadUInt32(record + 4);
            if (relativeValue > (uint)(_cmap.Length - 2)) continue;
            int subtable = _cmap.Offset + (int)relativeValue;
            if (subtable < _cmap.Offset || subtable > cmapEnd - 2) continue;
            int format = ReadUInt16(subtable);
            if (format != 4 && format != 12) continue;
            if (format == 4 && !_validFormat4Subtables.Contains(subtable)) continue;
            if (format == 12 && !_validFormat12Subtables.Contains(subtable)) continue;
            if (!OfficeOpenTypeCmap.IsUnicodeEncoding(platform, encoding)) continue;
            int score = OfficeOpenTypeCmap.ScoreSubtable(format, platform, encoding, preferFormat12);
            if (score > bestScore) {
                best = subtable;
                bestScore = score;
            }
        }
        return best;
    }

    private int MapFallbackCmapSubtable(int selectedTable, int cmapEnd, int scalar) {
        int count = ReadUInt16(_cmap.Offset + 2);
        int bestGlyph = 0;
        int bestScore = int.MinValue;
        for (int index = 0; index < count; index++) {
            int record = _cmap.Offset + 4 + index * 8;
            int platform = ReadUInt16(record);
            int encoding = ReadUInt16(record + 2);
            uint relativeValue = ReadUInt32(record + 4);
            if (relativeValue > (uint)(_cmap.Length - 2)) continue;
            int subtable = _cmap.Offset + (int)relativeValue;
            if (subtable == selectedTable || subtable < _cmap.Offset || subtable > cmapEnd - 2) continue;
            int format = ReadUInt16(subtable);
            if (format == 4 && (scalar > 0xFFFF || !_validFormat4Subtables.Contains(subtable))) continue;
            if (format == 12 && !_validFormat12Subtables.Contains(subtable)) continue;
            if (format != 4 && format != 12 || !OfficeOpenTypeCmap.IsUnicodeEncoding(platform, encoding)) continue;
            int score = OfficeOpenTypeCmap.ScoreSubtable(format, platform, encoding, preferFormat12: scalar > 0xFFFF);
            if (score <= bestScore) continue;
            int glyph = MapCmapSubtable(subtable, cmapEnd, scalar);
            if (glyph == 0) continue;
            bestGlyph = glyph;
            bestScore = score;
        }
        return bestGlyph;
    }

    private int MapFormat4(int table, int cmapEnd, int scalar) {
        if (!_validFormat4Subtables.Contains(table)) return 0;
        if (table < _cmap.Offset || table > cmapEnd - 14) return 0;
        int length = ReadUInt16(table + 2);
        int segmentCount = ReadUInt16(table + 6) / 2;
        if (length < 16 || segmentCount <= 0 || table > cmapEnd - length) return 0;
        int endCodes = table + 14;
        int startCodes = endCodes + segmentCount * 2 + 2;
        int deltas = startCodes + segmentCount * 2;
        int rangeOffsets = deltas + segmentCount * 2;
        if (rangeOffsets > table + length - segmentCount * 2) return 0;
        int low = 0;
        int high = segmentCount - 1;
        while (low <= high) {
            int index = low + (high - low) / 2;
            int end = ReadUInt16(endCodes + index * 2);
            int start = ReadUInt16(startCodes + index * 2);
            if (scalar < start) {
                high = index - 1;
                continue;
            }
            if (scalar > end) {
                low = index + 1;
                continue;
            }
            int delta = ReadInt16(deltas + index * 2);
            int rangeOffset = ReadUInt16(rangeOffsets + index * 2);
            if (rangeOffset == 0) return ValidateMappedGlyph(unchecked((ushort)(scalar + delta)));
            int glyphOffset = rangeOffsets + index * 2 + rangeOffset + (scalar - start) * 2;
            if (glyphOffset < table || glyphOffset > table + length - 2) return 0;
            int glyph = ReadUInt16(glyphOffset);
            return glyph == 0 ? 0 : ValidateMappedGlyph(unchecked((ushort)(glyph + delta)));
        }
        return 0;
    }

    private int MapFormat12(int table, int cmapEnd, int scalar) {
        if (!_validFormat12Subtables.Contains(table)) return 0;
        if (table < _cmap.Offset || table > cmapEnd - 16) return 0;
        uint lengthValue = ReadUInt32(table + 4);
        uint groupCount = ReadUInt32(table + 12);
        if (lengthValue > int.MaxValue || groupCount > OfficeOpenTypeCmap.MaximumFormat12Groups) return 0;
        int length = (int)lengthValue;
        if (length < 16 || table > cmapEnd - length || 16L + groupCount * 12L > length) return 0;
        int low = 0;
        int high = checked((int)groupCount - 1);
        while (low <= high) {
            int middle = low + ((high - low) / 2);
            int group = table + 16 + middle * 12;
            uint start = ReadUInt32(group);
            uint end = ReadUInt32(group + 4);
            if ((uint)scalar < start) high = middle - 1;
            else if ((uint)scalar > end) low = middle + 1;
            else {
                uint startGlyph = ReadUInt32(group + 8);
                ulong glyph = (ulong)startGlyph + (uint)scalar - start;
                return glyph < (ulong)GlyphCount ? checked((int)glyph) : 0;
            }
        }
        return 0;
    }

    private int ValidateMappedGlyph(int glyph) => glyph > 0 && glyph < GlyphCount ? glyph : 0;

    internal string? ReadFirstName(ushort requestedNameId) {
        if (!_name.HasValue) return null;
        TableRecord name = _name.Value;
        if (name.Length < 6) return null;
        int count = ReadUInt16(name.Offset + 2);
        int storage = name.Offset + ReadUInt16(name.Offset + 4);
        if (count < 0 || name.Length < 6 + count * 12 || storage < name.Offset || storage > name.Offset + name.Length) return null;
        // English names come first, as embedded font headers need them: US English Unicode records, then English
        // Macintosh Roman ones, which older fonts carry and which hold only 256 characters; other languages follow.
        string? best = null;
        int bestRank = 0;
        for (int index = 0; index < count; index++) {
            int record = name.Offset + 6 + index * 12;
            int platform = ReadUInt16(record);
            int encoding = ReadUInt16(record + 2);
            int language = ReadUInt16(record + 4);
            int nameId = ReadUInt16(record + 6);
            int length = ReadUInt16(record + 8);
            int offset = ReadUInt16(record + 10);
            if (nameId != requestedNameId || storage + offset < storage || storage + offset > name.Offset + name.Length - length) continue;
            int rank;
            string value;
            if (platform == 0 || platform == 3) {
                if ((length & 1) != 0) continue;
                rank = language == 0x0409 || platform == 0 ? 4 : 2;
                if (rank <= bestRank) continue;
                var chars = new char[length / 2];
                for (int character = 0; character < chars.Length; character++) chars[character] = (char)ReadUInt16(storage + offset + character * 2);
                value = new string(chars);
            } else if (platform == 1 && encoding == 0) {
                rank = language == 0 ? 3 : 1;
                if (rank <= bestRank) continue;
                var chars = new char[length];
                for (int character = 0; character < length; character++) chars[character] = MacRoman(_data[storage + offset + character]);
                value = new string(chars);
            } else {
                continue;
            }
            value = value.Trim('\0', ' ');
            if (value.Length == 0) continue;
            best = value;
            bestRank = rank;
            if (rank == 4) break;
        }
        return best;
    }

    /// <summary>Reads the ten PANOSE classification digits, or null when the font has none.</summary>
    internal byte[]? ReadPanose() {
        if (!TryGetTable("OS/2", out int offset, out int length) || length < 42) return null;
        var digits = new byte[10];
        for (int index = 0; index < digits.Length; index++) digits[index] = (byte)(ReadUInt16(offset + 32 + (index & ~1)) >> ((index & 1) == 0 ? 8 : 0));
        return digits;
    }

    /// <summary>
    /// Whether the OS/2 table declares a Japanese, Chinese or Korean code page, bits 17 to 20; null when it declares no code page
    /// at all. Word treats a font with only the Johab set of bit 21 like a Western one.
    /// </summary>
    internal bool? ReadEastAsianCodePages() {
        if (!TryGetTable("OS/2", out int offset, out int length) || length < 86 || ReadUInt16(offset) == 0) return null;
        uint first = ReadUInt32(offset + 78);
        return first == 0 && ReadUInt32(offset + 82) == 0 ? null : (first & 0x001E0000U) != 0;
    }

    /// <summary>
    /// Whether the face is the bold or italic member of its family, from the OS/2 style flags or, without them, the
    /// head table's: the four faces PowerPoint and Word embed are told apart by these, not by weight.
    /// </summary>
    internal (bool Bold, bool Italic) ReadStyleLinking() {
        if (TryGetTable("OS/2", out int offset, out int length) && length >= 64) {
            int selection = ReadUInt16(offset + 62);
            return ((selection & 0x20) != 0, (selection & 0x01) != 0);
        }
        int flags = ReadUInt16(_head.Offset + 44);
        return ((flags & 1) != 0, (flags & 2) != 0);
    }

    // Mac OS Roman: the first 128 codes are ASCII; these are the characters of codes 0x80 to 0xFF.
    private const string MacRomanHigh =
        "\u00C4\u00C5\u00C7\u00C9\u00D1\u00D6\u00DC\u00E1\u00E0\u00E2\u00E4\u00E3\u00E5\u00E7\u00E9\u00E8" +
        "\u00EA\u00EB\u00ED\u00EC\u00EE\u00EF\u00F1\u00F3\u00F2\u00F4\u00F6\u00F5\u00FA\u00F9\u00FB\u00FC" +
        "\u2020\u00B0\u00A2\u00A3\u00A7\u2022\u00B6\u00DF\u00AE\u00A9\u2122\u00B4\u00A8\u2260\u00C6\u00D8" +
        "\u221E\u00B1\u2264\u2265\u00A5\u00B5\u2202\u2211\u220F\u03C0\u222B\u00AA\u00BA\u03A9\u00E6\u00F8" +
        "\u00BF\u00A1\u00AC\u221A\u0192\u2248\u2206\u00AB\u00BB\u2026\u00A0\u00C0\u00C3\u00D5\u0152\u0153" +
        "\u2013\u2014\u201C\u201D\u2018\u2019\u00F7\u25CA\u00FF\u0178\u2044\u20AC\u2039\u203A\uFB01\uFB02" +
        "\u2021\u00B7\u201A\u201E\u2030\u00C2\u00CA\u00C1\u00CB\u00C8\u00CD\u00CE\u00CF\u00CC\u00D3\u00D4" +
        "\uF8FF\u00D2\u00DA\u00DB\u00D9\u0131\u02C6\u02DC\u00AF\u02D8\u02D9\u02DA\u00B8\u02DD\u02DB\u02C7";

    private static char MacRoman(byte value) => value < 0x80 ? (char)value : MacRomanHigh[value - 0x80];

    private TableRecord GetRequiredTable(uint tag) {
        if (!_tables.TryGetValue(tag, out TableRecord record)) throw new InvalidDataException("The OpenType font is missing a required table.");
        return record;
    }

    private static ushort ReadUInt16(byte[] data, int offset) => unchecked((ushort)((data[offset] << 8) | data[offset + 1]));

    private static uint ReadUInt32(byte[] data, int offset) => unchecked(((uint)data[offset] << 24)
        | ((uint)data[offset + 1] << 16)
        | ((uint)data[offset + 2] << 8)
        | data[offset + 3]);

    internal static uint Tag(string value) {
        if (value == null || value.Length != 4) throw new ArgumentException("OpenType tags must contain four characters.", nameof(value));
        return ((uint)value[0] << 24) | ((uint)value[1] << 16) | ((uint)value[2] << 8) | value[3];
    }

    private readonly struct TableRecord {
        internal TableRecord(int offset, int length) {
            Offset = offset;
            Length = length;
        }

        internal int Offset { get; }
        internal int Length { get; }
    }
}
