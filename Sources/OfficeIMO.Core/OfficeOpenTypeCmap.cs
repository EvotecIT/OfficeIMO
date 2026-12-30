namespace OfficeIMO.Drawing;

/// <summary>Shared cmap platform and encoding classification.</summary>
internal static partial class OfficeOpenTypeCmap {
    internal const int MaximumSubtables = 64;
    // Format 4 has a ushort byte length, 16 fixed bytes and 8 bytes per segment.
    internal const int MaximumFormat4Segments = (ushort.MaxValue - 16) / 8;
    // A synthesized CID drawing cmap can contain one group per decoded code (at most 65,536).
    // A single bounded subtable remains usable by external OpenType consumers.
    internal const uint MaximumFormat12Groups = 65536;
    private const uint MaximumVariationSelectorRecords = 256;

    internal static bool IsUnicodeEncoding(int platform, int encoding) =>
        platform == 0 ||
        platform == 3 && (encoding == 1 || encoding == 10);

    internal static int ScoreSubtable(int format, int platform, int encoding, bool preferFormat12) {
        int score = format == 12 ? 100 : 50;
        if (preferFormat12 && format == 12) score += 100;
        if (platform == 3 && encoding == 10) score += 20;
        else if (platform == 0) score += 15;
        else if (platform == 3 && encoding == 1) score += 10;
        return score;
    }

    /// <summary>Table of a rebuilt PDF font that lists the characters whose painted glyph is .notdef.</summary>
    internal const string PaintedNotdefTable = "pG00";

    internal static HashSet<int> ReadPaintedNotdefScalars(byte[] data, int offset, int length) {
        var scalars = new HashSet<int>();
        if (length < 4) return scalars;
        uint count = ReadUInt32(data, offset);
        if (count > MaximumFormat12Groups || count > (uint)((length - 4) / 4)) return scalars;
        for (int index = 0; index < count; index++) {
            uint scalar = ReadUInt32(data, offset + 4 + index * 4);
            if (scalar <= 0x10FFFF && !(scalar >= 0xD800 && scalar <= 0xDFFF)) scalars.Add((int)scalar);
        }
        return scalars;
    }

    internal static bool HasGlyphs(
        string text,
        Func<int, int> mapGlyph,
        Func<int, int, int> mapVariationSequence,
        Func<int, bool>? hasPaintedNotdef = null) {
        ArgumentNullException.ThrowIfNull(text);
        for (int index = 0; index < text.Length;) {
            // Coverage stays exact, so that a font which lists the sequence is preferred.
            int glyph = ReadMappedGlyph(text, ref index, mapGlyph, mapVariationSequence, out int scalar, requireListedSequence: true);
            if (glyph < 0) continue;
            if (glyph == 0 && !OfficeTextElements.IsFontCoverageWhitespaceControl(scalar) &&
                hasPaintedNotdef?.Invoke(scalar) != true) return false;
        }
        return true;
    }

    internal static int ReadMappedGlyph(
        string text,
        ref int index,
        Func<int, int> mapGlyph,
        Func<int, int, int> mapVariationSequence,
        out int scalar,
        bool requireListedSequence = false) {
        scalar = ReadScalar(text, ref index);
        if (IsVariationSelector(scalar) || OfficeTextElements.IsIgnorableFontCoverageScalar(scalar)) return -1;

        int followingIndex = index;
        int followingScalar = followingIndex < text.Length
            ? ReadScalar(text, ref followingIndex)
            : -1;
        if (IsVariationSelector(followingScalar)) {
            index = followingIndex;
            int variant = mapVariationSequence(scalar, followingScalar);
            // A sequence the font does not list shows the character alone (Unicode 23.4).
            return variant != 0 || requireListedSequence ? variant : mapGlyph(scalar);
        }

        return mapGlyph(scalar);
    }

    internal static int MapVariationSequence(
        byte[] data,
        int cmapOffset,
        int cmapLength,
        int glyphCount,
        int scalar,
        int variationSelector,
        Func<int, int> mapGlyph) {
        if (data == null || cmapOffset < 0 || cmapLength < 4 || cmapOffset > data.Length - cmapLength ||
            glyphCount <= 0 || scalar < 0 || scalar > 0x10FFFF || !IsVariationSelector(variationSelector)) return 0;
        int cmapEnd = cmapOffset + cmapLength;
        int count = ReadUInt16(data, cmapOffset + 2);
        if (count <= 0 || count > MaximumSubtables || cmapLength < 4 + count * 8) return 0;
        for (int index = 0; index < count; index++) {
            int record = cmapOffset + 4 + index * 8;
            int platform = ReadUInt16(data, record);
            int encoding = ReadUInt16(data, record + 2);
            if (platform != 0 || encoding != 5) continue;
            uint relativeValue = ReadUInt32(data, record + 4);
            if (relativeValue > (uint)(cmapLength - 10)) continue;
            int table = cmapOffset + (int)relativeValue;
            if (table < cmapOffset || table > cmapEnd - 10 || ReadUInt16(data, table) != 14) continue;
            int glyph = MapVariationSequenceSubtable(data, table, cmapEnd, glyphCount, scalar, variationSelector, mapGlyph);
            if (glyph != 0) return glyph;
        }
        return 0;
    }

    private static int MapVariationSequenceSubtable(
        byte[] data,
        int table,
        int cmapEnd,
        int glyphCount,
        int scalar,
        int variationSelector,
        Func<int, int> mapGlyph) {
        uint lengthValue = ReadUInt32(data, table + 2);
        uint recordCountValue = ReadUInt32(data, table + 6);
        if (lengthValue > int.MaxValue || recordCountValue > MaximumVariationSelectorRecords) return 0;
        int length = (int)lengthValue;
        int recordCount = (int)recordCountValue;
        if (length < 10 || table > cmapEnd - length || 10L + recordCount * 11L > length) return 0;
        int tableEnd = table + length;

        int matchingRecord = -1;
        int previousSelector = -1;
        for (int index = 0; index < recordCount; index++) {
            int record = table + 10 + index * 11;
            int selector = ReadUInt24(data, record);
            if (!IsVariationSelector(selector) || selector <= previousSelector) return 0;
            if (selector == variationSelector) matchingRecord = record;
            previousSelector = selector;
        }
        if (matchingRecord < 0) return 0;

        uint defaultOffset = ReadUInt32(data, matchingRecord + 3);
        uint nonDefaultOffset = ReadUInt32(data, matchingRecord + 7);
        if (nonDefaultOffset != 0) {
            if (!TryResolveNonDefaultVariation(
                    data,
                    table,
                    tableEnd,
                    nonDefaultOffset,
                    glyphCount,
                    scalar,
                    out int glyph)) return 0;
            if (glyph != 0) return glyph;
        }
        if (defaultOffset == 0 ||
            !TryResolveDefaultVariation(data, table, tableEnd, defaultOffset, scalar, out bool isDefault)) return 0;
        return isDefault ? mapGlyph(scalar) : 0;
    }

    private static bool TryResolveNonDefaultVariation(
        byte[] data,
        int table,
        int tableEnd,
        uint relativeOffset,
        int glyphCount,
        int scalar,
        out int glyph) {
        glyph = 0;
        if (relativeOffset > int.MaxValue) return false;
        int offset = table + (int)relativeOffset;
        if (offset < table || offset > tableEnd - 4) return false;
        uint countValue = ReadUInt32(data, offset);
        if (countValue > int.MaxValue || countValue > (uint)((tableEnd - offset - 4) / 5)) return false;
        int low = 0;
        int high = (int)countValue - 1;
        while (low <= high) {
            int index = low + ((high - low) / 2);
            int mapping = offset + 4 + index * 5;
            int unicodeValue = ReadUInt24(data, mapping);
            if (unicodeValue < scalar) {
                low = index + 1;
            } else if (unicodeValue > scalar) {
                high = index - 1;
            } else {
                int mappedGlyph = ReadUInt16(data, mapping + 3);
                if (mappedGlyph <= 0 || mappedGlyph >= glyphCount) return false;
                glyph = mappedGlyph;
                return true;
            }
        }
        return true;
    }

    private static bool TryResolveDefaultVariation(
        byte[] data,
        int table,
        int tableEnd,
        uint relativeOffset,
        int scalar,
        out bool isDefault) {
        isDefault = false;
        if (relativeOffset > int.MaxValue) return false;
        int offset = table + (int)relativeOffset;
        if (offset < table || offset > tableEnd - 4) return false;
        uint countValue = ReadUInt32(data, offset);
        if (countValue > int.MaxValue || countValue > (uint)((tableEnd - offset - 4) / 4)) return false;
        int low = 0;
        int high = (int)countValue - 1;
        while (low <= high) {
            int index = low + ((high - low) / 2);
            int range = offset + 4 + index * 4;
            int start = ReadUInt24(data, range);
            int end = start + data[range + 3];
            if (end > 0x10FFFF) return false;
            if (scalar < start) {
                high = index - 1;
            } else if (scalar > end) {
                low = index + 1;
            } else {
                isDefault = true;
                return true;
            }
        }
        return true;
    }

    private static bool IsVariationSelector(int scalar) =>
        scalar >= 0xFE00 && scalar <= 0xFE0F || scalar >= 0xE0100 && scalar <= 0xE01EF;

    private static int ReadScalar(string value, ref int index) {
        char first = value[index++];
        if (char.IsHighSurrogate(first) && index < value.Length && char.IsLowSurrogate(value[index])) {
            return char.ConvertToUtf32(first, value[index++]);
        }
        return first;
    }

    internal static HashSet<int> CollectValidFormat12Subtables(
        byte[] data,
        int cmapOffset,
        int cmapLength,
        int maximumSubtables,
        uint maximumGroups) {
        var valid = new HashSet<int>();
        if (data == null || cmapOffset < 0 || cmapLength < 4 || cmapOffset > data.Length - cmapLength) return valid;
        int cmapEnd = cmapOffset + cmapLength;
        int count = ReadUInt16(data, cmapOffset + 2);
        if (count <= 0 || count > maximumSubtables || cmapLength < 4 + count * 8) return valid;
        for (int index = 0; index < count; index++) {
            int record = cmapOffset + 4 + index * 8;
            uint relativeValue = ReadUInt32(data, record + 4);
            if (relativeValue > (uint)(cmapLength - 2)) continue;
            int table = cmapOffset + (int)relativeValue;
            if (table < cmapOffset || table > cmapEnd - 2 || ReadUInt16(data, table) != 12) continue;
            if (IsValidFormat12Subtable(data, table, cmapOffset, cmapEnd, maximumGroups)) valid.Add(table);
        }
        return valid;
    }

    internal static HashSet<int> CollectValidFormat4Subtables(
        byte[] data,
        int cmapOffset,
        int cmapLength,
        int maximumSubtables,
        bool allowOverlaps = false) {
        var valid = new HashSet<int>();
        if (data == null || cmapOffset < 0 || cmapLength < 4 || cmapOffset > data.Length - cmapLength) return valid;
        int cmapEnd = cmapOffset + cmapLength;
        int count = ReadUInt16(data, cmapOffset + 2);
        if (count <= 0 || count > maximumSubtables || cmapLength < 4 + count * 8) return valid;
        for (int index = 0; index < count; index++) {
            int record = cmapOffset + 4 + index * 8;
            uint relativeValue = ReadUInt32(data, record + 4);
            if (relativeValue > (uint)(cmapLength - 2)) continue;
            int table = cmapOffset + (int)relativeValue;
            if (table < cmapOffset || table > cmapEnd - 2 || ReadUInt16(data, table) != 4) continue;
            if (IsValidFormat4Subtable(data, table, cmapOffset, cmapEnd, allowOverlaps)) valid.Add(table);
        }
        return valid;
    }

    private static bool IsValidFormat4Subtable(
        byte[] data,
        int table,
        int cmapOffset,
        int cmapEnd,
        bool allowOverlaps) {
        if (table < cmapOffset || table > cmapEnd - 16) return false;
        int length = ReadUInt16(data, table + 2);
        int segmentCountX2 = ReadUInt16(data, table + 6);
        if (length < 16 || (segmentCountX2 & 1) != 0 || segmentCountX2 == 0 || table > cmapEnd - length) return false;
        int segmentCount = segmentCountX2 / 2;
        if (segmentCount > MaximumFormat4Segments) return false;
        int endCodes = table + 14;
        int startCodes = endCodes + segmentCount * 2 + 2;
        int deltas = startCodes + segmentCount * 2;
        int rangeOffsets = deltas + segmentCount * 2;
        int tableEnd = table + length;
        if (rangeOffsets < table || rangeOffsets > tableEnd - segmentCount * 2) return false;

        int previousEnd = -1;
        for (int index = 0; index < segmentCount; index++) {
            int end = ReadUInt16(data, endCodes + index * 2);
            int start = ReadUInt16(data, startCodes + index * 2);
            // A lookup takes the first segment that ends at or after a character, so an overlap leaves one answer.
            if (start > end || (allowOverlaps ? end < previousEnd : start <= previousEnd)) return false;
            int rangeOffset = ReadUInt16(data, rangeOffsets + index * 2);
            if (rangeOffset != 0) {
                long firstGlyph = (long)rangeOffsets + index * 2 + rangeOffset;
                long lastGlyph = firstGlyph + (long)(end - start) * 2;
                if (firstGlyph < table || lastGlyph > tableEnd - 2L) return false;
            }
            previousEnd = end;
        }
        return ReadUInt16(data, endCodes + (segmentCount - 1) * 2) == 0xFFFF &&
            ReadUInt16(data, startCodes + (segmentCount - 1) * 2) == 0xFFFF;
    }

    private static bool IsValidFormat12Subtable(
        byte[] data,
        int table,
        int cmapOffset,
        int cmapEnd,
        uint maximumGroups) {
        if (table < cmapOffset || table > cmapEnd - 16) return false;
        uint lengthValue = ReadUInt32(data, table + 4);
        uint groupCount = ReadUInt32(data, table + 12);
        if (lengthValue > int.MaxValue || groupCount > maximumGroups) return false;
        int length = (int)lengthValue;
        if (length < 16 || table > cmapEnd - length || 16L + groupCount * 12L > length) return false;

        uint previousEnd = 0;
        for (uint index = 0; index < groupCount; index++) {
            int group = checked(table + 16 + (int)index * 12);
            uint start = ReadUInt32(data, group);
            uint end = ReadUInt32(data, group + 4);
            uint startGlyph = ReadUInt32(data, group + 8);
            if (start > end || end > 0x10FFFFU || index > 0 && start <= previousEnd) return false;
            if ((ulong)startGlyph + end - start > uint.MaxValue) return false;
            previousEnd = end;
        }
        return true;
    }

    private static int ReadUInt16(byte[] data, int offset) => (data[offset] << 8) | data[offset + 1];

    private static int ReadUInt24(byte[] data, int offset) =>
        (data[offset] << 16) | (data[offset + 1] << 8) | data[offset + 2];

    private static uint ReadUInt32(byte[] data, int offset) =>
        ((uint)data[offset] << 24)
        | ((uint)data[offset + 1] << 16)
        | ((uint)data[offset + 2] << 8)
        | data[offset + 3];
}
