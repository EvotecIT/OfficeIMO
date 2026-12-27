using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email.Store;

/// <summary>Decodes Lotus multi-byte text (LMBCS) and Notes date values.</summary>
internal static class NsfText {
    private const char Unknown = '\uFFFD';
    private const int DefaultCodePage = 850;
    private const int HundredthsPerDay = 24 * 60 * 60 * 100;
    private const int JulianDayOfUnixEpoch = 2440588;

    internal static string Decode(byte[] bytes, int offset, int count) {
        bool ignored = false;
        return Decode(bytes, offset, count, ref ignored);
    }

    /// <summary>Decodes text and sets <paramref name="hasUnknown"/> when a character has no known mapping.</summary>
    internal static string Decode(byte[] bytes, int offset, int count, ref bool hasUnknown) {
        var text = new StringBuilder(count);
        int end = offset + count;
        while (offset < end) {
            byte value = bytes[offset];
            if (value >= 0x20 || value == 0 || value == '\t' || value == '\n' || value == '\r') {
                int start = offset;
                while (offset < end && bytes[offset] >= 0x80) offset++;
                if (offset > start) text.Append(GetEncoding(DefaultCodePage).GetString(bytes, start, offset - start));
                else {
                    offset++;
                    // Text values separate lines with a zero byte.
                    text.Append(value == 0 ? '\n' : (char)value);
                }
                continue;
            }
            int length = AppendGroup(bytes, offset, end, text);
            if (length == 0) {
                hasUnknown = true;
                text.Append(Unknown);
                length = value < 0x10 ? 2 : value < 0x15 ? 3 : 1;
            }
            offset += Math.Min(length, end - offset);
        }
        return text.ToString();
    }

    /// <summary>Decodes a point in time, or returns null. An impossible value is damaged, one without a date is not.</summary>
    internal static DateTimeOffset? DecodeTime(byte[] bytes, int offset, out bool isDamaged) {
        isDamaged = false;
        if (offset > bytes.Length - 8) return null;
        uint time = EmailBinary.ReadUInt32(bytes, offset);
        uint date = EmailBinary.ReadUInt32(bytes, offset + 4);
        long day = date & 0xFFFFFF;
        if (date == uint.MaxValue || day == 0xFFFFFF || day == 0) return null;
        if (time == uint.MaxValue) time = 0;
        long days = day - JulianDayOfUnixEpoch;
        // Year 1 and year 9999 bound the values .NET can hold.
        isDamaged = time >= HundredthsPerDay || days < -719162 || days > 2932896;
        if (isDamaged) return null;
        return new DateTimeOffset(1970, 1, 1, 0, 0, 0, TimeSpan.Zero).AddDays(days).AddMilliseconds(time * 10d);
    }

    /// <summary>Appends one character with a group prefix and returns its stored length, or zero when it is unknown.</summary>
    private static int AppendGroup(byte[] bytes, int offset, int end, StringBuilder text) {
        byte group = bytes[offset];
        if (offset + 1 >= end) return 0;
        byte first = bytes[offset + 1];
        if (group == 0x0F) {
            // Control characters below 0x20 are moved up by 0x20. Those from 0x80 on are stored as they are.
            if (first < 0x20 || first >= 0x40 && first < 0x80 || first >= 0xA0) return 0;
            text.Append((char)(first < 0x40 ? first - 0x20 : first));
            return 2;
        }
        if (group == 0x14) {
            if (offset + 2 >= end) return 0;
            byte second = bytes[offset + 2];
            // A code unit with a zero low byte is stored with its high byte last.
            text.Append(first == 0xF6 ? (char)(second << 8) : (char)(first << 8 | second));
            return 3;
        }
        if (group >= 0x10 && group <= 0x13) {
            if (offset + 2 >= end) return 0;
            int codePage = group == 0x10 ? 932 : group == 0x11 ? 949 : group == 0x12 ? 950 : 936;
            return first == group
                ? AppendCodePage(bytes, offset + 2, 1, codePage, text) ? 3 : 0
                : AppendCodePage(bytes, offset + 1, 2, codePage, text) ? 3 : 0;
        }
        if (first < 0x80 || group == 0x02) {
            char character = first < 0x80 ? OfficeLmbcsCharacterData.Extra(group, first) : OfficeLmbcsCharacterData.Greek(first);
            if (character == OfficeLmbcsCharacterData.Unassigned) return 0;
            text.Append(character);
            return 2;
        }
        int singleByteCodePage = group switch {
            0x01 => DefaultCodePage,
            0x03 => 1255,
            0x04 => 1256,
            0x05 => 1251,
            0x06 => 852,
            0x08 => 1254,
            0x0B => 874,
            _ => 0
        };
        return singleByteCodePage != 0 && AppendCodePage(bytes, offset + 1, 1, singleByteCodePage, text) ? 2 : 0;
    }

    private static bool AppendCodePage(byte[] bytes, int offset, int count, int codePage, StringBuilder text) {
        string value = GetEncoding(codePage).GetString(bytes, offset, count);
        if (value.Length == 0 || value.IndexOf(Unknown) >= 0) return false;
        // .NET returns a control or private-use character for a single byte that its code page does not assign.
        if (count == 1 && (value[0] >= '\u0080' && value[0] < '\u00A0' || value[0] >= '\uE000' && value[0] <= '\uF8FF')) return false;
        text.Append(value);
        return true;
    }

    private static Encoding GetEncoding(int codePage) => OfficeCodePages.GetEncoding(codePage);
}
