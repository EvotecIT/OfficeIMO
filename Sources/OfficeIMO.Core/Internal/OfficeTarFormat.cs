using System.Globalization;
#if NET8_0_OR_GREATER
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Core.Internal;

/// <summary>TAR header blocks and pax records: checksums, octal and base-256 numbers, names and times. Readers and writers of
/// TAR-based formats build on it and add their own limits and member handling. Malformed input throws
/// <see cref="InvalidDataException"/>.</summary>
internal static partial class OfficeTarFormat {
    internal const int Block = 512;

    /// <summary>Whether the bytes start with a member header that has a valid checksum.</summary>
    internal static bool IsHeader(byte[] block, int length) {
        if (length < Block) return false;
        return HasValidChecksum(block) && (HasUstarMagic(block) || block[0] != 0);
    }

    internal static bool IsZeroBlock(byte[] block, int offset = 0) {
        for (int index = 0; index < Block; index++) if (block[offset + index] != 0) return false;
        return true;
    }

    internal static int FieldLength(byte[] block, int offset, int length) {
        int end = Array.IndexOf(block, (byte)0, offset, length);
        return end < 0 ? length : end - offset;
    }

    private static string StoredKey(byte[] bytes, int offset, int count) {
        var characters = new char[count];
        for (int index = 0; index < count; index++) characters[index] = (char)bytes[offset + index];
        return new string(characters);
    }

    private static bool ChecksumMatches(byte[] block, long stored) {
        // The checksum field itself counts as spaces. Old producers summed signed bytes.
        long sum = SumBytes(block) + 8 * ' ', high = 0;
        for (int index = 148; index < 156; index++) sum -= block[index];
        if (stored == sum) return true;
        for (int index = 0; index < Block; index++) if (block[index] >= 0x80 && (index < 148 || index >= 156)) high++;
        return stored == sum - 256 * high;
    }

    private static long SumBytes(byte[] block) {
#if NET8_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            // 64 additions of at most 255 to each of the eight counters stay below 65,536.
            Vector128<ushort> sums = Vector128<ushort>.Zero;
            for (int offset = 0; offset < Block; offset += Vector128<byte>.Count) {
                Vector128<byte> bytes = Vector128.Create(block, offset);
                sums += Vector128.WidenLower(bytes) + Vector128.WidenUpper(bytes);
            }
            return Vector128.Sum(Vector128.WidenLower(sums) + Vector128.WidenUpper(sums));
        }
#endif
        long sum = 0;
        for (int index = 0; index < Block; index++) sum += block[index];
        return sum;
    }

    internal static long ParseNumber(byte[] block, int offset, int length, string field) {
        if ((block[offset] & 0x80) != 0) {
            // GNU base-256: big-endian two's complement with the marker bit in the first byte.
            bool negative = (block[offset] & 0x40) != 0;
            long value = negative ? -1 : 0;
            for (int index = 0; index < length; index++) {
                byte part = index == 0 ? (byte)(negative ? block[offset] | 0x80 : block[offset] & 0x7f) : block[offset + index];
                if (index < length - 8 && part != (negative ? 0xff : 0))
                    throw new InvalidDataException("The TAR " + field + " field overflows.");
                value = value << 8 | part;
            }
            // A sign that does not survive means that dropped bytes carried part of the value.
            if (negative != value < 0) throw new InvalidDataException("The TAR " + field + " field overflows.");
            return value;
        }
        if (!TryParseOctal(block, offset, length, out long result)) throw new InvalidDataException("The TAR " + field + " field is not octal.");
        return result;
    }

    internal static bool TryParseOctal(byte[] block, int offset, int length, out long value) {
        value = 0;
        int index = offset, end = offset + length;
        while (index < end && (block[index] == ' ' || block[index] == 0)) index++;
        for (; index < end && block[index] >= '0' && block[index] <= '7'; index++) {
            if (value > long.MaxValue >> 3) return false;
            value = value << 3 | (long)(block[index] - '0');
        }
        for (; index < end; index++) if (block[index] != ' ' && block[index] != 0) return false;
        return true;
    }

    internal static long ParseDecimal(string text, string field) {
        if (text.Length == 0 || text.Length > 19 || text.Any(character => character < '0' || character > '9')
            || !long.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out long value))
            throw new InvalidDataException("The pax " + field + " value is not a nonnegative decimal number.");
        return value;
    }

    internal static DateTimeOffset? ParseTime(string text) {
        int dot = text.IndexOf('.');
        string whole = dot < 0 ? text : text.Substring(0, dot);
        bool negative = whole.StartsWith("-", StringComparison.Ordinal);
        string digits = negative ? whole.Substring(1) : whole;
        string fraction = dot < 0 ? string.Empty : text.Substring(dot + 1);
        if (digits.Length == 0 || digits.Length > 18 || digits.Any(character => character < '0' || character > '9')
            || fraction.Any(character => character < '0' || character > '9'))
            throw new InvalidDataException("The pax mtime value is malformed.");
        long seconds = long.Parse(digits, NumberStyles.None, CultureInfo.InvariantCulture);
        DateTimeOffset? time = ToTime(negative ? -seconds : seconds);
        if (time == null || fraction.Length == 0) return time;
        long ticks = long.Parse((fraction + "0000000").Substring(0, 7), NumberStyles.None, CultureInfo.InvariantCulture);
        try { return negative ? time.Value.AddTicks(-ticks) : time.Value.AddTicks(ticks); }
        catch (ArgumentOutOfRangeException) { return null; }
    }

    internal static DateTimeOffset? ToTime(long seconds) =>
        seconds < -62135596800L || seconds > 253402300799L ? null : DateTimeOffset.FromUnixTimeSeconds(seconds);

    /// <summary>Finds the pax record at <paramref name="offset"/> and moves the offset past it. Returns false at the end of the
    /// records. The key maps each stored byte to one character.</summary>
    internal static bool NextPaxRecord(byte[] data, ref int offset, out string key, out int valueStart, out int valueCount) {
        key = string.Empty; valueStart = 0; valueCount = 0;
        if (offset >= data.Length) return false;
        if (data[offset] == 0) {
            for (int index = offset; index < data.Length; index++)
                if (data[index] != 0) throw new InvalidDataException("A pax header has data after its records.");
            offset = data.Length;
            return false;
        }
        int space = Array.IndexOf(data, (byte)' ', offset);
        if (space <= offset || space - offset > 19) throw new InvalidDataException("A pax record length is malformed.");
        long recordLength = 0;
        for (int index = offset; index < space; index++) {
            if (data[index] < '0' || data[index] > '9') throw new InvalidDataException("A pax record length is malformed.");
            recordLength = recordLength * 10 + (data[index] - '0');
        }
        if (recordLength < space - offset + 3 || recordLength > data.Length - offset || data[offset + recordLength - 1] != '\n')
            throw new InvalidDataException("A pax record is malformed.");
        int end = offset + (int)recordLength - 1;
        int equals = Array.IndexOf(data, (byte)'=', space + 1, end - space - 1);
        if (equals <= space + 1) throw new InvalidDataException("A pax record has no key.");
        key = StoredKey(data, space + 1, equals - space - 1);
        valueStart = equals + 1;
        valueCount = end - valueStart;
        offset = end + 1;
        return true;
    }

    /// <summary>Finds the member name in a header block, joined with the ustar prefix when there is one.</summary>
    internal static void ReadName(byte[] block, out byte[] bytes, out int count) {
        count = FieldLength(block, 0, 100);
        bytes = block;
        if (!IsPosix(block) || block[345] == 0) return;
        int prefix = FieldLength(block, 345, 155);
        bytes = new byte[prefix + 1 + count];
        Buffer.BlockCopy(block, 345, bytes, 0, prefix);
        bytes[prefix] = (byte)'/';
        Buffer.BlockCopy(block, 0, bytes, prefix + 1, count);
        count = bytes.Length;
    }

    /// <summary>Whether the block has the POSIX magic, so its prefix field is part of the name. GNU headers use it otherwise.</summary>
    internal static bool IsPosix(byte[] block) => HasUstarMagic(block) && block[262] == 0;

    internal static bool HasUstarMagic(byte[] block) =>
        block[257] == 'u' && block[258] == 's' && block[259] == 't' && block[260] == 'a' && block[261] == 'r';

    internal static bool HasValidChecksum(byte[] block) => TryParseOctal(block, 148, 8, out long stored) && ChecksumMatches(block, stored);
}
