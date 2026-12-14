using System.Buffers.Binary;
using System.Globalization;
using System.Text;

namespace OfficeIMO.Archives;

/// <summary>Numeric fields and timestamps shared by the ECMA-119 reader and writer.</summary>
internal static class Iso9660Wire {
    internal const int Sector = 2048;
    internal const int FirstDescriptor = 16 * Sector;
    internal const string FormatName = "ISO 9660";
    internal static readonly UTF8Encoding RockRidgeEncoding = new(false, true);

    internal static bool HasIdentifier(ReadOnlySpan<byte> b) =>
        b[0] == 'C' && b[1] == 'D' && b[2] == '0' && b[3] == '0' && b[4] == '1';

    internal static uint Both32(ReadOnlySpan<byte> bytes, long offset) {
        uint value = BinaryPrimitives.ReadUInt32LittleEndian(bytes);
        if (value != BinaryPrimitives.ReadUInt32BigEndian(bytes.Slice(4))) throw Corrupt(offset, "matching 32-bit byte orders");
        return value;
    }

    internal static ushort Both16(ReadOnlySpan<byte> bytes, long offset) {
        ushort value = BinaryPrimitives.ReadUInt16LittleEndian(bytes);
        if (value != BinaryPrimitives.ReadUInt16BigEndian(bytes.Slice(2))) throw Corrupt(offset, "matching 16-bit byte orders");
        return value;
    }

    internal static void Both32(Span<byte> bytes, uint value) {
        BinaryPrimitives.WriteUInt32LittleEndian(bytes, value);
        BinaryPrimitives.WriteUInt32BigEndian(bytes.Slice(4), value);
    }

    internal static void Both16(Span<byte> bytes, ushort value) {
        BinaryPrimitives.WriteUInt16LittleEndian(bytes, value);
        BinaryPrimitives.WriteUInt16BigEndian(bytes.Slice(2), value);
    }

    internal static long RoundUp(long value, int block = Sector) => (value + block - 1) / block * block;
    internal static bool AllZero(ReadOnlySpan<byte> bytes) {
        foreach (byte value in bytes) if (value != 0) return false;
        return true;
    }

    internal static OfficeInvalidFileException Corrupt(long offset, string expected) => ArchiveCorruption.Create(FormatName, offset, expected);

    internal static string Name(ReadOnlySpan<byte> bytes, bool joliet, long offset) {
        if (bytes.IsEmpty || joliet && (bytes.Length & 1) != 0) throw Corrupt(offset, "a complete file identifier");
        var chars = new char[joliet ? bytes.Length / 2 : bytes.Length];
        for (int i = 0; i < chars.Length; i++) {
            int value = joliet ? BinaryPrimitives.ReadUInt16BigEndian(bytes.Slice(i * 2)) : bytes[i];
            if (value == 0 || !joliet && value > 127)
                throw Corrupt(offset + (joliet ? i * 2 : i), joliet ? "a non-NUL UCS-2 character" : "a non-NUL ASCII character");
            chars[i] = (char)value;
        }
        // Windows mastering tools write Joliet names as UTF-16, so emoji and CJK Extension B characters arrive as
        // surrogate pairs. Only a lone surrogate is malformed.
        for (int i = 0; i < chars.Length; i++) {
            if (char.IsHighSurrogate(chars[i]) && i + 1 < chars.Length && char.IsLowSurrogate(chars[i + 1])) { i++; continue; }
            if (char.IsSurrogate(chars[i])) throw Corrupt(offset + i * 2, "a non-NUL UCS-2 character or a UTF-16 surrogate pair");
        }
        return new string(chars);
    }

    internal static DateTimeOffset? ReadTime(ReadOnlySpan<byte> data, long offset, bool longForm = false) {
        if (AllZero(data)) return null;
        int year, month, day, hour, minute, second, hundredths = 0;
        if (longForm) {
            year = Digits(data.Slice(0, 4), offset);
            month = Digits(data.Slice(4, 2), offset + 4);
            day = Digits(data.Slice(6, 2), offset + 6);
            hour = Digits(data.Slice(8, 2), offset + 8);
            minute = Digits(data.Slice(10, 2), offset + 10);
            second = Digits(data.Slice(12, 2), offset + 12);
            hundredths = Digits(data.Slice(14, 2), offset + 14);
            if ((year | month | day | hour | minute | second | hundredths | data[16]) == 0) return null;
        } else {
            year = 1900 + data[0]; month = data[1]; day = data[2]; hour = data[3]; minute = data[4]; second = data[5];
        }
        int quarters = unchecked((sbyte)data[data.Length - 1]);
        if (quarters is < -48 or > 52) throw Corrupt(offset + data.Length - 1, "an ISO 9660 time zone within -12 to +13 hours");
        try {
            return new DateTimeOffset(year, month, day, hour, minute, second, hundredths * 10, TimeSpan.FromMinutes(quarters * 15));
        } catch (ArgumentException error) {
            throw ArchiveCorruption.Create(FormatName, offset, "a valid calendar time", error);
        }
    }

    private static int Digits(ReadOnlySpan<byte> bytes, long offset) {
        int value = 0;
        foreach (byte digit in bytes) {
            if (digit is < (byte)'0' or > (byte)'9') throw Corrupt(offset, "ASCII decimal timestamp digits");
            value = value * 10 + digit - '0';
        }
        return value;
    }

    internal static void WriteTime(Span<byte> bytes, DateTimeOffset time, bool longForm = false) {
        time = time.ToUniversalTime();
        if (longForm) {
            Encoding.ASCII.GetBytes(time.ToString("yyyyMMddHHmmssff", CultureInfo.InvariantCulture)).AsSpan().CopyTo(bytes);
        } else {
            if (time.Year is < 1900 or > 2155)
                throw new ArgumentOutOfRangeException(nameof(time), "ISO 9660 directory times require UTC years 1900 through 2155.");
            bytes[0] = (byte)(time.Year - 1900);
            bytes[1] = (byte)time.Month; bytes[2] = (byte)time.Day; bytes[3] = (byte)time.Hour;
            bytes[4] = (byte)time.Minute; bytes[5] = (byte)time.Second;
        }
        bytes[bytes.Length - 1] = 0;
    }
}
