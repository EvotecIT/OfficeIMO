namespace OfficeIMO.Archives.Compression;

/// <summary>CRC-64 with the ECMA-182 polynomial in reflected form, as the xz format uses it.</summary>
/// <remarks>Eight bytes are folded in per step: table <c>k</c> holds each byte's remainder after <c>k</c> further zero
/// bytes, so the eight lookups of one little-endian word add up to eight byte-at-a-time steps.</remarks>
internal static class Crc64 {
    private const ulong Polynomial = 0xC96C5795D7870F42UL;
    private static readonly ulong[] Table = CreateTable();

    internal static ulong Begin() => ulong.MaxValue;

    internal static ulong Append(ulong crc, byte[] data, int offset, int count) {
        ulong[] table = Table;
        int index = offset, end = offset + count;
        for (; index <= end - 8; index += 8) {
            ulong value = crc ^ ArchiveLittleEndian.Read64(data, index);
            crc = table[1792 + (int)(value & 0xFF)] ^ table[1536 + (int)((value >> 8) & 0xFF)] ^
                table[1280 + (int)((value >> 16) & 0xFF)] ^ table[1024 + (int)((value >> 24) & 0xFF)] ^
                table[768 + (int)((value >> 32) & 0xFF)] ^ table[512 + (int)((value >> 40) & 0xFF)] ^
                table[256 + (int)((value >> 48) & 0xFF)] ^ table[(int)(value >> 56)];
        }
        for (; index < end; index++)
            crc = table[(byte)(crc ^ data[index])] ^ (crc >> 8);
        return crc;
    }

    internal static ulong Complete(ulong crc) => ~crc;

    internal static ulong Compute(byte[] data, int offset, int count) => Complete(Append(Begin(), data, offset, count));

    private static ulong[] CreateTable() {
        var table = new ulong[8 * 256];
        for (uint value = 0; value < 256; value++) {
            ulong crc = value;
            for (int bit = 0; bit < 8; bit++) crc = (crc & 1) != 0 ? (crc >> 1) ^ Polynomial : crc >> 1;
            table[value] = crc;
        }
        for (int index = 256; index < table.Length; index++) {
            ulong previous = table[index - 256];
            table[index] = (previous >> 8) ^ table[(byte)previous];
        }
        return table;
    }
}
