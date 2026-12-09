namespace OfficeIMO.Archives.Compression;

/// <summary>CRC-64 with the ECMA-182 polynomial in reflected form, initial and final value all ones (CRC-64/XZ): the
/// check of xz blocks.</summary>
/// <remarks>Eight bytes are folded in per step: table <c>k</c> holds each byte's remainder after <c>k</c> further zero
/// bytes, so the eight lookups of one little-endian word add up to eight byte-at-a-time steps.</remarks>
public sealed class Crc64 {
    private const ulong Polynomial = 0xC96C5795D7870F42UL;
    private static readonly ulong[] Table = CreateTable();

    private ulong _register = Begin();

    /// <summary>Adds <paramref name="data"/> to the checksum.</summary>
    /// <param name="data">The next bytes of the input.</param>
    public void Append(ReadOnlySpan<byte> data) => _register = Append(_register, data);

    /// <summary>Discards the appended data.</summary>
    public void Reset() => _register = Begin();

    /// <summary>Returns the checksum of everything appended so far, without changing the state.</summary>
    /// <returns>The checksum.</returns>
    public ulong GetCurrentHash() => Complete(_register);

    /// <summary>Computes the checksum of <paramref name="data"/>.</summary>
    /// <param name="data">The bytes to check.</param>
    /// <returns>The checksum.</returns>
    public static ulong Hash(ReadOnlySpan<byte> data) => Complete(Append(Begin(), data));

    internal static ulong Begin() => ulong.MaxValue;

    internal static ulong Append(ulong crc, byte[] data, int offset, int count) =>
        Append(crc, new ReadOnlySpan<byte>(data, offset, count));

    private static ulong Append(ulong crc, ReadOnlySpan<byte> data) {
        ulong[] table = Table;
        int index = 0, end = data.Length;
        for (; index <= end - 8; index += 8) {
            ulong value = crc ^ System.Buffers.Binary.BinaryPrimitives.ReadUInt64LittleEndian(data.Slice(index));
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
