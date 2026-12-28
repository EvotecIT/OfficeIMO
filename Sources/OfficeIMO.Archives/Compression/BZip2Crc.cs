using System.Buffers.Binary;

namespace OfficeIMO.Archives.Compression;

/// <summary>CRC-32/BZIP2 and the rotate-and-XOR sequence that covers all blocks in a member.</summary>
internal static class BZip2Crc {
    private const uint Polynomial = 0x04C11DB7;
    private const int Slices = 8;
    // The checksum change of each byte value, then of each value with one to seven zero bytes after it.
    private static readonly uint[] Table = CreateTable();

    internal static uint Begin() => uint.MaxValue;

    internal static uint Append(uint crc, byte[] buffer, int offset, int count) {
        uint[] table = Table;
        var data = new ReadOnlySpan<byte>(buffer, offset, count);
        for (; data.Length >= Slices; data = data.Slice(Slices)) {
            uint high = crc ^ BinaryPrimitives.ReadUInt32BigEndian(data), low = BinaryPrimitives.ReadUInt32BigEndian(data.Slice(4));
            crc = table[7 * 256 + (int)(high >> 24)] ^ table[6 * 256 + (byte)(high >> 16)]
                ^ table[5 * 256 + (byte)(high >> 8)] ^ table[4 * 256 + (byte)high]
                ^ table[3 * 256 + (int)(low >> 24)] ^ table[2 * 256 + (byte)(low >> 16)]
                ^ table[256 + (byte)(low >> 8)] ^ table[(byte)low];
        }
        foreach (byte value in data) crc = (crc << 8) ^ table[(byte)((crc >> 24) ^ value)];
        return crc;
    }

    internal static uint Complete(uint crc) => ~crc;

    internal static uint Combine(uint combined, uint block) => ((combined << 1) | (combined >> 31)) ^ block;

    private static uint[] CreateTable() {
        var table = new uint[Slices * 256];
        for (uint value = 0; value < 256; value++) {
            uint crc = value << 24;
            for (int bit = 0; bit < 8; bit++)
                crc = (crc & 0x80000000) != 0 ? (crc << 1) ^ Polynomial : crc << 1;
            table[value] = crc;
        }
        for (int index = 256; index < table.Length; index++) {
            uint crc = table[index - 256];
            table[index] = (crc << 8) ^ table[crc >> 24];
        }
        return table;
    }
}