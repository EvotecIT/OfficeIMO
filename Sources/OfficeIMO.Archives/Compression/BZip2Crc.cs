namespace OfficeIMO.Archives.Compression;

/// <summary>CRC-32/BZIP2 and the rotate-and-XOR sequence that covers all blocks in a member.</summary>
internal static class BZip2Crc {
    private const uint Polynomial = 0x04C11DB7;
    private static readonly uint[] Table = CreateTable();

    internal static uint Begin() => uint.MaxValue;

    internal static uint Append(uint crc, byte[] buffer, int offset, int count) {
        for (int index = offset, end = offset + count; index < end; index++)
            crc = (crc << 8) ^ Table[(byte)((crc >> 24) ^ buffer[index])];
        return crc;
    }

    internal static uint Complete(uint crc) => ~crc;

    internal static uint Combine(uint combined, uint block) => ((combined << 1) | (combined >> 31)) ^ block;

    private static uint[] CreateTable() {
        var table = new uint[256];
        for (uint value = 0; value < table.Length; value++) {
            uint crc = value << 24;
            for (int bit = 0; bit < 8; bit++)
                crc = (crc & 0x80000000) != 0 ? (crc << 1) ^ Polynomial : crc << 1;
            table[value] = crc;
        }
        return table;
    }
}