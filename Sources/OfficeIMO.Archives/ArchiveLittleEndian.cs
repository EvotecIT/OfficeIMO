namespace OfficeIMO.Archives;

/// <summary>Reads and writes validated little-endian fields on all archive target frameworks.</summary>
internal static class ArchiveLittleEndian {
    internal static ushort Read16(byte[] bytes, int offset) =>
        (ushort)(bytes[offset] | bytes[offset + 1] << 8);

    internal static uint Read32(byte[] bytes, int offset) =>
        (uint)(bytes[offset] | bytes[offset + 1] << 8 | bytes[offset + 2] << 16 | bytes[offset + 3] << 24);

    internal static ulong Read64(byte[] bytes, int offset) =>
        Read32(bytes, offset) | ((ulong)Read32(bytes, offset + 4) << 32);

    internal static void Write16(byte[] bytes, int offset, ushort value) {
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
    }

    internal static void Write32(byte[] bytes, int offset, uint value) {
        Write16(bytes, offset, (ushort)value);
        Write16(bytes, offset + 2, (ushort)(value >> 16));
    }

    internal static void Write64(byte[] bytes, int offset, ulong value) {
        Write32(bytes, offset, (uint)value);
        Write32(bytes, offset + 4, (uint)(value >> 32));
    }
}
