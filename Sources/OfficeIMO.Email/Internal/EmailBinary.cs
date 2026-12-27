using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Reads and writes the little-endian values of the Outlook formats.</summary>
internal static class EmailBinary {
    internal static ushort ReadUInt16(byte[] bytes, int offset) {
        Ensure(bytes, offset, 2);
        return (ushort)(bytes[offset] | (bytes[offset + 1] << 8));
    }

    internal static short ReadInt16(byte[] bytes, int offset) => unchecked((short)ReadUInt16(bytes, offset));

    internal static uint ReadUInt32(byte[] bytes, int offset) {
        Ensure(bytes, offset, 4);
        return (uint)(bytes[offset] | (bytes[offset + 1] << 8) | (bytes[offset + 2] << 16) | (bytes[offset + 3] << 24));
    }

    internal static int ReadInt32(byte[] bytes, int offset) => unchecked((int)ReadUInt32(bytes, offset));

    internal static ulong ReadUInt64(byte[] bytes, int offset) {
        return ReadUInt32(bytes, offset) | ((ulong)ReadUInt32(bytes, offset + 4) << 32);
    }

    internal static long ReadInt64(byte[] bytes, int offset) => unchecked((long)ReadUInt64(bytes, offset));

    internal static float ReadSingle(byte[] bytes, int offset) {
        byte[] value = Slice(bytes, offset, 4);
        if (!BitConverter.IsLittleEndian) Array.Reverse(value);
        return BitConverter.ToSingle(value, 0);
    }

    internal static double ReadDouble(byte[] bytes, int offset) {
        byte[] value = Slice(bytes, offset, 8);
        if (!BitConverter.IsLittleEndian) Array.Reverse(value);
        return BitConverter.ToDouble(value, 0);
    }

    internal static byte[] Slice(byte[] bytes, int offset, int count) {
        Ensure(bytes, offset, count);
        byte[] result = new byte[count];
        Buffer.BlockCopy(bytes, offset, result, 0, count);
        return result;
    }

    /// <summary>Decodes UTF-16 text without its trailing nulls.</summary>
    internal static string ReadUnicode(byte[] bytes) {
        int length = bytes.Length - bytes.Length % 2;
        while (length > 0 && bytes[length - 1] == 0 && bytes[length - 2] == 0) length -= 2;
        return OfficeCompoundFileReader.ReadUtf16(bytes, 0, length);
    }

    internal static void WriteUInt16(byte[] bytes, int offset, int value) {
        Ensure(bytes, offset, 2);
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
    }

    internal static void WriteUInt32(byte[] bytes, int offset, uint value) {
        Ensure(bytes, offset, 4);
        bytes[offset] = (byte)value;
        bytes[offset + 1] = (byte)(value >> 8);
        bytes[offset + 2] = (byte)(value >> 16);
        bytes[offset + 3] = (byte)(value >> 24);
    }

    internal static void WriteUInt64(byte[] bytes, int offset, ulong value) {
        WriteUInt32(bytes, offset, unchecked((uint)value));
        WriteUInt32(bytes, offset + 4, unchecked((uint)(value >> 32)));
    }

    internal static void WriteUInt16(Stream output, int value) {
        output.WriteByte((byte)value);
        output.WriteByte((byte)(value >> 8));
    }

    internal static void WriteUInt32(Stream output, uint value) {
        WriteUInt16(output, unchecked((ushort)value));
        WriteUInt16(output, unchecked((ushort)(value >> 16)));
    }

    internal static string CombinePath(string prefix, string name) {
        return string.IsNullOrEmpty(prefix) ? name : string.Concat(prefix, "/", name);
    }

    private static void Ensure(byte[] bytes, int offset, int count) {
        if (offset < 0 || count < 0 || offset > bytes.Length - count) throw new InvalidDataException("A structure ends before its last field.");
    }
}
