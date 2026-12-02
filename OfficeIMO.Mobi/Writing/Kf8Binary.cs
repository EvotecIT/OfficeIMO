using System.Buffers.Binary;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Mobi;

internal static class Kf8Binary {
    internal const int TextRecordSize = 4096;
    internal static readonly Encoding Utf8 = new UTF8Encoding(false, true);

    internal static void Word(byte[] buffer, int offset, int value) =>
        BinaryPrimitives.WriteUInt16BigEndian(buffer.AsSpan(offset), checked((ushort)value));

    internal static void Number(byte[] buffer, int offset, int value) =>
        BinaryPrimitives.WriteInt32BigEndian(buffer.AsSpan(offset), value);

    internal static byte[] Header(string signature, int length) {
        var buffer = new byte[length];
        Encoding.ASCII.GetBytes(signature).CopyTo(buffer, 0);
        return buffer;
    }

    internal static void Append(Stream stream, byte[] bytes) => stream.Write(bytes, 0, bytes.Length);

    internal static void Variable(Stream stream, int number) {
        int shift = 0;
        for (int remaining = number >> 7; remaining != 0; remaining >>= 7) shift += 7;
        for (; shift > 0; shift -= 7) stream.WriteByte((byte)((number >> shift) & 127));
        stream.WriteByte((byte)((number & 127) | 128));
    }

    internal static string Base32(int value, int width) {
        var chars = new char[width];
        const string digits = "0123456789ABCDEFGHIJKLMNOPQRSTUV";
        for (int i = width - 1; i >= 0; i--) {
            chars[i] = digits[value & 31];
            value >>= 5;
        }
        if (value != 0) throw new ArgumentOutOfRangeException(nameof(value));
        return new string(chars);
    }

    internal static void WriteDatabase(Stream destination, string title, IReadOnlyList<byte[]> records,
        long maximumOutputBytes, CancellationToken token) {
        if (records.Count > 16_384)
            throw new InvalidDataException("AZW3 exceeds the supported Palm record count.");
        var directory = new byte[78 + records.Count * 8 + 2];
        // Palm names are null-terminated and must fit in 32 bytes. Keep whole UTF-8 characters.
        byte[] name = Utf8.GetBytes(title);
        int size = Math.Min(name.Length, 31);
        while (size < name.Length && (name[size] & 0xC0) == 0x80) size--;
        Array.Copy(name, directory, size);
        Encoding.ASCII.GetBytes("BOOKMOBI").CopyTo(directory, 60);
        Number(directory, 68, 2 * records.Count + 1);
        Word(directory, 76, records.Count);
        long total = directory.Length + records.Sum(record => (long)record.Length);
        if (total > maximumOutputBytes)
            throw OfficeOutputLimit.Create($"The AZW3 output exceeds the configured limit of {maximumOutputBytes} bytes.");
        int position = directory.Length;
        for (int i = 0; i < records.Count; i++) {
            Number(directory, 78 + i * 8, position);
            Number(directory, 82 + i * 8, 2 * i);
            position += records[i].Length;
        }
        OfficeStreamWriter.CopyBytes(destination, directory, token);
        foreach (byte[] record in records) OfficeStreamWriter.CopyBytes(destination, record, token);
    }
}
