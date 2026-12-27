namespace OfficeIMO.Email.Store;

internal static class PstBinary {
    internal static byte[] ReadAt(Stream stream, long offset, int count) =>
        ReadAt(stream, stream.Length, offset, count);

    /// <summary>Reads from a stream whose length the caller keeps, because a file asks the system for it every time.</summary>
    internal static byte[] ReadAt(Stream stream, long length, long offset, int count) {
        if (offset < 0 || count < 0 || offset > length - count) {
            throw new InvalidDataException("A PST structure points outside the source stream.");
        }
        var bytes = new byte[count];
        ReadInto(stream, length, offset, bytes, count);
        return bytes;
    }

    internal static void ReadInto(Stream stream, long length, long offset, byte[] buffer, int count) {
        if (offset < 0 || count < 0 || offset > length - count) {
            throw new InvalidDataException("A PST structure points outside the source stream.");
        }
        stream.Position = offset;
        int total = 0;
        while (total < count) {
            int read = stream.Read(buffer, total, count - total);
            if (read == 0) throw new EndOfStreamException();
            total += read;
        }
    }

    internal static void Ensure(byte[] bytes, int offset, int count) {
        if (offset < 0 || count < 0 || offset > bytes.Length - count) {
            throw new InvalidDataException("A PST structure is truncated.");
        }
    }

    internal static int Align(int value, int alignment) {
        if (alignment <= 0 || (alignment & (alignment - 1)) != 0) {
            throw new ArgumentOutOfRangeException(nameof(alignment));
        }
        return checked((value + alignment - 1) & ~(alignment - 1));
    }

    internal static ulong NormalizeBid(ulong bid) => bid & ~1UL;
}
