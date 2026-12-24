using System.Text;

namespace OfficeIMO.Data.Parquet;

internal static class Wire {
    internal static readonly Encoding Utf8 = new UTF8Encoding(false, true);

    /// <summary>Decodes text from a file, reporting bytes that are not UTF-8 like any other damage.</summary>
    internal static string Text(byte[] bytes) {
        try {
            return Utf8.GetString(bytes);
        } catch (DecoderFallbackException exception) {
            throw new InvalidDataException("Invalid Parquet data. A text value is not valid UTF-8.", exception);
        }
    }

    internal static InvalidDataException Invalid(string detail) => new InvalidDataException("Invalid Parquet data. " + detail);

    internal static int Count(ulong number, int limit) =>
        limit >= 0 && number <= (ulong)limit ? (int)number : throw Invalid("A count or byte length exceeds its limit.");

    internal static ulong ReadUInt(Stream stream, int width) {
        ulong result = 0;
        for (int i = 0; i < width; i++) result |= (ulong)Byte(stream) << (8 * i);
        return result;
    }

    internal static void WriteUInt(Stream stream, ulong number, int width) {
        for (int i = 0; i < width; i++) stream.WriteByte((byte)(number >> (8 * i)));
    }

    internal static int Byte(Stream stream) {
        int value = stream.ReadByte();
        return value >= 0 ? value : throw Invalid("Unexpected end of input.");
    }

    internal static ulong VarUInt(Stream stream) {
        ulong result = 0;
        for (int shift = 0; shift < 64; shift += 7) {
            int value = Byte(stream);
            if (shift == 63 && value > 1) throw Invalid("An integer overflows 64 bits.");
            result |= (ulong)(value & 127) << shift;
            if (value < 128) return result;
        }
        throw Invalid("Invalid variable-length integer.");
    }

    internal static void VarUInt(Stream stream, ulong value) {
        while (value >= 128) {
            stream.WriteByte((byte)(value | 128));
            value >>= 7;
        }
        stream.WriteByte((byte)value);
    }

    internal static long ZigZag(Stream stream) {
        ulong number = VarUInt(stream);
        return (long)(number >> 1) ^ -(long)(number & 1);
    }

    internal static void ZigZag(Stream stream, long value) => VarUInt(stream, (ulong)((value << 1) ^ (value >> 63)));

    internal static byte[] Bytes(Stream stream, int length, CancellationToken token = default) {
        if (length < 0 || (stream.CanSeek && length > stream.Length - stream.Position))
            throw Invalid("A byte range exceeds the available input.");
        var result = new byte[length];
        int offset = 0;
        while (offset < result.Length) {
            token.ThrowIfCancellationRequested();
            int read = stream.Read(result, offset, Math.Min(65536, result.Length - offset));
            if (read == 0) throw Invalid("Unexpected end of input.");
            offset += read;
        }
        return result;
    }

    internal static MemoryStream View(byte[] data, int offset, int length) {
        if (offset < 0 || length < 0 || offset > data.Length - length) throw Invalid("A page section exceeds its bounds.");
        // Publicly visible, so fixed-width value runs can be decoded in place.
        return new MemoryStream(data, offset, length, false, true);
    }

    internal static MemoryStream View(byte[] data) => View(data, 0, data.Length);

    /// <summary>Returns the next bytes of a stream as an array and offset, without copying when the stream is a visible buffer.</summary>
    internal static (byte[] Data, int Offset) Span(Stream stream, int length, CancellationToken token) {
        if (stream is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> buffer)) {
            if (length < 0 || length > memory.Length - memory.Position) throw Invalid("A byte range exceeds the available input.");
            int offset = buffer.Offset + (int)memory.Position;
            memory.Position += length;
            return (buffer.Array!, offset);
        }
        return (Bytes(stream, length, token), 0);
    }
}

// Gives Compact Protocol page headers their own read boundary on a shared seekable file.
internal sealed class HeaderWindow : Stream {
    private readonly Stream _source;
    private readonly long _start;
    private readonly long _length;
    private readonly CancellationToken _token;

    internal HeaderWindow(Stream source, long length, CancellationToken token) {
        _source = source;
        _start = source.Position;
        _length = length;
        _token = token;
    }

    public override bool CanRead => true;
    public override bool CanSeek => true;
    public override bool CanWrite => false;
    public override long Length => _length;
    public override long Position { get => _source.Position - _start; set => throw new NotSupportedException(); }
    public override int ReadByte() {
        _token.ThrowIfCancellationRequested();
        return Position < Length ? _source.ReadByte() : -1;
    }
    public override int Read(byte[] buffer, int offset, int count) {
        _token.ThrowIfCancellationRequested();
        return _source.Read(buffer, offset, (int)Math.Min(count, Length - Position));
    }
    public override void Flush() => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
