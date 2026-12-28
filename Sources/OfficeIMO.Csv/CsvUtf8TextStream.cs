#if NET8_0_OR_GREATER
using System.Buffers;
using System.Text.Unicode;

namespace OfficeIMO.Csv;

/// <summary>
/// Presents decoded text as UTF-8 bytes, encoded as they are read, so text input uses the same record reader as
/// files and streams.
/// </summary>
internal sealed class CsvUtf8TextStream : Stream
{
    private readonly string _text;
    private int _position;
    // The bytes of a character that did not fit the end of a caller's buffer.
    private readonly byte[] _pending = new byte[4];
    private int _pendingStart;
    private int _pendingEnd;

    private CsvUtf8TextStream(string text) => _text = text;

    /// <summary>
    /// Creates a stream over the text, or returns null when it holds an unpaired surrogate, which UTF-8 cannot
    /// represent and the UTF-16 readers keep.
    /// </summary>
    internal static CsvUtf8TextStream? TryCreate(string text)
    {
        ReadOnlySpan<char> remaining = text;
        while (true)
        {
            int surrogate = remaining.IndexOfAnyInRange('\uD800', '\uDFFF');
            if (surrogate < 0) return new CsvUtf8TextStream(text);
            if (surrogate + 1 >= remaining.Length || !char.IsSurrogatePair(remaining[surrogate], remaining[surrogate + 1])) return null;
            remaining = remaining.Slice(surrogate + 2);
        }
    }

    /// <summary>Opens the same text again from its start.</summary>
    internal Stream Reopen() => new CsvUtf8TextStream(_text);

    public override int Read(byte[] buffer, int offset, int count) => Read(buffer.AsSpan(offset, count));

    public override int Read(Span<byte> buffer)
    {
        if (buffer.IsEmpty) return 0;
        if (_pendingStart == _pendingEnd)
        {
            if (Encode(buffer) is var written && (written != 0 || _position == _text.Length)) return written;
            _pendingStart = 0;
            _pendingEnd = Encode(_pending);
        }

        int copied = Math.Min(buffer.Length, _pendingEnd - _pendingStart);
        _pending.AsSpan(_pendingStart, copied).CopyTo(buffer);
        _pendingStart += copied;
        return copied;
    }

    private int Encode(Span<byte> destination)
    {
        OperationStatus status = Utf8.FromUtf16(_text.AsSpan(_position), destination, out int read, out int written, replaceInvalidSequences: false);
        if (status is OperationStatus.InvalidData or OperationStatus.NeedMoreData) throw new InvalidOperationException("The text holds an unpaired surrogate.");
        _position += read;
        return written;
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
#endif
