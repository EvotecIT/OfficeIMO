namespace OfficeIMO.Pdf;

/// <summary>
/// A write-only buffer for a generated file whose final size is unknown. It keeps the bytes in fixed chunks below
/// the large object heap threshold and copies them once into the returned array, so a file of a few hundred
/// kilobytes does not regrow a doubling buffer onto the large object heap, which costs full collections.
/// </summary>
internal sealed class PdfChunkedOutputStream : Stream {
    private const int ChunkSize = 32 * 1024;
    private readonly List<byte[]> _chunks = new();
    private byte[]? _current;
    private int _currentLength;
    private long _length;

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => true;
    public override long Length => _length;
    public override long Position { get => _length; set => throw new NotSupportedException(); }
    public override void Flush() { }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Write(byte[] buffer, int offset, int count) {
        Guard.NotNull(buffer, nameof(buffer));
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        while (count > 0) {
            if (_current == null || _currentLength == _current.Length) {
                _current = new byte[ChunkSize];
                _chunks.Add(_current);
                _currentLength = 0;
            }
            int copied = Math.Min(count, _current.Length - _currentLength);
            Buffer.BlockCopy(buffer, offset, _current, _currentLength, copied);
            _currentLength += copied;
            _length += copied;
            offset += copied;
            count -= copied;
        }
    }

    public override void WriteByte(byte value) {
        if (_current == null || _currentLength == _current.Length) {
            _current = new byte[ChunkSize];
            _chunks.Add(_current);
            _currentLength = 0;
        }
        _current[_currentLength++] = value;
        _length++;
    }

    /// <summary>Copies the written bytes into one array.</summary>
    public byte[] ToArray(CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var result = new byte[checked((int)_length)];
        int position = 0;
        for (int index = 0; index < _chunks.Count; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            byte[] chunk = _chunks[index];
            int count = index == _chunks.Count - 1 ? _currentLength : chunk.Length;
            Buffer.BlockCopy(chunk, 0, result, position, count);
            position += count;
        }
        cancellationToken.ThrowIfCancellationRequested();
        return result;
    }
}
