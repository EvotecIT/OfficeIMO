#if NET8_0_OR_GREATER
using System.Buffers;

namespace OfficeIMO.Core.Internal;

/// <summary>Collects output in pooled chunks and returns a detached byte array.</summary>
/// <remarks>The caller retains responsibility for output quotas. No pooled storage escapes the stream. Seeking back over
/// written bytes lets a writer patch headers in place, as a package writer does for entry sizes.</remarks>
internal sealed class OfficePooledWriteStream : Stream {
    private const int ChunkSize = 64 * 1024;
    private readonly List<byte[]> _chunks = new List<byte[]>();
    private int _length;
    private int _position;
    private bool _disposed;

    public override bool CanRead => false;
    public override bool CanSeek => !_disposed;
    public override bool CanWrite => !_disposed;
    public override long Length { get { EnsureOpen(); return _length; } }
    public override long Position {
        get { EnsureOpen(); return _position; }
        set => Seek(value, SeekOrigin.Begin);
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureOpen();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
        if (count > int.MaxValue - _position) throw new IOException("Stream was too long.");
        while (count > 0) {
            int chunkOffset = _position % ChunkSize;
            if (chunkOffset == 0 && _position == _chunks.Count * ChunkSize) AddChunk();
            int take = Math.Min(count, ChunkSize - chunkOffset);
            buffer.AsSpan(offset, take).CopyTo(_chunks[_position / ChunkSize].AsSpan(chunkOffset, take));
            _position += take;
            offset += take;
            count -= take;
        }
        if (_position > _length) _length = _position;
    }

    public override void WriteByte(byte value) {
        EnsureOpen();
        if (_position == int.MaxValue) throw new IOException("Stream was too long.");
        int offset = _position % ChunkSize;
        if (offset == 0 && _position == _chunks.Count * ChunkSize) AddChunk();
        _chunks[_position / ChunkSize][offset] = value;
        _position++;
        if (_position > _length) _length = _position;
    }

    /// <summary>Copies only produced bytes into storage owned by the caller.</summary>
    internal byte[] ToArray() {
        EnsureOpen();
        if (_length == 0) return Array.Empty<byte>();
        byte[] result = GC.AllocateUninitializedArray<byte>(_length);
        int offset = 0;
        foreach (byte[] chunk in _chunks) {
            int take = Math.Min(ChunkSize, _length - offset);
            chunk.AsSpan(0, take).CopyTo(result.AsSpan(offset, take));
            offset += take;
        }
        return result;
    }

    public override void Flush() => EnsureOpen();
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    /// <summary>Moves within the written bytes; the stream doesn't grow past its end by seeking.</summary>
    public override long Seek(long offset, SeekOrigin origin) {
        EnsureOpen();
        long target = origin switch {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => _position + offset,
            SeekOrigin.End => _length + offset,
            _ => throw new ArgumentOutOfRangeException(nameof(origin))
        };
        if (target < 0 || target > _length) throw new ArgumentOutOfRangeException(nameof(offset), "The position must stay within the written bytes.");
        _position = (int)target;
        return _position;
    }
    public override void SetLength(long value) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            _disposed = true;
            foreach (byte[] chunk in _chunks) ArrayPool<byte>.Shared.Return(chunk);
            _chunks.Clear();
            _length = 0;
            _position = 0;
        }
        base.Dispose(disposing);
    }

    private void AddChunk() {
        byte[] chunk = ArrayPool<byte>.Shared.Rent(ChunkSize);
        try {
            _chunks.Add(chunk);
        } catch {
            ArrayPool<byte>.Shared.Return(chunk);
            throw;
        }
    }

    private void EnsureOpen() => ObjectDisposedException.ThrowIf(_disposed, this);
}
#endif
