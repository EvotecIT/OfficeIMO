using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>Reads a mailbox forward and can look at bytes further ahead without consuming them.</summary>
internal sealed class MboxByteSource : IDisposable {
    private Stream _stream;
    private FileStream? _copy;
    private byte[] _ahead = Array.Empty<byte>();
    private int _aheadStart;
    private int _aheadCount;
    private int _pending = -1;

    internal MboxByteSource(Stream stream) => _stream = stream;

    /// <summary>Whether looking ahead costs no memory.</summary>
    internal bool CanSeek => _stream.CanSeek;

    /// <summary>
    /// Moves the rest of a forward-only stream into a temporary file. One byte more than <paramref name="maximumBytes"/> is
    /// kept, so the caller still meets its own limit.
    /// </summary>
    internal void MakeSeekable(long maximumBytes, CancellationToken cancellationToken) {
        if (_stream.CanSeek) return;
        _copy = OfficeTemporaryFile.CreateHandleOnly("officeimo-mbox-", ".tmp", 64 * 1024, FileOptions.None);
        long written = _aheadCount;
        if (_pending >= 0) {
            _copy.WriteByte((byte)_pending);
            _pending = -1;
            written++;
        }
        _copy.Write(_ahead, _aheadStart, _aheadCount);
        _ahead = new byte[64 * 1024];
        _aheadStart = _aheadCount = 0;
        while (written <= maximumBytes) {
            cancellationToken.ThrowIfCancellationRequested();
            int read = _stream.Read(_ahead, 0, _ahead.Length);
            if (read == 0) break;
            _copy.Write(_ahead, 0, read);
            written += read;
        }
        _copy.Position = 0;
        _ahead = Array.Empty<byte>();
        _stream = _copy;
    }

    public void Dispose() => _copy?.Dispose();

    internal int Read() {
        if (_pending >= 0) {
            int value = _pending;
            _pending = -1;
            return value;
        }
        if (_aheadCount == 0) return _stream.ReadByte();
        _aheadCount--;
        return _ahead[_aheadStart++];
    }

    /// <summary>Returns one byte, or -1 at the end of the input, to the front.</summary>
    internal void Unread(int value) => _pending = value;

    /// <summary>
    /// Copies the bytes that start <paramref name="distance"/> bytes after the next one to read. Seekable streams keep their
    /// position; other streams buffer the skipped bytes, so callers must bound the distance.
    /// </summary>
    internal int Peek(long distance, byte[] destination, CancellationToken cancellationToken) {
        int pending = _pending >= 0 ? 1 : 0;
        if (_stream.CanSeek) {
            long position = _stream.Position;
            long next = position - pending;
            if (distance > _stream.Length - next) return -1;
            try {
                _stream.Position = next + distance;
                int count = 0;
                while (count < destination.Length) {
                    int read = _stream.Read(destination, count, destination.Length - count);
                    if (read == 0) break;
                    count += read;
                }
                return count;
            } finally { _stream.Position = position; }
        }

        if (distance > int.MaxValue / 2 - destination.Length) return -1;
        Fill((int)distance + destination.Length - pending, cancellationToken);
        int available = _aheadCount + pending - (int)distance;
        if (available < 0) return -1;
        int copied = Math.Min(available, destination.Length);
        for (int index = 0; index < copied; index++) {
            int offset = (int)distance + index - pending;
            destination[index] = offset < 0 ? (byte)_pending : _ahead[_aheadStart + offset];
        }
        return copied;
    }

    private void Fill(int required, CancellationToken cancellationToken) {
        while (_aheadCount < required) {
            cancellationToken.ThrowIfCancellationRequested();
            // The buffer grows with the bytes that really arrive, not with the declared length.
            int block = Math.Min(required - _aheadCount, 64 * 1024);
            if (_aheadStart + _aheadCount + block > _ahead.Length) {
                // Moving the bytes only once half the buffer is consumed keeps repeated look-ahead linear.
                long needed = (_aheadCount + (long)block) * 2;
                byte[] target = needed <= _ahead.Length ? _ahead : new byte[Math.Min(needed, int.MaxValue - 64)];
                Buffer.BlockCopy(_ahead, _aheadStart, target, 0, _aheadCount);
                _ahead = target;
                _aheadStart = 0;
            }
            int read = _stream.Read(_ahead, _aheadStart + _aheadCount, block);
            if (read == 0) return;
            _aheadCount += read;
        }
    }
}
