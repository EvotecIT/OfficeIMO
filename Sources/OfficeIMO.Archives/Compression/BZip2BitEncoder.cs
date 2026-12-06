namespace OfficeIMO.Archives.Compression;

/// <summary>Packs most-significant bits first and retains partial bytes between blocks and flushes.</summary>
internal sealed class BZip2BitEncoder {
    private readonly Stream _destination;
    private readonly byte[] _buffer = new byte[8192];
    private ulong _pending;
    private int _pendingCount;
    private int _buffered;

    internal BZip2BitEncoder(Stream destination) => _destination = destination;

    // Fields have at most 32 bits and the accumulator holds at most 31 bits between calls, so whole words are stored.
    internal void Write(uint value, int width) {
        ulong pending = (_pending << width) | value;
        int count = _pendingCount + width;
        if (count >= 32) {
            count -= 32;
            if (_buffered > _buffer.Length - 4) Drain();
            uint word = (uint)(pending >> count);
            byte[] buffer = _buffer;
            buffer[_buffered] = (byte)(word >> 24);
            buffer[_buffered + 1] = (byte)(word >> 16);
            buffer[_buffered + 2] = (byte)(word >> 8);
            buffer[_buffered + 3] = (byte)word;
            _buffered += 4;
            pending &= (1UL << count) - 1;
        }
        _pending = pending;
        _pendingCount = count;
    }

    /// <summary>Writes every whole byte so far; a partial byte stays for the next block.</summary>
    internal void FlushBytes() {
        while (_pendingCount >= 8) {
            if (_buffered == _buffer.Length) Drain();
            _pendingCount -= 8;
            _buffer[_buffered++] = (byte)(_pending >> _pendingCount);
        }
        _pending &= (1UL << _pendingCount) - 1;
        Drain();
    }

    internal void Finish() {
        if ((_pendingCount & 7) != 0) Write(0, 8 - (_pendingCount & 7));
        FlushBytes();
    }

    private void Drain() {
        if (_buffered == 0) return;
        _destination.Write(_buffer, 0, _buffered);
        _buffered = 0;
    }
}
