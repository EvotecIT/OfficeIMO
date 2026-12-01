namespace OfficeIMO.Archives.Compression;

/// <summary>Packs most-significant bits first and retains partial bytes between blocks and flushes.</summary>
internal sealed class BZip2BitEncoder {
    private readonly Stream _destination;
    private readonly byte[] _buffer = new byte[8192];
    private ulong _pending;
    private int _pendingCount;
    private int _buffered;

    internal BZip2BitEncoder(Stream destination) => _destination = destination;

    // Fields have at most 32 bits and the accumulator holds at most seven bits between calls.
    internal void Write(uint value, int width) {
        _pending = (_pending << width) | value;
        _pendingCount += width;
        while (_pendingCount >= 8) {
            _pendingCount -= 8;
            _buffer[_buffered++] = (byte)(_pending >> _pendingCount);
            if (_buffered == _buffer.Length) FlushBytes();
        }
        _pending &= (1UL << _pendingCount) - 1;
    }

    internal void FlushBytes() {
        if (_buffered == 0) return;
        _destination.Write(_buffer, 0, _buffered);
        _buffered = 0;
    }

    internal void Finish() {
        if (_pendingCount != 0) Write(0, 8 - _pendingCount);
        FlushBytes();
    }
}
