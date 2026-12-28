namespace OfficeIMO.Compression;

internal sealed class ManagedBrotliBitWriter {
    private readonly Stream _destination;
    private readonly byte[] _buffer = new byte[8192];
    private int _length;
    private ulong _bits;
    private int _count;

    internal ManagedBrotliBitWriter(Stream destination) => _destination = destination;
    internal long BitLength { get; private set; }

    internal void Write(int value, int count) {
        _bits |= (ulong)value << _count;
        _count += count;
        BitLength += count;
        while (_count >= 8) {
            _buffer[_length++] = (byte)_bits;
            if (_length == _buffer.Length) Drain();
            _bits >>= 8;
            _count -= 8;
        }
    }

    internal void Align() => Write(0, (8 - _count) & 7);

    internal void WriteAligned(byte[] bytes, int start, int count) {
        Drain();
        _destination.Write(bytes, start, count);
        BitLength += (long)count * 8;
    }

    internal void Append(byte[] bytes, long bitLength) {
        int wholeBytes = (int)(bitLength >> 3);
        if (_count == 0) {
            WriteAligned(bytes, 0, wholeBytes);
        } else {
            for (int i = 0; i < wholeBytes; i++) Write(bytes[i], 8);
        }
        int tail = (int)bitLength & 7;
        if (tail != 0) Write(bytes[wholeBytes], tail);
    }

    internal void Drain() {
        if (_length != 0) _destination.Write(_buffer, 0, _length);
        _length = 0;
    }
}
