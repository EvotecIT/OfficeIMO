namespace OfficeIMO.Archives.Rar5;

/// <summary>Reads byte-aligned compressed block headers and bit-bounded bodies from a member's packed range.</summary>
internal sealed class Rar5PackedReader {
    private readonly Func<byte[], int, int> _read;
    private readonly CancellationToken _token;
    private readonly byte[] _buffer;
    private long _packedRemaining;
    private int _start;
    private int _end;
    private uint _bits;
    private int _available;

    internal Rar5PackedReader(Func<byte[], int, int> read, long packedLength, CancellationToken token) {
        _read = read;
        _buffer = new byte[(int)Math.Min(65536, packedLength)];
        _packedRemaining = packedLength;
        _token = token;
    }

    internal int RemainingBits { get; private set; }
    internal long PackedBytesRemaining => _packedRemaining;
    internal bool IsFinal { get; private set; }
    internal bool HasTables { get; private set; }

    internal void StartBlock() {
        _token.ThrowIfCancellationRequested();
        // The reservoir can retain only unused low bits of the previous body's final byte.
        _bits = 0;
        _available = 0;
        int flags = ReadPackedByte();
        int sizeBytes = ((flags >> 3) & 3) + 1;
        if (sizeBytes == 4 || (flags & 0x20) != 0)
            throw new ArchiveCorruptionException("A RAR5 compressed block uses reserved header flags.");

        int check = flags ^ ReadPackedByte();
        int size = 0;
        for (int i = 0; i < sizeBytes; i++) {
            int next = ReadPackedByte();
            check ^= next;
            size |= next << (i * 8);
        }
        if (check != 0x5a)
            throw new ArchiveCorruptionException("The RAR5 compressed block header check does not match.");
        if (size == 0 || size > _packedRemaining)
            throw new ArchiveCorruptionException("The RAR5 compressed block body has an invalid size.");

        RemainingBits = (size - 1) * 8 + 1 + (flags & 7);
        IsFinal = (flags & 0x40) != 0;
        HasTables = (flags & 0x80) != 0;
    }

    internal int Peek(int count) {
        if (count > RemainingBits)
            throw new ArchiveCorruptionException("A RAR5 field extends past the compressed block's announced bits.");
        while (_available < count) {
            _bits = (_bits << 8) | (uint)ReadPackedByte();
            _available += 8;
        }
        return (int)((_bits >> (_available - count)) & ((1u << count) - 1));
    }

    internal void Consume(int count) {
        _available -= count;
        RemainingBits -= count;
    }

    internal int ReadBits(int count) {
        int bits = Peek(count);
        Consume(count);
        return bits;
    }

    private int ReadPackedByte() {
        if (_packedRemaining == 0)
            throw new ArchiveCorruptionException("The RAR5 compressed member ended before a complete final block.");
        if (_start == _end) {
            _token.ThrowIfCancellationRequested();
            _end = _read(_buffer, (int)Math.Min(_packedRemaining, _buffer.Length));
            _token.ThrowIfCancellationRequested();
            if (_end == 0) throw new ArchiveCorruptionException("The RAR5 packed data is truncated.");
            _start = 0;
        }
        _packedRemaining--;
        return _buffer[_start++];
    }
}
