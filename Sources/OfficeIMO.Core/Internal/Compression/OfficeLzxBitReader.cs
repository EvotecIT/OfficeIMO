namespace OfficeIMO;

/// <summary>
/// Reads LZX fields from little-endian 16-bit words while exposing the byte-aligned
/// mode used by uncompressed blocks.
/// </summary>
internal sealed class OfficeLzxBitReader {
    private readonly byte[] _data;
    private readonly int _end;
    private int _nextWordOffset;
    // The low _bitCount bits are unread. Whole words are buffered ahead, so _bitCount modulo 16 is what the current word has left.
    private ulong _bits;
    private int _bitCount;

    internal OfficeLzxBitReader(byte[] data, int offset, int count) {
        _data = data ?? throw new ArgumentNullException(nameof(data));
        if (offset < 0 || count < 0 || offset > data.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
        _nextWordOffset = offset;
        _end = offset + count;
    }

    internal int RemainingByteCount {
        get {
            EnsureByteAligned();
            return _end - _nextWordOffset;
        }
    }

    internal uint ReadBits(int count) {
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(count, 32);
        if (_bitCount < count) {
            Fill();
            if (_bitCount < count) throw new OfficeLzxException("LZX_TRUNCATED", "The LZX bitstream ended inside a 16-bit word.");
        }
        _bitCount -= count;
        return (uint)((_bits >> _bitCount) & ((1UL << count) - 1));
    }

    /// <summary>Returns the next bits without consuming them, with zeros past the end of the data.</summary>
    internal int PeekBits(int count) {
        if (_bitCount < count) Fill();
        ulong value = _bitCount >= count ? _bits >> (_bitCount - count) : _bits << (count - _bitCount);
        return (int)(value & ((1UL << count) - 1));
    }

    internal void AlignUncompressedHeader() {
        // Uncompressed headers require 1-16 padding bits, whereas frame
        // alignment permits 0-15. An already aligned header consumes a word.
        int padding = (_bitCount & 15) == 0 ? 16 : _bitCount & 15;
        if (ReadBits(padding) != 0) throw NonzeroPadding();
        ReturnWords();
    }

    /// <summary>Consumes only the permitted zero bits in the last word of a CFDATA frame.</summary>
    internal void ValidateFrameEnd() {
        if (ReadBits(_bitCount & 15) != 0) throw NonzeroPadding();
        ReturnWords();
        if (_nextWordOffset != _end)
            throw new OfficeLzxException("LZX_CORRUPT", "The LZX frame contains trailing compressed bytes.");
    }

    private static OfficeLzxException NonzeroPadding() => new("LZX_CORRUPT", "The LZX alignment padding is nonzero.");

    internal byte ReadRawByte() {
        EnsureByteAligned();
        EnsureRawBytes(1);
        return _data[_nextWordOffset++];
    }

    internal uint ReadRawUInt32() {
        EnsureByteAligned();
        EnsureRawBytes(4);
        uint value = (uint)(_data[_nextWordOffset] |
            (_data[_nextWordOffset + 1] << 8) |
            (_data[_nextWordOffset + 2] << 16) |
            (_data[_nextWordOffset + 3] << 24));
        _nextWordOffset += 4;
        return value;
    }

    internal void CopyRawBytes(byte[] destination, int destinationOffset, int count) {
        EnsureByteAligned();
        ArgumentNullException.ThrowIfNull(destination);
        if (destinationOffset < 0 || count < 0 || destinationOffset > destination.Length - count) {
            throw new ArgumentOutOfRangeException(nameof(destinationOffset));
        }
        EnsureRawBytes(count);
        Buffer.BlockCopy(_data, _nextWordOffset, destination, destinationOffset, count);
        _nextWordOffset += count;
    }

    private void Fill() {
        for (; _bitCount <= 48 && _nextWordOffset <= _end - 2; _nextWordOffset += 2, _bitCount += 16)
            _bits = _bits << 16 | (uint)(_data[_nextWordOffset] | _data[_nextWordOffset + 1] << 8);
    }

    /// <summary>Drops the rest of the current word and gives back the whole words read ahead.</summary>
    private void ReturnWords() {
        _nextWordOffset -= _bitCount >> 4 << 1;
        _bitCount = 0;
    }

    private void EnsureByteAligned() {
        if ((_bitCount & 15) != 0) {
            throw new OfficeLzxException("LZX_CORRUPT", "The LZX stream entered byte mode without word alignment.");
        }
        ReturnWords();
    }

    private void EnsureRawBytes(int count) {
        if (count < 0 || _nextWordOffset > _end - count) {
            throw new OfficeLzxException("LZX_TRUNCATED", "The LZX byte stream ended unexpectedly.");
        }
    }
}
