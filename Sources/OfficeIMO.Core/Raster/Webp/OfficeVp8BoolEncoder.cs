// Adapted from CodeGlyphX commit 3c9103da07623e15804450ec0bca284bfcbf4a2c.
// OfficeIMO's copy is licensed under the repository's MIT license by the original author.
// OfficeIMO adaptation adds bounded output, cancellation, and shared prediction/reconstruction.

namespace OfficeIMO.Drawing;

/// <summary>
/// VP8 boolean encoder for managed VP8 bitstreams.
/// </summary>
internal sealed class OfficeVp8BoolEncoder {
    /// <summary>How far each range, which is kept one too small, shifts left to reach 128 again.</summary>
    private static readonly byte[] Shifts = CreateShifts();

    private readonly int _maximumBytes;
    private readonly CancellationToken _cancellationToken;
    private readonly OfficeVp8EncodingMemory _memory;
    private int _range;
    private int _value;
    private int _run;
    private int _nbBits;
    private byte[] _buffer;
    private int _pos;

    private static byte[] CreateShifts() {
        var shifts = new byte[256];
        for (int range = 0; range < 127; range++) {
            while ((range + 1) << shifts[range] < 128) shifts[range]++;
        }
        return shifts;
    }

    internal OfficeVp8BoolEncoder(int expectedSize, int maximumBytes, CancellationToken cancellationToken, OfficeVp8EncodingMemory memory) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maximumBytes);
        _maximumBytes = maximumBytes;
        _cancellationToken = cancellationToken;
        _memory = memory;
        expectedSize = Math.Max(1, Math.Min(expectedSize, maximumBytes));
        _memory.Reserve(expectedSize + 24L);
        _range = 255 - 1;
        _value = 0;
        _run = 0;
        _nbBits = -8;
        _buffer = new byte[expectedSize];
        _pos = 0;
    }

    public void WriteBool(int probability, bool bit) {
        if ((uint)probability > 255) {
            throw new ArgumentOutOfRangeException(nameof(probability));
        }

        var split = (_range * probability) >> 8;
        if (bit) {
            _value += split + 1;
            _range -= split + 1;
        } else {
            _range = split;
        }

        Renormalize();
    }

    private void Renormalize() {
        int shift = Shifts[_range];
        _range = ((_range + 1) << shift) - 1;
        _value <<= shift;
        _nbBits += shift;
        if (_nbBits > 0) Flush();
    }

    /// <summary>Writes branches that each hold twice the position of their probability plus the direction taken.</summary>
    internal void WriteTokens(ushort[] tokens, int count, byte[] probabilities) {
        // The state stays in locals between the bytes that leave it.
        int range = _range, value = _value, bits = _nbBits;
        byte[] shifts = Shifts;
        for (int index = 0; index < count; index++) {
            int token = tokens[index];
            int split = (range * probabilities[token >> 1]) >> 8;
            // The directions are close to random, so they are applied without a branch.
            int taken = -(token & 1);
            value += (split + 1) & taken;
            range = split + ((range - 2 * split - 1) & taken);
            int shift = shifts[range];
            range = ((range + 1) << shift) - 1;
            value <<= shift;
            bits += shift;
            if (bits <= 0) continue;
            _value = value;
            _nbBits = bits;
            Flush();
            value = _value;
            bits = _nbBits;
        }
        _range = range;
        _value = value;
        _nbBits = bits;
    }

    public void WriteLiteral(int value, int bits) {
        if (bits <= 0 || bits >= 32) throw new ArgumentOutOfRangeException(nameof(bits));
        var mask = 1 << (bits - 1);
        while (mask != 0) {
            WriteBoolUniform((value & mask) != 0);
            mask >>= 1;
        }
    }

    public byte[] Finish() {
        WriteLiteral(0, 9 - _nbBits);
        _nbBits = 0;
        Flush();
        if (_pos == _buffer.Length) return _buffer;
        _memory.Reserve(_pos + 24L);
        var output = new byte[_pos];
        Buffer.BlockCopy(_buffer, 0, output, 0, _pos);
        return output;
    }

    private void WriteBoolUniform(bool bit) {
        var split = _range >> 1;
        if (bit) {
            _value += split + 1;
            _range -= split + 1;
        } else {
            _range = split;
        }

        Renormalize();
    }

    private void Flush() {
        var shift = 8 + _nbBits;
        var bits = _value >> shift;
        if (_nbBits < 0) return;

        _value -= bits << shift;
        _nbBits -= 8;

        if ((bits & 0xFF) != 0xFF) {
            var pos = _pos;
            EnsureCapacity(_run + 1);
            if ((bits & 0x100) != 0) {
                if (pos > 0) {
                    _buffer[pos - 1]++;
                }
            }

            if (_run > 0) {
                var value = (bits & 0x100) != 0 ? (byte)0x00 : (byte)0xFF;
                while (_run > 0) {
                    _buffer[pos++] = value;
                    _run--;
                }
            }

            _buffer[pos++] = (byte)(bits & 0xFF);
            _pos = pos;
        } else {
            _run++;
        }
    }

    private void EnsureCapacity(int extraBytes) {
        if (extraBytes <= 0) return;
        _cancellationToken.ThrowIfCancellationRequested();
        long requested = (long)_pos + extraBytes;
        if (requested > _maximumBytes) throw new ArgumentException("VP8 output exceeds encoded-size limits.");
        int needed = (int)requested;
        if (needed <= _buffer.Length) return;

        var newSize = _buffer.Length * 2;
        if (newSize < needed) newSize = needed;
        if (newSize < 1024) newSize = 1024;
        newSize = Math.Min(newSize, _maximumBytes);
        _memory.ReplaceBuffer(_buffer.Length, newSize);
        Array.Resize(ref _buffer, newSize);
    }
}
