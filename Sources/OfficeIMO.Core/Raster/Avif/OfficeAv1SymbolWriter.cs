namespace OfficeIMO.Drawing;

/// <summary>AV1 arithmetic encoder that is driven by the tile reader.</summary>
/// <remarks>
/// The encoder queues the symbols of one superblock in bitstream order. The tile reader then asks for each symbol with
/// the probabilities it selected for that position, and this type writes the queued value with exactly those
/// probabilities. Contexts, adaptation and traversal therefore have one implementation for both directions. Every
/// queued symbol carries its alphabet size, so a queue that is out of step with the reader fails at once.
/// </remarks>
internal sealed class OfficeAv1SymbolWriter : OfficeAv1SymbolReader {
    private readonly CancellationToken _cancellation;
    private readonly Action _refill;
    private int[] _queue = new int[4096];
    private int _head, _tail;
    // The decoder tracks the complement of the bitstream, so the interval is kept in that domain and inverted at the end.
    private readonly long _maximumBytes;
    private byte[] _output = new byte[4096];
    private int _length;
    private ulong _low;
    private int _range = 32768;
    private int _pendingBits;

    /// <summary>Creates a writer that calls <paramref name="refill"/> whenever the reader needs the next superblock.</summary>
    internal OfficeAv1SymbolWriter(Action refill, CancellationToken cancellation, long maximumBytes = long.MaxValue) : base(cancellation) {
        _maximumBytes = maximumBytes;
        _refill = refill;
        _cancellation = cancellation;
    }

    internal bool QueueIsEmpty => _head == _tail;

    internal void Symbol(int value, int count) {
        if ((uint)value >= (uint)count) throw new InvalidOperationException("An AV1 symbol is outside its alphabet.");
        if (_tail == _queue.Length) Array.Resize(ref _queue, checked(_queue.Length * 2));
        _queue[_tail++] = value | count << 8;
    }

    internal void Bool(bool value) => Symbol(value ? 1 : 0, 2);

    internal void Literal(int value, int bits) {
        for (int bit = bits - 1; bit >= 0; bit--) Symbol((value >> bit) & 1, 2);
    }

    internal void NonSymmetric(int value, int count) {
        int width = 0;
        while ((count >> width) != 0) width++;
        int threshold = (1 << width) - count;
        if (value < threshold) {
            Literal(value, width - 1);
        } else {
            int shifted = value + threshold;
            Literal(shifted >> 1, width - 1);
            Symbol(shifted & 1, 2);
        }
    }

    private protected override int ReadCore(int[]? cdf, int count) {
        if (_head == _tail) {
            _cancellation.ThrowIfCancellationRequested();
            _head = _tail = 0;
            _refill();
            if (_tail == 0) throw new InvalidOperationException("The AV1 encoder has no symbols for the next superblock.");
        }
        int entry = _queue[_head++], symbol = entry & 255;
        if (entry >> 8 != count) throw new InvalidOperationException("The AV1 symbol order does not match the tile syntax.");
        int upper = symbol == 0 ? _range : Bound(cdf, count, symbol - 1);
        int lower = Bound(cdf, count, symbol);
        _low += (uint)lower;
        _range = upper - lower;
        int shift = 0;
        while ((_range << shift) < 32768) shift++;
        _range <<= shift;
        _low <<= shift;
        _pendingBits += shift;
        if (_pendingBits >= 32) Flush();
        if (cdf != null) Adapt(cdf, count, symbol);
        return symbol;
    }

    private int Bound(int[]? cdf, int count, int symbol) {
        int probability = cdf == null ? (symbol == 0 ? 16384 : 32768) : cdf[symbol];
        return ((_range >> 8) * ((32768 - probability) >> 6) >> 1) + 4 * (count - symbol - 1);
    }

    // The fifteen low bits are the decoder's window; everything above it can only change through a carry.
    private void Flush() {
        while (_pendingBits >= 8) {
            int shift = 15 + _pendingBits - 8;
            Append((int)(_low >> shift));
            _low &= (1UL << shift) - 1;
            _pendingBits -= 8;
        }
    }

    private void Append(int value) {
        // The window is one bit narrower than the range, so the carry can be two.
        for (int i = _length - 1, carry = value >> 8; carry != 0 && i >= 0; i--) {
            carry += _output[i];
            _output[i] = (byte)carry;
            carry >>= 8;
        }
        if (_length >= OfficeRasterGuards.MaxEncodedBytes) throw new InvalidOperationException("The AVIF image exceeds the managed encoded-size limit.");
        if (_length >= _maximumBytes)
            throw OfficeImageBatchLimit.Exceeded(nameof(OfficeImageExportOptions.MaxOutputBytes), _length + 1L, _maximumBytes);
        if (_length == _output.Length) Array.Resize(ref _output, checked(_output.Length * 2));
        _output[_length++] = (byte)value;
    }

    internal override void Finish() {
        if (!QueueIsEmpty) throw new InvalidOperationException("The AV1 encoder queued symbols past the end of the tile.");
        // The payload ends with a one and zeros. In the complement that is a window of 0x3FFF followed by ones, so the
        // final value is the multiple of 32768 that puts this window inside the interval.
        ulong value = (_low + 16384UL) >> 15;
        if ((value << 15) + 16384UL <= _low) value++;
        _low = value << 15;
        int remainder = _pendingBits & 7;
        Flush();
        // The remaining bits are inverted with the rest below; the marker is a one followed by zeros in the output.
        int last = (int)(_low >> 15);
        int free = 8 - remainder - 1;
        Append((last << (free + 1)) | ((1 << free) - 1));
        for (int i = 0; i < _length; i++) _output[i] = (byte)~_output[i];
    }

    internal byte[] ToArray() {
        var result = new byte[_length];
        Buffer.BlockCopy(_output, 0, result, 0, _length);
        return result;
    }
}

/// <summary>Estimated size of a symbol, in bits, from the probabilities the reader currently holds.</summary>
internal static class OfficeAv1SymbolCost {
    private static readonly float[] Bits = Create();

    internal static float Of(int[] cdf, int symbol) =>
        Bits[(cdf[symbol] - (symbol == 0 ? 0 : cdf[symbol - 1])) >> 6];

    private static float[] Create() {
        var result = new float[513];
        for (int i = 0; i < result.Length; i++) result[i] = (float)-Math.Log((i + 0.5) / 512.5, 2);
        return result;
    }
}
