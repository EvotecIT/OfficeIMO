#if NET8_0_OR_GREATER
using System.Buffers;
using System.Buffers.Binary;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Drawing;

internal static partial class OfficeTiffCodec {
    private const int LzwClearCode = 256;
    private const int LzwEndCode = 257;
    private const int LzwFirstCode = 258;
    private const int LzwMaximumCode = 4095;

    // The encoder's dictionary is an open-addressed table of (20-bit string key, 12-bit code) entries.
    // Codes start at 258, so zero marks a free slot, and at most 3,838 of the slots are ever used.
    private const int LzwTableBits = 14;

    private static TiffLzwBitWriter EncodeLzw(
        byte[] input,
        int inputCount,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(input);
        ArgumentOutOfRangeException.ThrowIfNegative(inputCount);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(inputCount, input.Length);
#if NET8_0_OR_GREATER
        uint[] table = ArrayPool<uint>.Shared.Rent(1 << LzwTableBits);
        Array.Clear(table, 0, 1 << LzwTableBits);
#else
        var table = new uint[1 << LzwTableBits];
#endif
        // LZW rarely expands; the writer grows when it does.
        var writer = new TiffLzwBitWriter(Math.Max(32, inputCount));
        try {
            WriteLzw(input, inputCount, table, writer, cancellationToken);
            return writer;
        } catch {
            writer.Dispose();
            throw;
        } finally {
#if NET8_0_OR_GREATER
            ArrayPool<uint>.Shared.Return(table);
#endif
        }
    }

    private static void WriteLzw(byte[] input, int inputCount, uint[] table, TiffLzwBitWriter writer,
        CancellationToken cancellationToken) {
        writer.Write(LzwClearCode, 9);
        if (inputCount == 0) {
            writer.Write(LzwEndCode, 9);
            writer.Finish();
            return;
        }

        const int tableMask = (1 << LzwTableBits) - 1;
        int codeSize = 9;
        int nextCode = LzwFirstCode;
        uint prefix = input[0];
        for (int index = 1; index < inputCount; index++) {
            if ((index & 0x3FFF) == 0) cancellationToken.ThrowIfCancellationRequested();
            uint suffix = input[index];
            uint key = (prefix << 8) | suffix;
            int slot = (int)(unchecked(key * 0x9E3779B1U) >> (32 - LzwTableBits));
            uint entry;
            while ((entry = table[slot & tableMask]) != 0 && entry >> 12 != key) slot++;
            if (entry != 0) {
                prefix = entry & 0xFFF;
                continue;
            }

            writer.Write((int)prefix, codeSize);
            if (nextCode <= LzwMaximumCode) {
                table[slot & tableMask] = (key << 12) | (uint)nextCode++;
                if (codeSize < 12 && nextCode == 1 << codeSize) codeSize++;
            } else {
                writer.Write(LzwClearCode, codeSize);
                Array.Clear(table, 0, tableMask + 1);
                codeSize = 9;
                nextCode = LzwFirstCode;
            }
            prefix = suffix;
        }
        writer.Write((int)prefix, codeSize);
        writer.Write(LzwEndCode, codeSize);
        writer.Finish();
    }

    private static bool TryDecodeLzw(
        byte[] input,
        int inputOffset,
        int inputCount,
        byte[] output,
        int outputOffset,
        int expectedCount,
        CancellationToken cancellationToken) {
        if (expectedCount <= 0 || outputOffset < 0 || outputOffset > output.Length - expectedCount) return false;
        return TryDecodeLzwCore(input, inputOffset, inputCount, output, outputOffset, expectedCount, cancellationToken);
    }

    // Checks a payload without producing its bytes.
    private static bool TryValidateLzwPayload(
        byte[] input,
        int inputOffset,
        int inputCount,
        int expectedCount,
        CancellationToken cancellationToken) =>
        expectedCount > 0 &&
        TryDecodeLzwCore(input, inputOffset, inputCount, null, 0, expectedCount, cancellationToken);

    // Every dictionary string is the previous code's string plus the next code's first byte,
    // and both were already written contiguously, so an entry is a (start, length) reference
    // into the output and expanding a code is a copy of earlier output.
    private static bool TryDecodeLzwCore(
        byte[] input,
        int inputOffset,
        int inputCount,
        byte[]? output,
        int outputOffset,
        int expectedCount,
        CancellationToken cancellationToken) {
        int outputEnd = checked(outputOffset + expectedCount);
        var reader = new TiffLzwBitReader(input, inputOffset, inputCount);
#if NET8_0_OR_GREATER
        ulong[] entries = ArrayPool<ulong>.Shared.Rent(LzwMaximumCode + 1);
        try {
            return TryDecodeLzwCodes(ref reader, entries, output, outputOffset, outputEnd, cancellationToken);
        } finally {
            ArrayPool<ulong>.Shared.Return(entries);
        }
#else
        return TryDecodeLzwCodes(ref reader, new ulong[LzwMaximumCode + 1], output, outputOffset, outputEnd, cancellationToken);
#endif
    }

    // Entries hold the string's start in the high half and its length in the low half. Only
    // entries below nextCode are read, and those were written since the last clear code.
    private static bool TryDecodeLzwCodes(
        ref TiffLzwBitReader source,
        ulong[] entries,
        byte[]? output,
        int target,
        int outputEnd,
        CancellationToken cancellationToken) {
        TiffLzwBitReader reader = source;
        if (!reader.TryRead(9, out int code) || code != LzwClearCode) return false;
        int codeSize = 9;
        int nextCode = LzwFirstCode;
        ulong previous = 0;
        int decodedCodes = 0;
        while (reader.TryRead(codeSize, out code)) {
            if ((decodedCodes++ & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (code == LzwClearCode) {
                codeSize = 9;
                nextCode = LzwFirstCode;
                previous = 0;
                continue;
            }
            if (code == LzwEndCode) return target == outputEnd && reader.HasOnlyZeroBitPaddingAtEnd;
            // The first code after a clear is a literal; later codes name a known string or the one being defined.
            if (code >= 256 && (previous == 0 || code > nextCode)) return false;

            int definedCode = nextCode;
            if (previous != 0 && nextCode <= LzwMaximumCode) {
                entries[nextCode++] = previous + 1;
                // The decoder constructs each dictionary entry one emitted code later than the encoder.
                if (codeSize < 12 && nextCode == (1 << codeSize) - 1) codeSize++;
            }

            int length = 1;
            if (code < 256) {
                if (target >= outputEnd) return false;
                if (output != null) output[target] = (byte)code;
            } else {
                // A full dictionary defines nothing, so code 4096 cannot occur here.
                ulong entry = entries[code];
                length = (int)(uint)entry;
                if (length > outputEnd - target) return false;
                if (output != null) {
                    int start = (int)(entry >> 32);
                    CopyEarlierOutput(output, start, target, length, outputEnd);
                    // The string being defined ends with its own first byte, which the copy could not read yet.
                    if (code == definedCode) output[target + length - 1] = output[start];
                }
            }
            previous = ((ulong)(uint)target << 32) | (uint)length;
            target += length;
        }
        return false;
    }

    // The source string ends at or before the destination, except for the last byte of the string
    // being defined, which the caller rewrites.
#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
    private static void CopyEarlierOutput(byte[] output, int source, int destination, int count, int outputEnd) {
#if NET8_0_OR_GREATER
        // Whole vectors may write past the string, but never past the strip being decoded, and the
        // following strings overwrite those bytes. The two ranges are at least count - 1 bytes apart,
        // so a vector after the first one never reads bytes this copy has still to write.
        if (count <= outputEnd - destination - 16) {
            ref byte data = ref MemoryMarshal.GetArrayDataReference(output);
            Vector128.LoadUnsafe(ref data, (nuint)source).StoreUnsafe(ref data, (nuint)destination);
            for (int copied = 16; copied < count; copied += 16) {
                Vector128.LoadUnsafe(ref data, (nuint)(source + copied)).StoreUnsafe(ref data, (nuint)(destination + copied));
            }
            return;
        }
#endif
        if (count <= 16) {
            for (int index = 0; index < count; index++) output[destination + index] = output[source + index];
        } else {
            Buffer.BlockCopy(output, source, output, destination, count);
        }
    }

    private sealed class TiffLzwBitWriter : IDisposable {
        private byte[] _buffer;
        private int _length;
        private ulong _bits;
        private int _bitCount;

        internal TiffLzwBitWriter(int capacity) {
#if NET8_0_OR_GREATER
            _buffer = ArrayPool<byte>.Shared.Rent(capacity);
#else
            _buffer = new byte[capacity];
#endif
        }

        /// <summary>The encoded bytes, of which the first <see cref="Length"/> are valid until disposal.</summary>
        internal byte[] Buffer => _buffer;

        internal int Length => _length;

        internal void Write(int code, int width) {
            _bits = (_bits << width) | (uint)code;
            _bitCount += width;
            if (_bitCount < 32) return;
            _bitCount -= 32;
            uint value = (uint)(_bits >> _bitCount);
            EnsureCapacity(4);
            _buffer[_length] = (byte)(value >> 24);
            _buffer[_length + 1] = (byte)(value >> 16);
            _buffer[_length + 2] = (byte)(value >> 8);
            _buffer[_length + 3] = (byte)value;
            _length += 4;
        }

        internal void Finish() {
            EnsureCapacity(4);
            for (; _bitCount >= 8; _bitCount -= 8) _buffer[_length++] = (byte)(_bits >> (_bitCount - 8));
            if (_bitCount > 0) _buffer[_length++] = (byte)(_bits << (8 - _bitCount));
            _bitCount = 0;
        }

        internal byte[] ToArray() {
            var result = new byte[_length];
            System.Buffer.BlockCopy(_buffer, 0, result, 0, _length);
            return result;
        }

        public void Dispose() {
#if NET8_0_OR_GREATER
            byte[] buffer = _buffer;
            _buffer = Array.Empty<byte>();
            if (buffer.Length > 0) ArrayPool<byte>.Shared.Return(buffer);
#endif
        }

        private void EnsureCapacity(int count) {
            if (count <= _buffer.Length - _length) return;
#if NET8_0_OR_GREATER
            byte[] expanded = ArrayPool<byte>.Shared.Rent(checked(_buffer.Length * 2));
            System.Buffer.BlockCopy(_buffer, 0, expanded, 0, _length);
            ArrayPool<byte>.Shared.Return(_buffer);
            _buffer = expanded;
#else
            Array.Resize(ref _buffer, checked(_buffer.Length * 2));
#endif
        }
    }

    // MSB-first code reader. Bytes are prefetched into a 64-bit buffer; bits above
    // _bitCount are stale and masked on every read.
    private struct TiffLzwBitReader {
        private readonly byte[] _input;
        private readonly int _end;
        private int _offset;
        private ulong _bits;
        private int _bitCount;

        internal TiffLzwBitReader(byte[] input, int offset, int count) {
            _input = input;
            _offset = offset;
            _end = checked(offset + count);
            _bits = 0;
            _bitCount = 0;
        }

#if NET8_0_OR_GREATER
        [MethodImpl(MethodImplOptions.AggressiveInlining)]
#endif
        internal bool TryRead(int width, out int value) {
            if (_bitCount < width && !TryRefill(width)) {
                value = 0;
                return false;
            }
            _bitCount -= width;
            value = (int)(_bits >> _bitCount) & ((1 << width) - 1);
            return true;
        }

        private bool TryRefill(int width) {
#if NET8_0_OR_GREATER
            // Fewer than twelve bits remain, so six more bytes always fit.
            if (_offset <= _end - 8) {
                ulong next = BinaryPrimitives.ReadUInt64BigEndian(_input.AsSpan(_offset, 8));
                _bits = (_bits << 48) | (next >> 16);
                _offset += 6;
                _bitCount += 48;
                return true;
            }
#endif
            while (_bitCount <= 56 && _offset < _end) {
                _bits = (_bits << 8) | _input[_offset++];
                _bitCount += 8;
            }
            return _bitCount >= width;
        }

        // Fewer than eight bits remain in the payload and all of them are zero.
        internal readonly bool HasOnlyZeroBitPaddingAtEnd =>
            _offset == _end && _bitCount < 8 && (_bits & ((1UL << _bitCount) - 1UL)) == 0UL;
    }
}
