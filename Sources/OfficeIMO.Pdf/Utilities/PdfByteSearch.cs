#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Pdf;

/// <summary>
/// Byte searches over PDF buffers. Modern targets use the vectorized span search and older targets test eight
/// bytes per step.
/// </summary>
internal static class PdfByteSearch {
    /// <summary>Returns the index of the first <paramref name="value"/> in the range, or -1.</summary>
    internal static int IndexOf(byte[] bytes, byte value, int start, int count) {
        Guard.NotNull(bytes, nameof(bytes));
        return IndexOf(bytes.AsSpan(), value, start, count);
    }

    internal static int IndexOf(ReadOnlySpan<byte> bytes, byte value, int start, int count) {
        if (start < 0 || count < 0 || start > bytes.Length - count) throw new ArgumentOutOfRangeException(nameof(start));
#if NET8_0_OR_GREATER
        int relative = bytes.Slice(start, count).IndexOf(value);
        return relative < 0 ? -1 : start + relative;
#else
        unsafe {
            fixed (byte* first = bytes) {
                byte* current = first + start;
                byte* end = current + count;
                const ulong Ones = 0x0101010101010101UL;
                const ulong Highs = 0x8080808080808080UL;
                ulong pattern = Ones * value;
                // Bytes before the first 8-byte boundary are tested one at a time, so every word read is aligned.
                while (current < end && ((ulong)current & 7UL) != 0) {
                    if (*current == value) return (int)(current - first);
                    current++;
                }
                while (end - current >= 8) {
                    // A zero byte in x marks a match; the lowest flagged byte is always a real match.
                    ulong x = *(ulong*)current ^ pattern;
                    ulong found = (x - Ones) & ~x & Highs;
                    if (found != 0) return (int)(current - first) + LowestFlaggedByte(found);
                    current += 8;
                }
                while (current < end) {
                    if (*current == value) return (int)(current - first);
                    current++;
                }
                return -1;
            }
        }
#endif
    }

    /// <summary>
    /// Returns the index of the first '/' in the range that a character from '@' to '_' follows, or -1. Compressed data
    /// holds a '/' every few hundred bytes, and most of those cannot start a name with an upper-case letter.
    /// </summary>
    internal static int IndexOfUpperCaseName(ReadOnlySpan<byte> bytes, int start, int count) {
        if (start < 0 || count < 0 || start > bytes.Length - count) throw new ArgumentOutOfRangeException(nameof(start));
        int index = start, end = start + count;
#if NET8_0_OR_GREATER
        if (Vector128.IsHardwareAccelerated) {
            ref byte first = ref MemoryMarshal.GetReference(bytes);
            for (int last = Math.Min(end, bytes.Length - 1) - 64; index <= last; index += 64) {
                Vector128<byte> one = NameStarts(ref first, index), two = NameStarts(ref first, index + 16);
                Vector128<byte> three = NameStarts(ref first, index + 32), four = NameStarts(ref first, index + 48);
                if ((one | two | three | four) == Vector128<byte>.Zero) continue;
                ulong found = one.ExtractMostSignificantBits() | (ulong)two.ExtractMostSignificantBits() << 16 |
                    (ulong)three.ExtractMostSignificantBits() << 32 | (ulong)four.ExtractMostSignificantBits() << 48;
                return index + System.Numerics.BitOperations.TrailingZeroCount(found);
            }
        }
#endif
        while (index < end) {
            int found = IndexOf(bytes, (byte)'/', index, end - index);
            if (found < 0 || found + 1 >= bytes.Length) return -1;
            if ((bytes[found + 1] & 0xE0) == 0x40) return found;
            index = found + 1;
        }
        return -1;
    }

    /// <summary>
    /// Returns every position <see cref="IndexOfUpperCaseName"/> would find, one after the other. Dictionaries hold
    /// several names in one block, so the block is searched once for all of them.
    /// </summary>
    internal ref struct UpperCaseNames {
        private readonly ReadOnlySpan<byte> _bytes;
        private int _next;
#if NET8_0_OR_GREATER
        private int _block;
        private ulong _found;
#endif

        internal UpperCaseNames(ReadOnlySpan<byte> bytes) {
            this = default;
            _bytes = bytes;
        }

        /// <summary>Returns the next position before <paramref name="end"/>, or -1. The end never moves back.</summary>
        internal int Next(int end) {
#if NET8_0_OR_GREATER
            if (_found == 0 && Vector128.IsHardwareAccelerated) {
                ref byte first = ref MemoryMarshal.GetReference(_bytes);
                int last = Math.Min(end, _bytes.Length - 1) - 64;
                while (_found == 0 && _next <= last) {
                    Vector128<byte> one = NameStarts(ref first, _next), two = NameStarts(ref first, _next + 16);
                    Vector128<byte> three = NameStarts(ref first, _next + 32), four = NameStarts(ref first, _next + 48);
                    if ((one | two | three | four) != Vector128<byte>.Zero) {
                        _block = _next;
                        _found = one.ExtractMostSignificantBits() | (ulong)two.ExtractMostSignificantBits() << 16 |
                            (ulong)three.ExtractMostSignificantBits() << 32 | (ulong)four.ExtractMostSignificantBits() << 48;
                    }
                    _next += 64;
                }
            }
            if (_found != 0) {
                int position = _block + System.Numerics.BitOperations.TrailingZeroCount(_found);
                _found &= _found - 1;
                return position;
            }
#endif
            if (_next >= end) return -1;
            int rest = IndexOfUpperCaseName(_bytes, _next, end - _next);
            _next = rest < 0 ? end : rest + 1;
            return rest;
        }
    }

#if NET8_0_OR_GREATER
    private static Vector128<byte> NameStarts(ref byte first, int index) {
        var slashes = Vector128.Equals(
            Vector128.LoadUnsafe(ref first, (nuint)index), Vector128.Create((byte)'/'));
        var next = Vector128.LoadUnsafe(ref first, (nuint)index + 1);
        return slashes & Vector128.Equals(
            next & Vector128.Create((byte)0xE0), Vector128.Create((byte)0x40));
    }
#endif

#if !NET8_0_OR_GREATER
    private static int LowestFlaggedByte(ulong found) {
        int index = 0;
        if ((found & 0xFFFFFFFFUL) == 0) { index += 4; found >>= 32; }
        if ((found & 0xFFFFUL) == 0) { index += 2; found >>= 16; }
        if ((found & 0xFFUL) == 0) index += 1;
        return index;
    }
#endif
}
