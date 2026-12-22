#if NET8_0_OR_GREATER
using Vp8lPixels = System.Span<uint>;
#else
using Vp8lPixels = uint[];
#endif

namespace OfficeIMO.Drawing;

internal static partial class OfficeWebpCodec {
    private static readonly sbyte[] Vp8lDistanceMap = {
         0,1,  1,0,  1,1, -1,1,  0,2,  2,0,  1,2, -1,2,  2,1, -2,1,
         2,2, -2,2,  0,3,  3,0,  1,3, -1,3,  3,1, -3,1,  2,3, -2,3,
         3,2, -3,2,  0,4,  4,0,  1,4, -1,4,  4,1, -4,1,  3,3, -3,3,
         2,4, -2,4,  4,2, -4,2,  0,5,  3,4, -3,4,  4,3, -4,3,  5,0,
         1,5, -1,5,  5,1, -5,1,  2,5, -2,5,  5,2, -5,2,  4,4, -4,4,
         3,5, -3,5,  5,3, -5,3,  0,6,  6,0,  1,6, -1,6,  6,1, -6,1,
         2,6, -2,6,  6,2, -6,2,  4,5, -4,5,  5,4, -5,4,  3,6, -3,6,
         6,3, -6,3,  0,7,  7,0,  1,7, -1,7,  5,5, -5,5,  7,1, -7,1,
         4,6, -4,6,  6,4, -6,4,  2,7, -2,7,  7,2, -7,2,  3,7, -3,7,
         7,3, -7,3,  5,6, -5,6,  6,5, -6,5,  8,0,  4,7, -4,7,  7,4,
        -7,4,  8,1,  8,2,  6,6, -6,6,  8,3,  5,7, -5,7,  7,5, -7,5,
         8,4,  6,7, -6,7,  7,6, -7,6,  8,5,  7,7, -7,7,  8,6,  8,7
    };

    private static bool TryDecodeVp8l(
        byte[]? encodedBytes,
        CancellationToken cancellationToken,
        long retainedManagedBytes,
        out OfficeRasterImage? image) {
        image = null;
        cancellationToken.ThrowIfCancellationRequested();
        if (!IsWebp(encodedBytes) || encodedBytes == null || encodedBytes.Length < 22 ||
            encodedBytes.Length > OfficeRasterGuards.MaxEncodedBytes) return false;
        try {
            if (ReadUInt32(encodedBytes, 4) != encodedBytes.Length - 8 ||
                !TryFindChunk(encodedBytes, "VP8L", cancellationToken, out int payloadOffset, out int payloadLength) ||
                payloadLength < 5 || encodedBytes[payloadOffset] != 0x2F) return false;
            var reader = new LsbBitReader(encodedBytes, payloadOffset + 1, payloadLength - 1);
            int width = checked((int)reader.ReadBits(14) + 1);
            int height = checked((int)reader.ReadBits(14) + 1);
            reader.ReadBits(1);
            if (reader.ReadBits(3) != 0 ||
                !OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixels)) return false;

            var allocationBudget = new Vp8lAllocationBudget();
            if (!allocationBudget.TryReserveBytes(retainedManagedBytes) ||
                !allocationBudget.TryReserveArray(encodedBytes.Length, sizeof(byte))) return false;

            if (!TryDecodeVp8lArgb(reader, width, height, allocationBudget, cancellationToken, writeRgba: true,
                    out _, out byte[]? rgba) || rgba == null) return false;
            image = OfficeRasterImage.FromOwnedRgba32(width, height, rgba);
            return true;
        } catch (Exception exception) when (
            exception is ArgumentException || exception is FormatException || exception is OverflowException ||
            exception is OutOfMemoryException) {
            image = null;
            return false;
        }
    }

    /// <summary>
    /// Decodes a headerless lossless image stream used by VP8L and compressed ALPH chunks. With
    /// <paramref name="writeRgba"/>, the entropy-coded pixels decode into the tail of the RGBA output
    /// itself and the transforms restore them in place, so the image needs one full-size buffer.
    /// </summary>
    private static bool TryDecodeVp8lArgb(LsbBitReader reader, int width, int height,
        Vp8lAllocationBudget allocationBudget, CancellationToken cancellationToken, bool writeRgba,
        out uint[] argb, out byte[]? rgba) {
        argb = Array.Empty<uint>();
        rgba = null;
        if (!OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixels) ||
            !TryReadVp8lTransforms(reader, width, height, allocationBudget, cancellationToken, out int encodedWidth,
                out List<Vp8lTransform> transforms) ||
            !TryReadVp8lImageHeader(reader, encodedWidth, height, allowMetaCodes: true, 0,
                allocationBudget, cancellationToken, out Vp8lImageHeader header)) return false;
        uint[]? packedArray = null;
        Vp8lPixels packed;
#if NET8_0_OR_GREATER
        if (writeRgba) {
            // Transforms never widen the stream past the image, so the packed pixels fit the output.
            if (!allocationBudget.TryReserveArray(pixels, sizeof(uint))) return false;
            cancellationToken.ThrowIfCancellationRequested();
            rgba = OfficeRasterGuards.AllocateRgba32Uninitialized(width, height, "WebP decoded pixels exceed the managed limit.");
            int packedLength = checked(encodedWidth * height);
            packed = System.Runtime.InteropServices.MemoryMarshal.Cast<byte, uint>(rgba.AsSpan()).Slice(pixels - packedLength, packedLength);
        } else
#endif
        {
            if (!header.TryAllocatePixels(allocationBudget, cancellationToken, out packedArray)) return false;
            packed = packedArray;
        }
#if !NET8_0_OR_GREATER
        if (writeRgba) {
            // Without spans the packed pixels keep their own buffer beside the output.
            if (!allocationBudget.TryReserveArray(pixels, sizeof(uint))) return false;
            cancellationToken.ThrowIfCancellationRequested();
            rgba = OfficeRasterGuards.AllocateRgba32Uninitialized(width, height, "WebP decoded pixels exceed the managed limit.");
        }
#endif
        if (!header.TryDecodePixels(reader, packed, allocationBudget, cancellationToken) ||
            // The transforms read nothing more from the stream, so reject trailing data before restoring pixels.
            !reader.HasOnlyZeroPadding(cancellationToken)) {
            rgba = null;
            return false;
        }
        if (!TryApplyVp8lTransforms(packed, packedArray, encodedWidth, height, width, transforms,
                allocationBudget, cancellationToken, rgba, out argb)) {
            rgba = null;
            return false;
        }
        return rgba != null || argb.Length == pixels;
    }

    private static bool TryDecodeVp8lImageData(
        LsbBitReader reader,
        int width,
        int height,
        bool allowMetaCodes,
        int depth,
        Vp8lAllocationBudget allocationBudget,
        CancellationToken cancellationToken,
        out uint[] pixels) {
        pixels = Array.Empty<uint>();
        if (!TryReadVp8lImageHeader(reader, width, height, allowMetaCodes, depth, allocationBudget, cancellationToken,
                out Vp8lImageHeader header) ||
            !header.TryAllocatePixels(allocationBudget, cancellationToken, out uint[] decoded) ||
            !header.TryDecodePixels(reader, decoded, allocationBudget, cancellationToken)) return false;
        pixels = decoded;
        return true;
    }

    /// <summary>Reads the color cache, meta prefix codes and Huffman groups that precede an image's pixels.</summary>
    private static bool TryReadVp8lImageHeader(
        LsbBitReader reader,
        int width,
        int height,
        bool allowMetaCodes,
        int depth,
        Vp8lAllocationBudget allocationBudget,
        CancellationToken cancellationToken,
        out Vp8lImageHeader header) {
        header = default;
        if (depth > 4 || !OfficeRasterGuards.TryEnsurePixelCount(width, height, out int pixelCount)) return false;
        int cacheBits = 0;
        if (reader.ReadBits(1) != 0) {
            cacheBits = (int)reader.ReadBits(4);
            if (cacheBits < 1 || cacheBits > 11) return false;
        }
        int cacheSize = cacheBits == 0 ? 0 : 1 << cacheBits;

        int prefixBits = 0;
        int prefixWidth = 0;
        uint[]? prefixImage = null;
        int groupCount = 1;
        if (allowMetaCodes && reader.ReadBits(1) != 0) {
            prefixBits = (int)reader.ReadBits(3) + 2;
            prefixWidth = DivideRoundUp(width, 1 << prefixBits);
            int prefixHeight = DivideRoundUp(height, 1 << prefixBits);
            if (!TryDecodeVp8lImageData(reader, prefixWidth, prefixHeight, false, depth + 1,
                    allocationBudget, cancellationToken, out prefixImage))
                return false;
            int maximumGroup = FindMaximumVp8lGroup(prefixImage, cancellationToken);
            groupCount = checked(maximumGroup + 1);
            if (groupCount > 65536) return false;
        }

        if (!allocationBudget.TryReserveArray(groupCount, IntPtr.Size) ||
            !allocationBudget.TryReserveBytes((long)groupCount * 64L)) return false;
        cancellationToken.ThrowIfCancellationRequested();
        var groups = new Vp8lHuffmanGroup[groupCount];
        for (int group = 0; group < groupCount; group++) {
            if ((group & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
            if (!TryReadHuffmanTree(reader, 280 + cacheSize, allocationBudget, out Vp8lHuffmanTree green))
                return false;
            if (!TryReadHuffmanTree(reader, 256, allocationBudget, out Vp8lHuffmanTree red))
                return false;
            if (!TryReadHuffmanTree(reader, 256, allocationBudget, out Vp8lHuffmanTree blue))
                return false;
            if (!TryReadHuffmanTree(reader, 256, allocationBudget, out Vp8lHuffmanTree alpha))
                return false;
            if (!TryReadHuffmanTree(reader, 40, allocationBudget, out Vp8lHuffmanTree distance))
                return false;
            groups[group] = new Vp8lHuffmanGroup(green, red, blue, alpha, distance, cacheBits);
        }

        if (cacheSize != 0 && !allocationBudget.TryReserveArray(cacheSize, sizeof(uint))) return false;
        header = new Vp8lImageHeader(width, pixelCount, groups, prefixImage, prefixBits, prefixWidth, cacheBits);
        return true;
    }

    // Whatever a file declares, its joined codes take at most two pooled megabytes and a quarter of its RGBA size.
    private const int Vp8lMaximumJoinedEntries = 1 << 18;

    /// <summary>The coding parameters of one entropy-coded image, read before its pixels.</summary>
    private readonly struct Vp8lImageHeader {
        private readonly int _width;
        private readonly int _pixelCount;
        private readonly Vp8lHuffmanGroup[] _groups;
        private readonly uint[]? _prefixImage;
        private readonly int _prefixBits;
        private readonly int _prefixWidth;
        private readonly int _cacheBits;

        internal Vp8lImageHeader(int width, int pixelCount, Vp8lHuffmanGroup[] groups, uint[]? prefixImage,
            int prefixBits, int prefixWidth, int cacheBits) {
            _width = width;
            _pixelCount = pixelCount;
            _groups = groups;
            _prefixImage = prefixImage;
            _prefixBits = prefixBits;
            _prefixWidth = prefixWidth;
            _cacheBits = cacheBits;
        }

        // A joined table costs a few pixels an entry to fill, so small images and images split into very many groups
        // keep the separate codes.
        private int JoinedLength {
            get {
                long length = (long)_groups.Length << Vp8lHuffmanGroup.JoinedBits;
                return length <= Vp8lMaximumJoinedEntries && length * 8 <= _pixelCount ? (int)length : 0;
            }
        }

        internal bool TryAllocatePixels(Vp8lAllocationBudget allocationBudget, CancellationToken cancellationToken,
            out uint[] pixels) {
            pixels = Array.Empty<uint>();
            if (!allocationBudget.TryReserveArray(_pixelCount, sizeof(uint))) return false;
            cancellationToken.ThrowIfCancellationRequested();
            // Every position is written before the loop ends or the decode fails.
            pixels = AllocateVp8lPixels(_pixelCount);
            return true;
        }

        internal bool TryDecodePixels(LsbBitReader reader, Vp8lPixels pixels, Vp8lAllocationBudget allocationBudget,
            CancellationToken cancellationToken) {
            if (pixels.Length != _pixelCount) return false;
            cancellationToken.ThrowIfCancellationRequested();
            uint[] cache = _cacheBits == 0 ? Array.Empty<uint>() : new uint[1 << _cacheBits];
            int joinedLength = JoinedLength;
            long joinedBytes = (long)joinedLength * sizeof(ulong);
            // The joined table only saves time, so an image that leaves no room for it decodes with the separate codes.
            if (joinedLength != 0 && !allocationBudget.TryReserveBytes(joinedBytes)) joinedLength = 0;
#if NET8_0_OR_GREATER
            ulong[] joined = joinedLength == 0 ? Array.Empty<ulong>() : System.Buffers.ArrayPool<ulong>.Shared.Rent(joinedLength);
            try {
#else
            ulong[] joined = joinedLength == 0 ? Array.Empty<ulong>() : new ulong[joinedLength];
            try {
#endif
                for (int group = 0; group < _groups.Length && joinedLength != 0; group++) {
                    cancellationToken.ThrowIfCancellationRequested();
                    _groups[group].JoinCodes(joined, group << Vp8lHuffmanGroup.JoinedBits);
                }
                return TryDecodeVp8lPixels(reader, pixels, _width, _groups, _prefixImage, _prefixBits, _prefixWidth,
                    cache, _cacheBits, joined, cancellationToken);
            }
            finally {
                if (joinedLength != 0) {
#if NET8_0_OR_GREATER
                    System.Buffers.ArrayPool<ulong>.Shared.Return(joined);
#endif
                    allocationBudget.ReleaseBytes(joinedBytes);
                }
            }
        }
    }

    /// <summary>
    /// Decodes the entropy-coded pixels: runs of literals and cache codes go through
    /// <see cref="DecodeVp8lCodes"/>, and this loop handles what ends such a run, a copy or a change of group.
    /// </summary>
    private static bool TryDecodeVp8lPixels(LsbBitReader reader, Vp8lPixels pixels, int width,
        Vp8lHuffmanGroup[] groups, uint[]? prefixImage, int prefixBits, int prefixWidth,
        uint[] cache, int cacheBits, ulong[] joined, CancellationToken cancellationToken) {
        var state = new Vp8lPixelState(width, groups, prefixImage, prefixBits, prefixWidth, cancellationToken);
        Vp8lHuffmanGroup group = groups[0];
        var cursor = new Vp8lCursor { Offset = reader.Offset, Buffer = reader.Buffer, Count = reader.BitCount };
        if (cursor.Count < 0) return false;
        byte[] input = reader.Input;
        int end = reader.End;
        // Set once the last bytes continue in a zero-padded copy, which starts at this offset of the input.
        int tailStart = -1;
        int boundary = 0;
        while (cursor.Position < pixels.Length) {
            if (cursor.Position >= boundary) {
                if (!state.TryAdvance(cursor.Position, ref group, out boundary)) return false;
                boundary = Math.Min(boundary, pixels.Length);
            }
            int symbol = DecodeVp8lCodes(ref cursor, input, end, pixels, boundary, group, cache, joined);
            if (symbol == 0) continue;
            if (symbol == Vp8lInputLow) {
                // Leaving the padding too means the payload ended long before the pixels did.
                if (tailStart >= 0) return false;
                tailStart = cursor.Offset;
                int remaining = reader.End - tailStart;
                input = new byte[remaining + 2 * Vp8lInputMargin];
                Buffer.BlockCopy(reader.Input, tailStart, input, 0, remaining);
                end = input.Length;
                cursor.Offset = 0;
                continue;
            }
            if (symbol < 0) return false;
            // Length bits, a distance code and distance bits take at most 10, 15 and 18 bits.
            LsbBitReader.RefillWord(input, ref cursor.Offset, ref cursor.Buffer, ref cursor.Count);
            int length = TakeVp8lPrefixValue(symbol - 256, ref cursor.Buffer, ref cursor.Count);
            int entry = Vp8lHuffmanTree.Lookup(group.Distance.Table, cursor.Buffer);
            cursor.Buffer >>= entry & 0xFF;
            cursor.Count -= entry & 0xFF;
            if (entry >> 8 >= 40) return false;
            int distance = MapVp8lDistance(TakeVp8lPrefixValue(entry >> 8, ref cursor.Buffer, ref cursor.Count), width);
            int position = cursor.Position;
            if (distance < 1 || distance > position || length > pixels.Length - position) return false;
            CopyVp8lBackReference(pixels, position, distance, length);
            cursor.Position = position + length;
            // An overlapping copy repeats its last period, so that period alone leaves the same cache.
            if (cacheBits != 0) StoreVp8lCopy(cache, 32 - cacheBits, pixels, position + Math.Max(0, length - distance), position + length);
        }
        if (tailStart >= 0) {
            // Padding that was buffered but not used goes back; padding that was used is an overrun.
            cursor.Offset += tailStart;
            int padding = Math.Max(0, cursor.Offset - reader.End);
            cursor.Offset -= padding;
            cursor.Count -= padding * 8;
            if (cursor.Count < 0) return false;
        }
        reader.Resume(cursor.Offset, cursor.Buffer, cursor.Count);
        return true;
    }

    // One round of the inner loop, or the copy after it, refills twice: 7 bytes taken, then 8 read.
    private const int Vp8lInputMargin = 16;
    private const int Vp8lInputLow = -2;

    /// <summary>The bit state and output position handed between the two decoding loops.</summary>
    private struct Vp8lCursor {
        internal int Offset;
        internal ulong Buffer;
        internal int Count;
        internal int Position;
    }

    /// <summary>
    /// Decodes literals and color cache codes of one group up to <paramref name="boundary"/> and returns zero there,
    /// the symbol of a copy's length as soon as one follows, <see cref="Vp8lInputLow"/> near the end of the input, or
    /// another negative value for an invalid code. It calls nothing, so the bit state stays in registers. A pixel read from the cache is already in it; only literals store colors.
    /// </summary>
    private static int DecodeVp8lCodes(ref Vp8lCursor cursor, byte[] input, int end, Vp8lPixels pixels, int boundary,
        Vp8lHuffmanGroup group, uint[] cache, ulong[] joined) {
        int offset = cursor.Offset;
        ulong buffer = cursor.Buffer;
        int count = cursor.Count;
        int position = cursor.Position;
        int[] greenTable = group.Green.Table;
        int cacheShift = group.CacheShift;
        int joinedStart = group.JoinedStart;
        // Joined codes cover up to three pixels, which must share a group and fit the output.
        int joinedEnd = joinedStart < 0 ? 0 : boundary - 2;
        int result = 0;
        while (position < boundary) {
            if (offset > end - Vp8lInputMargin) {
                result = Vp8lInputLow;
                break;
            }
            // Always topping up costs less than guessing when it is due.
            LsbBitReader.RefillWord(input, ref offset, ref buffer, ref count);
            int entry;
            if (position < joinedEnd) {
                ulong codes = joined[joinedStart + ((int)buffer & Vp8lHuffmanGroup.JoinedMask)];
                int cached = (int)(codes >> 6) & 3;
                if (cached != 0) {
                    uint first = cache[(int)(codes >> 16) & 0xFFF];
                    uint second = cache[(int)(codes >> 28) & 0xFFF];
                    uint third = cache[(int)(codes >> 40) & 0xFFF];
                    buffer >>= (int)codes & 63;
                    count -= (int)codes & 63;
                    if (first == 0 || second == 0 || third == 0) {
                        // A slot nothing was stored in reads as transparent black, whose own slot is the first.
                        if (first == 0) cache[0] = 0;
                        second = cache[(int)(codes >> 28) & 0xFFF];
                        if (second == 0) cache[0] = 0;
                        third = cache[(int)(codes >> 40) & 0xFFF];
                        if (third == 0) cache[0] = 0;
                    }
                    // Pixels past the joined ones are written again by the codes that follow.
                    pixels[position] = first;
                    pixels[position + 1] = second;
                    pixels[position + 2] = third;
                    position += cached;
                    continue;
                }
                entry = (int)(codes >> 32);
                if ((codes & Vp8lHuffmanGroup.JoinedPartial) == 0) {
                    buffer >>= (int)codes & 63;
                    count -= (int)codes & 63;
                    pixels[position++] = (uint)entry;
                    if (cache.Length != 0) cache[(int)((0x1E35A7BDU * (uint)entry) >> cacheShift)] = (uint)entry;
                    continue;
                }
                // The entry is empty when the green code is longer than the bits looked at.
                if (entry == 0) entry = Vp8lHuffmanTree.Lookup(greenTable, buffer);
            } else {
                entry = Vp8lHuffmanTree.Lookup(greenTable, buffer);
            }
            buffer >>= entry & 0xFF;
            count -= entry & 0xFF;
            int symbol = entry >> 8;
            uint color;
            if (symbol < 256) {
                if (group.HasConstantRedBlueAlpha) {
                    color = group.ConstantRedBlueAlpha | (uint)symbol << 8;
                } else {
                    // Codes are at most 15 bits, so the 45 bits buffered at least cover the first three.
                    entry = Vp8lHuffmanTree.Lookup(group.Red.Table, buffer);
                    buffer >>= entry & 0xFF;
                    count -= entry & 0xFF;
                    color = (uint)(entry >> 8) << 16 | (uint)symbol << 8;
                    entry = Vp8lHuffmanTree.Lookup(group.Blue.Table, buffer);
                    buffer >>= entry & 0xFF;
                    count -= entry & 0xFF;
                    color |= (uint)(entry >> 8);
                    LsbBitReader.RefillWord(input, ref offset, ref buffer, ref count);
                    entry = Vp8lHuffmanTree.Lookup(group.Alpha.Table, buffer);
                    buffer >>= entry & 0xFF;
                    count -= entry & 0xFF;
                    // Red, blue and alpha alphabets have 256 symbols, so each value fits its byte.
                    color |= (uint)(entry >> 8) << 24;
                }
                if (cache.Length != 0) cache[(int)((0x1E35A7BDU * color) >> cacheShift)] = color;
            } else if (symbol >= 280) {
                symbol -= 280;
                if ((uint)symbol >= (uint)cache.Length) {
                    result = -1;
                    break;
                }
                color = cache[symbol];
                if (color == 0) cache[0] = 0;
            } else {
                result = symbol;
                break;
            }
            pixels[position++] = color;
        }
        cursor.Offset = offset;
        cursor.Buffer = buffer;
        cursor.Count = count;
        cursor.Position = position;
        return result;
    }

    // Reads the extra bits of a length or distance; the caller has buffered them.
    [System.Runtime.CompilerServices.MethodImpl(System.Runtime.CompilerServices.MethodImplOptions.AggressiveInlining)]
    private static int TakeVp8lPrefixValue(int prefix, ref ulong buffer, ref int count) {
        if (prefix < 4) return prefix + 1;
        int extraBits = (prefix - 2) >> 1;
        int value = ((2 + (prefix & 1)) << extraBits) + (int)(buffer & ((1UL << extraBits) - 1UL)) + 1;
        buffer >>= extraBits;
        count -= extraBits;
        return value;
    }

    /// <summary>Stores copied colors in the color cache, skipping repeats of the color just stored.</summary>
    private static void StoreVp8lCopy(uint[] cache, int shift, Vp8lPixels pixels, int start, int end) {
        uint previous = pixels[start];
        cache[(int)((0x1E35A7BDU * previous) >> shift)] = previous;
        for (int index = start + 1; index < end; index++) {
#if NET8_0_OR_GREATER
            index = SkipVp8lRepeats(pixels, index, end);
#endif
            uint color = pixels[index];
            if (color == previous) continue;
            cache[(int)((0x1E35A7BDU * color) >> shift)] = color;
            previous = color;
        }
    }

    /// <summary>State the pixel loop needs only at group boundaries.</summary>
    private sealed class Vp8lPixelState {
        private readonly int _width;
        private readonly Vp8lHuffmanGroup[] _groups;
        private readonly uint[]? _prefixImage;
        private readonly int _prefixBits;
        private readonly int _prefixWidth;
        private readonly CancellationToken _cancellationToken;
        private int _nextCancellationCheck;
        private int _nextGroupPosition;

        internal Vp8lPixelState(int width, Vp8lHuffmanGroup[] groups, uint[]? prefixImage, int prefixBits,
            int prefixWidth, CancellationToken cancellationToken) {
            _width = width;
            _groups = groups;
            _prefixImage = prefixImage;
            _prefixBits = prefixBits;
            _prefixWidth = prefixWidth;
            _cancellationToken = cancellationToken;
            _nextGroupPosition = prefixImage == null ? int.MaxValue : 0;
        }

        /// <summary>
        /// Checks cancellation and selects the group at <paramref name="position"/> when either is
        /// due; returns the next position at which either is due again.
        /// </summary>
        internal bool TryAdvance(int position, ref Vp8lHuffmanGroup group, out int boundary) {
            // Backreferences advance by several pixels and can skip exact multiples.
            if (position >= _nextCancellationCheck) {
                _cancellationToken.ThrowIfCancellationRequested();
                _nextCancellationCheck = position + 4096;
            }
            if (position >= _nextGroupPosition) {
                int y = position / _width;
                int x = position - y * _width;
                int row = (y >> _prefixBits) * _prefixWidth;
                int block = x >> _prefixBits;
                uint selector = _prefixImage![row + block] >> 8 & 0xFFFFU;
                if (selector >= (uint)_groups.Length) {
                    boundary = 0;
                    return false;
                }
                group = _groups[(int)selector];
                // Reuse this group up to the next block of another group or the end of the row.
                // A copy may jump past it; its next encoded symbol selects
                // the group at the new position, not inside copied pixels.
                do block++;
                while (block < _prefixWidth && (_prefixImage[row + block] >> 8 & 0xFFFFU) == selector);
                _nextGroupPosition = y * _width + Math.Min(_width, block << _prefixBits);
            }
            boundary = Math.Min(_nextCancellationCheck, _nextGroupPosition);
            return true;
        }
    }

    /// <summary>Copies an LZ77 backreference whose source may overlap the destination.</summary>
    private static void CopyVp8lBackReference(Vp8lPixels pixels, int position, int distance, int length) {
        int source = position - distance;
        if (length <= 16) {
            // A forward pixel loop repeats overlapping patterns and avoids call overhead on short runs.
            for (int index = 0; index < length; index++) pixels[position + index] = pixels[source + index];
            return;
        }
        if (distance >= length) {
            CopyVp8lPixels(pixels, source, pixels, position, length);
            return;
        }
        if (distance == 1) {
            uint color = pixels[source];
#if NET8_0_OR_GREATER
            pixels.Slice(position, length).Fill(color);
#else
            for (int index = 0; index < length; index++) pixels[position + index] = color;
#endif
            return;
        }
        // The copied span repeats with the backreference period. Copying from its start while the
        // written length stays a whole number of periods doubles the span on each pass.
        int copied = 0;
        int available = distance;
        while (copied < length) {
            int chunk = Math.Min(available, length - copied);
            CopyVp8lPixels(pixels, source, pixels, position + copied, chunk);
            copied += chunk;
            available += chunk;
        }
    }

    private static void CopyVp8lPixels(Vp8lPixels source, int sourceIndex, Vp8lPixels destination, int destinationIndex, int length) {
#if NET8_0_OR_GREATER
        source.Slice(sourceIndex, length).CopyTo(destination.Slice(destinationIndex, length));
#else
        Array.Copy(source, sourceIndex, destination, destinationIndex, length);
#endif
    }

    internal static int FindMaximumVp8lGroup(
        uint[] prefixImage,
        CancellationToken cancellationToken) {
        int maximumGroup = 0;
        for (int index = 0; index < prefixImage.Length; index++) {
            if ((index & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
            int group = (int)((prefixImage[index] >> 8) & 0xFFFFU);
            if (group > maximumGroup) maximumGroup = group;
        }
        return maximumGroup;
    }

    private static int MapVp8lDistance(int distanceCode, int width) {
        if (distanceCode > 120) return distanceCode - 120;
        if (distanceCode < 1) return 0;
        int index = (distanceCode - 1) * 2;
        int distance = Vp8lDistanceMap[index] + Vp8lDistanceMap[index + 1] * width;
        return Math.Max(1, distance);
    }

    private static void AddToVp8lCache(uint[] cache, int cacheBits, uint color) {
        if (cacheBits == 0) return;
        int index = (int)((0x1E35A7BDU * color) >> (32 - cacheBits));
        cache[index] = color;
    }

    private static int DivideRoundUp(int value, int divisor) => checked((value + divisor - 1) / divisor);

    internal sealed class Vp8lAllocationBudget {
        private long _reservedBytes;

        internal bool TryReserveArray(long elements, int elementSize) {
            if (elements < 0 || elementSize < 1) return false;
            return TryReserveBytes(checked(elements * elementSize + 24L));
        }

        internal bool TryReserveBytes(long bytes) {
            if (bytes < 0 || _reservedBytes > OfficeRasterGuards.MaxDecodedBytes - bytes) return false;
            _reservedBytes += bytes;
            return true;
        }

        /// <summary>Gives back the reservation of a buffer that is no longer in use.</summary>
        internal void ReleaseBytes(long bytes) => _reservedBytes -= bytes;

        // Green alphabets reach 280 + 2048 symbols with the largest color cache.
        private const int MaximumAlphabet = 280 + 2048;
        private int[]?[]? _singleSymbolTables;

        /// <summary>
        /// Returns the prefix table for a code with one symbol: a root level whose entries all decode that
        /// symbol with zero bits. Images can declare up to 65,536 groups of five codes, so one table per
        /// symbol is shared for the whole decode and reserved once.
        /// </summary>
        internal bool TryGetSingleSymbolTable(int symbol, out int[] table) {
            table = Array.Empty<int>();
            if ((uint)symbol >= MaximumAlphabet) return false;
            if (_singleSymbolTables == null) {
                if (!TryReserveArray(MaximumAlphabet, IntPtr.Size)) return false;
                _singleSymbolTables = new int[]?[MaximumAlphabet];
            }
            int[]? shared = _singleSymbolTables[symbol];
            if (shared == null) {
                if (!TryReserveArray(1 << Vp8lHuffmanTree.RootBits, sizeof(int))) return false;
                shared = new int[1 << Vp8lHuffmanTree.RootBits];
#if NET8_0_OR_GREATER
                Array.Fill(shared, symbol << 8);
#else
                for (int index = 0; index < shared.Length; index++) shared[index] = symbol << 8;
#endif
                _singleSymbolTables[symbol] = shared;
            }
            table = shared;
            return true;
        }
    }

    private sealed class Vp8lHuffmanGroup {
        internal Vp8lHuffmanGroup(Vp8lHuffmanTree green, Vp8lHuffmanTree red,
            Vp8lHuffmanTree blue, Vp8lHuffmanTree alpha, Vp8lHuffmanTree distance, int cacheBits) {
            CacheShift = 32 - cacheBits;
            Green = green;
            Red = red;
            Blue = blue;
            Alpha = alpha;
            Distance = distance;
            if (red.IsSingleSymbol && blue.IsSingleSymbol && alpha.IsSingleSymbol) {
                HasConstantRedBlueAlpha = true;
                ConstantRedBlueAlpha = (uint)((alpha.Table[0] >> 8) << 24 | (red.Table[0] >> 8) << 16 | (blue.Table[0] >> 8));
            }
        }
        /// <summary>Gets the shift that turns a hashed color into its color cache slot.</summary>
        internal int CacheShift { get; }

        /// <summary>Bits resolved by one look at a joined table.</summary>
        internal const int JoinedBits = 9;
        internal const int JoinedMask = (1 << JoinedBits) - 1;
        /// <summary>Marks a joined entry whose upper half is a green code instead of a pixel.</summary>
        internal const ulong JoinedPartial = 0x100;

        /// <summary>Gets where this group's joined table starts, or a negative value without one.</summary>
        internal int JoinedStart { get; private set; } = -1;

        /// <summary>
        /// Fills the table that resolves, in one look at the next <see cref="JoinedBits"/> bits, up to three color cache
        /// codes or all four codes of a literal. Every entry holds the bits it takes in bits 0 to 5. Cache codes put
        /// their number in bits 6 and 7 and their slots in twelve bits each from bit 16; a literal puts its color in the
        /// upper half. Any other entry has <see cref="JoinedPartial"/> set and the green code in the upper half, or zero
        /// there when that code is longer than the bits looked at.
        /// </summary>
        internal void JoinCodes(ulong[] joined, int start) {
            JoinedStart = start;
            int[] greenTable = Green.Table;
            for (int bits = 0; bits <= JoinedMask; bits++) {
                int green = Vp8lHuffmanTree.Lookup(greenTable, (ulong)bits);
                int length = green & 0xFF, symbol = green >> 8;
                ulong entry = length > JoinedBits ? JoinedPartial : (ulong)(uint)green << 32 | JoinedPartial;
                if (length <= JoinedBits && symbol >= 280) {
                    entry = (ulong)(symbol - 280) << 16;
                    ulong codes = 1;
                    for (; codes < 3; codes++) {
                        int next = Vp8lHuffmanTree.Lookup(greenTable, (ulong)bits >> length);
                        if (next >> 8 < 280 || length + (next & 0xFF) > JoinedBits) break;
                        length += next & 0xFF;
                        entry |= (ulong)((next >> 8) - 280) << (int)(16 + 12 * codes);
                    }
                    ulong found = codes;
                    // Unused slots repeat the first one, so reading all three never meets an empty slot by chance.
                    for (; codes < 3; codes++) entry |= (ulong)(symbol - 280) << (int)(16 + 12 * codes);
                    entry |= found << 6 | (uint)length;
                } else if (length <= JoinedBits && symbol < 256) {
                    int red = Vp8lHuffmanTree.Lookup(Red.Table, (ulong)bits >> length);
                    length += red & 0xFF;
                    if (length <= JoinedBits) {
                        int blue = Vp8lHuffmanTree.Lookup(Blue.Table, (ulong)bits >> length);
                        length += blue & 0xFF;
                        int alpha = Vp8lHuffmanTree.Lookup(Alpha.Table, (ulong)bits >> length);
                        length += alpha & 0xFF;
                        if (length <= JoinedBits) {
                            uint color = (uint)(alpha >> 8) << 24 | (uint)(red >> 8) << 16 | (uint)symbol << 8 | (uint)(blue >> 8);
                            entry = (ulong)color << 32 | (uint)length;
                        }
                    }
                }
                joined[start + bits] = entry;
            }
        }

        /// <summary>Gets whether literals take red, blue and alpha from single-symbol codes that read no bits.</summary>
        internal bool HasConstantRedBlueAlpha { get; }
        /// <summary>Gets the red, blue and alpha bits shared by every literal when <see cref="HasConstantRedBlueAlpha"/> is set.</summary>
        internal uint ConstantRedBlueAlpha { get; }
        internal Vp8lHuffmanTree Green { get; }
        internal Vp8lHuffmanTree Red { get; }
        internal Vp8lHuffmanTree Blue { get; }
        internal Vp8lHuffmanTree Alpha { get; }
        internal Vp8lHuffmanTree Distance { get; }
    }
}
