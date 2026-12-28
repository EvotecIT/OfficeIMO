using System.Buffers.Binary;
using System.Runtime.CompilerServices;
#if NET8_0_OR_GREATER
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
#endif

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeDeflateStreamValidator {
        // A lookup entry holds the bits of its code and extra value together in bits 0-7, those of the code alone in bits
        // 8-11 and the literal, or the base of the length or distance, in bits 12-26. An entry without a mark is a length
        // or distance, a negative one leads to a second table, and zero is a code that isn't assigned.
        private const int InflateEnd = 1 << 27, InflateInvalid = 1 << 28, InflateLiteral = 1 << 29;
        private static readonly int[] NoInflateEntries = new int[1];

        /// <summary>Why a run of the symbol loop stopped: at a limit, after a block's end, or before a symbol that is damaged.</summary>
        private enum InflateRun { Paused, BlockEnd, Unsettled }

        private readonly partial struct HuffmanTable {
            /// <summary>Builds a bounded two-level lookup from the already validated canonical codes.</summary>
            [MethodImpl(MethodImplOptions.NoInlining)]
            internal int[] GetFastLookup(int[] scratch, bool distanceTree, out int rootBits) {
                int maximumBits = _maximumLength;
                rootBits = Math.Min(distanceTree ? 6 : 10, maximumBits);
                if (_counts == null || _firstCodes == null || _firstSymbols == null || _symbols == null)
                    return Array.Empty<int>();
                int rootSize = 1 << rootBits;
                int rootMask = rootSize - 1;
                Array.Clear(scratch, 0, rootSize);
                for (int length = 1; length <= maximumBits; length++) {
                    for (int offset = 0; offset < _counts[length]; offset++) {
                        int reversed = ReverseCode(_firstCodes[length] + offset, length);
                        if (length <= rootBits) {
                            int entry = CreateInflateEntry(_symbols[_firstSymbols[length] + offset], length, distanceTree);
                            for (int index = reversed; index < rootSize; index += 1 << length) scratch[index] = entry;
                        } else {
                            int prefix = reversed & rootMask;
                            scratch[prefix] = Math.Min(scratch[prefix], -(length - rootBits));
                        }
                    }
                }
                if (maximumBits <= rootBits) return scratch;
                int next = rootSize;
                for (int prefix = 0; prefix < rootSize; prefix++) {
                    if (scratch[prefix] >= 0) continue;
                    int extraBits = -scratch[prefix];
                    int size = 1 << extraBits;
                    Array.Clear(scratch, next, size);
                    scratch[prefix] = int.MinValue | (next << 4) | extraBits;
                    next += size;
                }
                for (int length = rootBits + 1; length <= maximumBits; length++) {
                    for (int offset = 0; offset < _counts[length]; offset++) {
                        int reversed = ReverseCode(_firstCodes[length] + offset, length);
                        int pointer = scratch[reversed & rootMask];
                        int start = (pointer & int.MaxValue) >> 4;
                        int size = 1 << (pointer & 15);
                        int entry = CreateInflateEntry(_symbols[_firstSymbols[length] + offset], length, distanceTree);
                        for (int index = reversed >> rootBits; index < size; index += 1 << (length - rootBits))
                            scratch[start + index] = entry;
                    }
                }
                return scratch;
            }

            private static int CreateInflateEntry(int symbol, int bits, bool distanceTree) {
                if (distanceTree) {
                    if ((uint)symbol >= (uint)DistanceBases.Length) return InflateInvalid;
                    return CreateInflateEntry(DistanceBases[symbol], DistanceExtraBits[symbol], bits);
                }
                if (symbol < 256) return InflateLiteral | CreateInflateEntry(symbol, 0, bits);
                if (symbol == 256) return InflateEnd | CreateInflateEntry(0, 0, bits);
                if (symbol > 285) return InflateInvalid;
                return CreateInflateEntry(LengthBases[symbol - 257], LengthExtraBits[symbol - 257], bits);
            }

            private static int CreateInflateEntry(int value, int extraBits, int bits) => value << 12 | bits << 8 | (bits + extraBits);

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static int ReverseCode(int code, int length) {
#if NET8_0_OR_GREATER
                if (System.Runtime.Intrinsics.Arm.ArmBase.IsSupported)
                    return (int)(System.Runtime.Intrinsics.Arm.ArmBase.ReverseElementBits((uint)code) >> (32 - length));
#endif
                uint value = (uint)code;
                value = ((value & 0x5555U) << 1) | ((value >> 1) & 0x5555U);
                value = ((value & 0x3333U) << 2) | ((value >> 2) & 0x3333U);
                value = ((value & 0x0F0FU) << 4) | ((value >> 4) & 0x0F0FU);
                value = ((value & 0x00FFU) << 8) | (value >> 8);
                return (int)(value >> (16 - length));
            }

        }

        private sealed partial class DeflateBitReader {
            /// <summary>Keeps the memory reservoir local while complete source and destination windows are available.</summary>
            internal bool TryInflateBlockFast(HuffmanTable literals, HuffmanTable distances,
                byte[] output, int outputLength, ref int written, int[] literalScratch, int[] distanceScratch,
                Action<int>? publish, ref int nextPublication, CancellationToken cancellationToken) {
                if (_stream != null) return false;
                int outputPosition = written;
                int[] literalTable = literals.GetFastLookup(literalScratch, distanceTree: false, out int literalBits);
                int[] distanceTable = distances.GetFastLookup(distanceScratch, distanceTree: true, out int distanceBits);
                if (literalTable.Length == 0) return false;
                if (distanceTable.Length == 0) distanceTable = NoInflateEntries;
                int literalMask = (1 << literalBits) - 1;
                int distanceMask = (1 << distanceBits) - 1;
                ulong reservoir = _buffer;
                int available = _bufferedBits;
                int position = checked((int)_readOffset);
                int end = checked((int)_end);
#if NET8_0_OR_GREATER
                ref byte input = ref MemoryMarshal.GetArrayDataReference(_bytes);
                ref byte destination = ref MemoryMarshal.GetArrayDataReference(output);
#else
                byte[] input = _bytes, destination = output;
#endif
                // The last match of a run is up to 258 bytes long, and its copy can write 31 more.
                int outputLimit = outputLength - 288;
                cancellationToken.ThrowIfCancellationRequested();

                while (outputPosition < outputLimit && position <= end - 8) {
                    if (outputPosition >= nextPublication) PublishInflatedPrefix(outputPosition, publish!, ref nextPublication, cancellationToken);
                    cancellationToken.ThrowIfCancellationRequested();
                    int pause = Math.Min(nextPublication, outputPosition + Math.Min(outputLimit - outputPosition, 16384));
                    InflateRun run = InflateSymbols(_bytes, end - 8, ref position, ref reservoir, ref available, literalTable, literalBits,
                        distanceTable, distanceBits, output, ref outputPosition, pause, windowSize: 0, wrapped: 0);
                    if (run == InflateRun.Unsettled) return false;
                    if (run == InflateRun.BlockEnd) {
                        written = outputPosition;
                        SaveInflateState(position, reservoir, available);
                        return true;
                    }
                }
                // Near an end of either window every bit and byte is counted before it is used.
                int symbols = 0;
                while (true) {
                    if (outputPosition >= nextPublication) PublishInflatedPrefix(outputPosition, publish!, ref nextPublication, cancellationToken);
                    if ((symbols++ & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                    if (position <= end - 8) Refill64(ref input, ref position, ref reservoir, ref available);
                    for (; available <= 56 && position < end; available += 8) reservoir |= (ulong)_bytes[position++] << available;
                    int entry = LookupEntry(literalTable, reservoir, literalBits, literalMask);
                    // A match's length bits are counted with its code.
                    if (entry == 0 || (entry & InflateInvalid) != 0 || (entry & 255) > available) return false;
                    int length = InflateValue(entry, reservoir);
                    reservoir >>= entry;
                    available -= entry & 255;
                    if ((entry & InflateLiteral) != 0) {
                        if (outputPosition == outputLength) return false;
                        output[outputPosition++] = (byte)length;
                        continue;
                    }
                    if ((entry & InflateEnd) != 0) break;

                    entry = LookupEntry(distanceTable, reservoir, distanceBits, distanceMask);
                    if (entry == 0 || (entry & InflateInvalid) != 0 || (entry & 255) > available) return false;
                    int distance = InflateValue(entry, reservoir);
                    reservoir >>= entry;
                    available -= entry & 255;
                    if (distance > outputPosition || length > outputLength - outputPosition) return false;
                    if (length + 31 <= outputLength - outputPosition) CopyInflateMatch(ref destination, outputPosition, length, distance);
                    else for (int index = outputPosition; index < outputPosition + length; index++) output[index] = output[index - distance];
                    outputPosition += length;
                }
                written = outputPosition;
                SaveInflateState(position, reservoir, available);
                return true;
            }

            /// <summary>Decodes symbols while the output is short of <paramref name="pause"/> and the input position is at most
            /// <paramref name="inputLimit"/>, from which eight bytes can be read. Up to 257 bytes are decoded, and 31 more
            /// written, past the pause. In a window of <paramref name="windowSize"/> that has wrapped, matches can reach
            /// <paramref name="wrapped"/> bytes behind its start.</summary>
            internal static InflateRun InflateSymbols(byte[] source, int inputLimit, ref int sourcePosition, ref ulong bitReservoir,
                ref int bitsAvailable, int[] literalTable, int literalBits, int[] distanceTable, int distanceBits,
                byte[] target, ref int targetPosition, int pause, int windowSize, long wrapped) {
                int position = sourcePosition, available = bitsAvailable, outputPosition = targetPosition;
                ulong reservoir = bitReservoir;
                int literalMask = (1 << literalBits) - 1, distanceMask = (1 << distanceBits) - 1;
                InflateRun result = InflateRun.Paused;
#if NET8_0_OR_GREATER
                ref byte input = ref MemoryMarshal.GetArrayDataReference(source);
                ref byte output = ref MemoryMarshal.GetArrayDataReference(target);
#else
                byte[] input = source, output = target;
#endif
                if (position <= inputLimit) {
                    // Eight input bytes bound each refill; 56..63 counted bits retain partial-byte lookahead.
                    Refill64(ref input, ref position, ref reservoir, ref available);
                    // The entry of the next symbol is always looked up already, with at least 56 bits behind it.
                    int entry = RootEntry(literalTable, reservoir, literalMask);
                    while (outputPosition < pause && position <= inputLimit) {
                        if ((entry & InflateLiteral) == 0) {
                            if (entry < 0) entry = SecondEntry(literalTable, entry, reservoir, literalBits);
                            if ((entry & InflateLiteral) == 0) {
                                if (entry == 0 || (entry & (InflateInvalid | InflateEnd)) != 0) {
                                    result = InflateRun.Unsettled;
                                    if ((entry & InflateEnd) != 0) {
                                        reservoir >>= entry;
                                        available -= entry & 255;
                                        result = InflateRun.BlockEnd;
                                    }
                                    break;
                                }
                                // A complete match takes at most 15 + 5 + 15 + 13 bits.
                                int length = InflateValue(entry, reservoir);
                                ulong rest = reservoir >> entry;
                                int second = RootEntry(distanceTable, rest, distanceMask);
                                if (second < 0) second = SecondEntry(distanceTable, second, rest, distanceBits);
                                int distance = InflateValue(second, rest);
                                if (second == 0 || (second & InflateInvalid) != 0 || distance > outputPosition + wrapped) {
                                    result = InflateRun.Unsettled;
                                    break;
                                }
                                reservoir = rest >> second;
                                available -= (entry & 255) + (second & 255);
                                // Looking ahead before the copy lets both run at the same time.
                                Refill64(ref input, ref position, ref reservoir, ref available);
                                entry = RootEntry(literalTable, reservoir, literalMask);
                                if (distance <= outputPosition) CopyInflateMatch(ref output, outputPosition, length, distance);
                                else CopyWrappedMatch(target, outputPosition, length, distance, windowSize);
                                outputPosition += length;
                                continue;
                            }
                        }
                        // Three literals take at most 15 + 10 + 10 bits, which leaves enough for any code after them.
                        StoreInflated(ref output, outputPosition++, (byte)(entry >> 12));
                        reservoir >>= entry;
                        available -= entry & 255;
                        entry = RootEntry(literalTable, reservoir, literalMask);
                        if ((entry & InflateLiteral) != 0) {
                            StoreInflated(ref output, outputPosition++, (byte)(entry >> 12));
                            reservoir >>= entry;
                            available -= entry & 255;
                            entry = RootEntry(literalTable, reservoir, literalMask);
                            if ((entry & InflateLiteral) != 0) {
                                StoreInflated(ref output, outputPosition++, (byte)(entry >> 12));
                                reservoir >>= entry;
                                available -= entry & 255;
                                entry = RootEntry(literalTable, reservoir, literalMask);
                            }
                        }
                        Refill64(ref input, ref position, ref reservoir, ref available);
                    }
                }
                sourcePosition = position;
                bitReservoir = reservoir;
                bitsAvailable = available;
                targetPosition = outputPosition;
                return result;
            }

            /// <summary>Copies a match that starts before the window's first byte, so at its other end.</summary>
            private static void CopyWrappedMatch(byte[] window, int written, int length, int distance, int windowSize) {
                int first = Math.Min(length, distance - written);
                Buffer.BlockCopy(window, windowSize - (distance - written), window, written, first);
                // The rest starts at the window's first byte and can overlap its own copy.
                for (int index = first; index < length; index++) window[written + index] = window[written + index - distance];
            }

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            internal static int LookupEntry(int[] table, ulong reservoir, int rootBits, int mask) {
                int entry = RootEntry(table, reservoir, mask);
                return entry < 0 ? SecondEntry(table, entry, reservoir, rootBits) : entry;
            }

            // Construction initialized every root slot and every subtable slot, with ordinary checked writes into this
            // exclusively owned array. The mask and pointer both come from that completed construction.
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static int RootEntry(int[] table, ulong reservoir, int mask) =>
#if NET8_0_OR_GREATER
                Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(table), (nint)((uint)reservoir & (uint)mask));
#else
                table[(int)reservoir & mask];
#endif

            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            private static int SecondEntry(int[] table, int pointer, ulong reservoir, int rootBits) {
                int index = ((pointer & int.MaxValue) >> 4) + ((int)(reservoir >> rootBits) & ((1 << (pointer & 15)) - 1));
#if NET8_0_OR_GREATER
                return Unsafe.Add(ref MemoryMarshal.GetArrayDataReference(table), index);
#else
                return table[index];
#endif
            }

            /// <summary>The literal, length or distance of an entry whose code is the next in the reservoir.</summary>
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            internal static int InflateValue(int entry, ulong reservoir) =>
                ((entry >> 12) & 0x7FFF) + (int)((reservoir & ((1UL << entry) - 1)) >> (entry >> 8 & 15));

            // The decoding loops hold the first byte of a window on current runtimes and the array itself on older ones, so
            // these three helpers exist for both.
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
#if NET8_0_OR_GREATER
            internal static void Refill64(ref byte source, ref int position, ref ulong reservoir, ref int available) {
                ulong value = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref source, position));
#else
            internal static void Refill64(ref byte[] source, ref int position, ref ulong reservoir, ref int available) {
                ulong value = BitConverter.ToUInt64(source, position);
#endif
                if (!BitConverter.IsLittleEndian) value = BinaryPrimitives.ReverseEndianness(value);
                reservoir |= value << available;
                position += 7 - (available >> 3);
                available |= 56;
            }

            private void SaveInflateState(int position, ulong reservoir, int available) {
                _readOffset = position;
                _buffer = reservoir;
                _bufferedBits = available;
                long consumedBits = ((long)position << 3) - available;
                _byteOffset = consumedBits >> 3;
                _bitOffset = (int)(consumedBits & 7);
            }

            /// <summary>Stores one decoded byte at a position the caller has checked.</summary>
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
#if NET8_0_OR_GREATER
            internal static void StoreInflated(ref byte output, int position, byte value) => Unsafe.Add(ref output, position) = value;
#else
            internal static void StoreInflated(ref byte[] output, int position, byte value) => output[position] = value;
#endif

            /// <summary>Copies established history; the caller reserves 31 bytes beyond the logical match.</summary>
#if NET8_0_OR_GREATER
            [MethodImpl(MethodImplOptions.AggressiveInlining)]
            internal static void CopyInflateMatch(ref byte output, int written, int length, int distance) {
                if (distance == 1) {
                    var repeated = Vector128.Create(Unsafe.Add(ref output, written - 1));
                    for (int copied = 0; copied < length; copied += 16)
                        Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, written + copied), repeated);
                    return;
                }
                if (distance >= 16) {
                    // Most matches end within 32 bytes, while whether they pass 16 is hard to predict.
                    ref byte target = ref Unsafe.Add(ref output, written);
                    ref byte history = ref Unsafe.Subtract(ref target, distance);
                    nint copied = 0;
                    do {
                        Unsafe.WriteUnaligned(ref Unsafe.Add(ref target, copied), Unsafe.ReadUnaligned<Vector128<byte>>(ref Unsafe.Add(ref history, copied)));
                        Unsafe.WriteUnaligned(ref Unsafe.Add(ref target, copied + 16), Unsafe.ReadUnaligned<Vector128<byte>>(ref Unsafe.Add(ref history, copied + 16)));
                        copied += 32;
                    } while (copied < length);
                    return;
                }
                int offset = 0;
                int stableDistance = distance;
                if (distance < 8) {
                    int prefix = Math.Min(8, length);
                    for (; offset < prefix; offset++)
                        Unsafe.Add(ref output, written + offset) = Unsafe.Add(ref output, written - distance + offset);
                    stableDistance = ((7 / distance) + 1) * distance;
                }
                for (; offset < length; offset += 8) {
                    ulong value = Unsafe.ReadUnaligned<ulong>(ref Unsafe.Add(ref output, written + offset - stableDistance));
                    Unsafe.WriteUnaligned(ref Unsafe.Add(ref output, written + offset), value);
                }
            }
#else
            internal static void CopyInflateMatch(ref byte[] output, int written, int length, int distance) {
                byte[] history = output;
                int source = written - distance;
                if (length > 32 && distance >= length) {
                    Buffer.BlockCopy(history, source, history, written, length);
                    return;
                }
                for (int end = written + length; written < end;) history[written++] = history[source++];
            }
#endif
        }
    }
}
