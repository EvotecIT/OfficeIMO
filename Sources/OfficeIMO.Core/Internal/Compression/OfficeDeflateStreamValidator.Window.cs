#if NET8_0_OR_GREATER
using System.Buffers;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;

namespace OfficeIMO.Core.Internal {
    internal static partial class OfficeDeflateStreamValidator {
        /// <summary>
        /// Table-driven lookups for one compressed block. The streaming decoders use them while at least eight input bytes
        /// are buffered; any symbol the tables don't settle is left, unconsumed, to the bit-at-a-time decoder.
        /// </summary>
        private sealed class FastBlockTables : IDisposable {
            private int[]? _literalScratch;
            private int[]? _distanceScratch;
            internal int[] Literals = Array.Empty<int>();
            internal int[] Distances = Array.Empty<int>();
            internal int LiteralBits, LiteralMaximumBits, DistanceBits;
            internal bool Ready;

            internal void Build(HuffmanTable literals, HuffmanTable distances) {
                _literalScratch ??= ArrayPool<int>.Shared.Rent(1 << 15);
                _distanceScratch ??= ArrayPool<int>.Shared.Rent(1 << 15);
                Literals = literals.GetFastLookup(_literalScratch, distanceTree: false, out LiteralBits, out LiteralMaximumBits);
                Distances = distances.GetFastLookup(_distanceScratch, distanceTree: true, out DistanceBits, out _);
                Ready = Literals.Length != 0 && Distances.Length != 0;
            }

            public void Dispose() {
                if (_literalScratch != null) ArrayPool<int>.Shared.Return(_literalScratch, clearArray: true);
                if (_distanceScratch != null) ArrayPool<int>.Shared.Return(_distanceScratch, clearArray: true);
                _literalScratch = _distanceScratch = null;
                Ready = false;
            }
        }

        /// <summary>
        /// Counts one compressed block's output with the lookup tables, stopping at the block end or before any symbol it
        /// can't settle: an unassigned or reserved code, a distance beyond the output, the output limit, or the end of the
        /// buffered input. Returns whether it consumed the end-of-block code.
        /// </summary>
        private static bool TryCountBlockFast(DeflateBitReader reader, FastBlockTables tables, ref long outputCount,
            long maximumOutputBytes, ref int symbols, CancellationToken cancellationToken) {
            if (!reader.TryBeginWindow(out byte[] window, out int position, out int end, out ulong reservoir, out int available)) return false;
            int[] literalTable = tables.Literals, distanceTable = tables.Distances;
            int literalBits = tables.LiteralBits, literalMaximumBits = tables.LiteralMaximumBits, distanceBits = tables.DistanceBits;
            int literalMask = (1 << literalBits) - 1, distanceMask = (1 << distanceBits) - 1;
            ref byte input = ref MemoryMarshal.GetArrayDataReference(window);
            long count = outputCount;
            bool ended = false;
            while (position <= end - 8) {
                if ((symbols++ & 4095) == 0 && cancellationToken.IsCancellationRequested) break;
                int startPosition = position, startAvailable = available;
                ulong startReservoir = reservoir;
                if (available < literalMaximumBits) DeflateBitReader.Refill64(ref input, ref position, ref reservoir, ref available);
                int entry = DeflateBitReader.LookupEntry(literalTable, reservoir, literalBits, literalMask);
                int action = entry & (3 << 24);
                if (entry == 0 || action == 3 << 24 || (action == 0 && count >= maximumOutputBytes)) {
                    position = startPosition; reservoir = startReservoir; available = startAvailable;
                    break;
                }
                int bits = entry & 15;
                reservoir >>= bits;
                available -= bits;
                if (action == 0) {
                    count++;
                    continue;
                }
                if (action == 1 << 24) {
                    ended = true;
                    break;
                }
                if (available < 33) DeflateBitReader.Refill64(ref input, ref position, ref reservoir, ref available);
                int extraBits = (entry >> 4) & 15;
                int length = ((entry >> 8) & 0xFFFF) + (int)(reservoir & ((1UL << extraBits) - 1));
                reservoir >>= extraBits;
                available -= extraBits;
                entry = DeflateBitReader.LookupEntry(distanceTable, reservoir, distanceBits, distanceMask);
                if (entry == 0 || (entry & (3 << 24)) != 0) {
                    position = startPosition; reservoir = startReservoir; available = startAvailable;
                    break;
                }
                bits = entry & 15;
                reservoir >>= bits;
                available -= bits;
                extraBits = (entry >> 4) & 15;
                int distance = ((entry >> 8) & 0xFFFF) + (int)(reservoir & ((1UL << extraBits) - 1));
                reservoir >>= extraBits;
                available -= extraBits;
                if (distance > count || count > maximumOutputBytes - length) {
                    position = startPosition; reservoir = startReservoir; available = startAvailable;
                    break;
                }
                count += length;
            }
            reader.EndWindow(position, reservoir, available);
            outputCount = count;
            // Only now, so that a cancelled caller still learns how much was decoded.
            cancellationToken.ThrowIfCancellationRequested();
            return ended;
        }

        private sealed partial class DeflateBitReader {
            /// <summary>
            /// Exposes the unread part of the buffered input, with the reservoir, to a table-driven loop. In stream mode a
            /// window with fewer than eight bytes left is reloaded from the current position first.
            /// </summary>
            internal bool TryBeginWindow(out byte[] window, out int position, out int end, out ulong reservoir, out int available) {
                window = _bytes;
                reservoir = _buffer;
                available = _bufferedBits;
                position = end = 0;
                if (_stream == null) {
                    position = checked((int)_readOffset);
                    end = checked((int)_end);
                } else {
                    if (_readOffset >= _end) return false;
                    bool buffered = _readOffset >= _streamBufferStart && _readOffset - _streamBufferStart < _streamBufferCount;
                    if (!buffered || (_streamBufferStart + _streamBufferCount - _readOffset < 8 && _streamBufferStart + _streamBufferCount < _end)) {
                        _streamBufferStart = -1;
                        _streamBufferCount = 0;
                        if (!TryBufferAt(_readOffset)) return false;
                    }
                    position = (int)(_readOffset - _streamBufferStart);
                    end = _streamBufferCount;
                }
                return end - position >= 8;
            }

            /// <summary>Takes back the position and reservoir a table-driven loop reached in the window.</summary>
            internal void EndWindow(int position, ulong reservoir, int available) {
                long origin = _stream == null ? 0 : _streamBufferStart;
                _readOffset = origin + position;
                _buffer = reservoir;
                _bufferedBits = available;
                long consumedBits = ((origin + position) << 3) - available;
                _byteOffset = consumedBits >> 3;
                _bitOffset = (int)(consumedBits & 7);
            }
        }
    }
}
#endif
