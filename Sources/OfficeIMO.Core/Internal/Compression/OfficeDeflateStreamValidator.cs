namespace OfficeIMO.Core.Internal {
    /// <summary>Validates RFC 1951 block structure and requires one exact Deflate payload.</summary>
    internal static partial class OfficeDeflateStreamValidator {
        private static readonly int[] LengthBases = {
            3, 4, 5, 6, 7, 8, 9, 10, 11, 13, 15, 17, 19, 23, 27, 31,
            35, 43, 51, 59, 67, 83, 99, 115, 131, 163, 195, 227, 258
        };

        private static readonly int[] LengthExtraBits = {
            0, 0, 0, 0, 0, 0, 0, 0, 1, 1, 1, 1, 2, 2, 2, 2,
            3, 3, 3, 3, 4, 4, 4, 4, 5, 5, 5, 5, 0
        };

        private static readonly int[] DistanceBases = {
            1, 2, 3, 4, 5, 7, 9, 13, 17, 25, 33, 49, 65, 97, 129, 193,
            257, 385, 513, 769, 1025, 1537, 2049, 3073, 4097, 6145, 8193,
            12289, 16385, 24577
        };

        private static readonly int[] DistanceExtraBits = {
            0, 0, 0, 0, 1, 1, 2, 2, 3, 3, 4, 4, 5, 5, 6, 6,
            7, 7, 8, 8, 9, 9, 10, 10, 11, 11, 12, 12, 13, 13
        };

        private static readonly int[] CodeLengthOrder = {
            16, 17, 18, 0, 8, 7, 9, 6, 10, 5, 11, 4, 12, 3, 13, 2, 14, 1, 15
        };

        private static readonly HuffmanTable FixedLiteralLength = CreateFixedLiteralLengthTable();
        private static readonly HuffmanTable FixedDistance = CreateFixedDistanceTable();

        internal static bool TryValidateExact(
            byte[] bytes,
            int offset,
            int count,
            long maximumOutputBytes,
            CancellationToken cancellationToken = default) =>
            TryValidateExact(bytes, offset, count, maximumOutputBytes, out _, cancellationToken);

        internal static bool TryValidateExact(
            byte[] bytes,
            int offset,
            int count,
            long maximumOutputBytes,
            out bool outputLimitExceeded,
            CancellationToken cancellationToken = default) {
            outputLimitExceeded = false;
            if (bytes == null || offset < 0 || count < 0 || maximumOutputBytes < 0 ||
                offset > bytes.Length - count) return false;
            var reader = new DeflateBitReader(bytes, offset, count);
            return TryValidateExact(reader, count, maximumOutputBytes, out outputLimitExceeded, cancellationToken);
        }

        private static bool TryValidateExact(DeflateBitReader reader, long count, long maximumOutputBytes,
            out bool outputLimitExceeded, CancellationToken cancellationToken) =>
            TryValidateStream(reader, maximumOutputBytes, out outputLimitExceeded, out _, cancellationToken)
            && reader.ConsumedBytes == count;

        private static bool TryValidateStream(DeflateBitReader reader, long maximumOutputBytes,
            out bool outputLimitExceeded, out long outputCount, CancellationToken cancellationToken) {
            outputLimitExceeded = false;
            outputCount = 0;
            bool final;
            do {
                cancellationToken.ThrowIfCancellationRequested();
                if (!reader.TryReadBits(1, out int finalValue) ||
                    !reader.TryReadBits(2, out int blockType)) {
                    return false;
                }
                final = finalValue != 0;
                switch (blockType) {
                    case 0:
                        if (!TryValidateStoredBlock(reader, ref outputCount, maximumOutputBytes,
                                ref outputLimitExceeded)) return false;
                        break;
                    case 1:
                        if (!TryValidateCompressedBlock(reader, FixedLiteralLength, FixedDistance, ref outputCount,
                                maximumOutputBytes, ref outputLimitExceeded, cancellationToken)) {
                            return false;
                        }
                        break;
                    case 2:
                        if (!TryReadDynamicTables(reader, out HuffmanTable dynamicLiteralLength,
                                out HuffmanTable dynamicDistance, out _, cancellationToken) ||
                            !TryValidateCompressedBlock(reader, dynamicLiteralLength, dynamicDistance,
                                ref outputCount, maximumOutputBytes, ref outputLimitExceeded,
                                cancellationToken)) {
                            return false;
                        }
                        break;
                    default:
                        return false;
                }
                if (!reader.IsWithinWork(outputCount)) return false;
            } while (!final);

            cancellationToken.ThrowIfCancellationRequested();
            return true;
        }

        private static bool TryValidateStoredBlock(
            DeflateBitReader reader,
            ref long outputCount,
            long maximumOutputBytes,
            ref bool outputLimitExceeded) {
            // Content that the source doesn't have is damage, also when the work limit wouldn't allow it.
            if (!TryReadStoredLength(reader, out int length) || length > reader.SourceBytes - reader.ConsumedBytes
                || !reader.IsWithinWork(outputCount + 2L * length) || !reader.TrySkipBytes(length)) {
                return false;
            }
            if (outputCount > maximumOutputBytes - length) {
                outputLimitExceeded = true;
                return false;
            }
            outputCount += length;
            return true;
        }

        private static bool TryReadStoredLength(DeflateBitReader reader, out int length) {
            reader.AlignToByte();
            return reader.TryReadBits(16, out length) && reader.TryReadBits(16, out int complement) &&
                (ushort)length == unchecked((ushort)~complement);
        }

        private static HuffmanTable CreateFixedLiteralLengthTable() {
            var literalLengths = new int[288];
            for (int symbol = 0; symbol <= 143; symbol++) literalLengths[symbol] = 8;
            for (int symbol = 144; symbol <= 255; symbol++) literalLengths[symbol] = 9;
            for (int symbol = 256; symbol <= 279; symbol++) literalLengths[symbol] = 7;
            for (int symbol = 280; symbol <= 287; symbol++) literalLengths[symbol] = 8;
            if (!HuffmanTable.TryCreate(literalLengths, out HuffmanTable table)) {
                throw new InvalidOperationException("Invalid fixed Deflate literal table.");
            }
            return table;
        }

        private static HuffmanTable CreateFixedDistanceTable() {
            var distanceLengths = new int[32];
            for (int symbol = 0; symbol < distanceLengths.Length; symbol++) distanceLengths[symbol] = 5;
            if (!HuffmanTable.TryCreate(distanceLengths, out HuffmanTable table)) {
                throw new InvalidOperationException("Invalid fixed Deflate distance table.");
            }
            return table;
        }

        private static bool TryReadDynamicTables(
            DeflateBitReader reader,
            out HuffmanTable literalLength,
            out HuffmanTable distance,
            out int distanceSymbolCount,
            CancellationToken cancellationToken,
            DeflateWorkspace? workspace = null,
            bool buildValueLookups = true) {
            literalLength = default;
            distance = default;
            distanceSymbolCount = 0;
            if (!reader.TryReadBits(5, out int literalCountValue) ||
                !reader.TryReadBits(5, out int distanceCountValue) ||
                !reader.TryReadBits(4, out int codeLengthCountValue)) {
                return false;
            }

            int literalCount = literalCountValue + 257;
            int distanceCount = distanceCountValue + 1;
            distanceSymbolCount = distanceCount;
            int codeLengthCount = codeLengthCountValue + 4;
            if (literalCount > 286 || distanceCount > 32) return false;
            var codeLengthLengths = RentHeaderArray(19, workspace);
            for (int index = 0; index < codeLengthCount; index++) {
                if (!reader.TryReadBits(3, out int length)) return false;
                codeLengthLengths[CodeLengthOrder[index]] = length;
            }
            if (!HuffmanTable.TryCreate(codeLengthLengths, out HuffmanTable codeLengthTable, logicalCount: 19, workspace: workspace, requireComplete: true)) return false;

            int totalLengths = literalCount + distanceCount;
            var lengths = RentHeaderArray(totalLengths, workspace);
            int output = 0;
            while (output < totalLengths) {
                if ((output & 255) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (!codeLengthTable.TryDecode(reader, out int symbol)) return false;
                if (symbol <= 15) {
                    lengths[output++] = symbol;
                    continue;
                }

                int repeat;
                int value;
                if (symbol == 16) {
                    if (output == 0 || !reader.TryReadBits(2, out int extra)) return false;
                    repeat = extra + 3;
                    value = lengths[output - 1];
                } else if (symbol == 17) {
                    if (!reader.TryReadBits(3, out int extra)) return false;
                    repeat = extra + 3;
                    value = 0;
                } else if (symbol == 18) {
                    if (!reader.TryReadBits(7, out int extra)) return false;
                    repeat = extra + 11;
                    value = 0;
                } else {
                    return false;
                }
                if (repeat > totalLengths - output) return false;
                for (int index = 0; index < repeat; index++) lengths[output++] = value;
            }

            var literalLengths = RentHeaderArray(literalCount, workspace);
            var distanceLengths = RentHeaderArray(distanceCount, workspace);
            Array.Copy(lengths, 0, literalLengths, 0, literalCount);
            Array.Copy(lengths, literalCount, distanceLengths, 0, distanceCount);
            return literalLengths[256] != 0 &&
                   HuffmanTable.TryCreate(literalLengths, out literalLength, logicalCount: literalCount, workspace: workspace, buildLookup: buildValueLookups) &&
                   HuffmanTable.TryCreate(distanceLengths, out distance, allowEmpty: true, logicalCount: distanceCount, workspace: workspace, buildLookup: buildValueLookups);
        }

        private static bool TryValidateCompressedBlock(
            DeflateBitReader reader,
            HuffmanTable literalLength,
            HuffmanTable distance,
            ref long outputCount,
            long maximumOutputBytes,
            ref bool outputLimitExceeded,
            CancellationToken cancellationToken) {
            int decodedSymbols = 0;
#if NET8_0_OR_GREATER
            using var fast = new FastBlockTables();
            fast.Build(literalLength, distance);
#endif
            while (true) {
                if (reader.MaximumWork != long.MaxValue && !reader.IsWithinWork(outputCount)) return false;
#if NET8_0_OR_GREATER
                // A decoded byte takes less than two compressed ones, so a quarter of the remaining work can't exceed it.
                long unverified = reader.MaximumWork == long.MaxValue ? maximumOutputBytes
                    : Math.Min(maximumOutputBytes, outputCount + (reader.MaximumWork - reader.ConsumedBytes - outputCount) / 4);
                if (fast.Ready && TryCountBlockFast(reader, fast, ref outputCount, unverified, ref decodedSymbols, cancellationToken)) return true;
#endif
                if (!literalLength.TryDecode(reader, out int symbol)) return false;
                if ((decodedSymbols++ & 4095) == 0) cancellationToken.ThrowIfCancellationRequested();
                if (symbol < 256) {
                    if (outputCount >= maximumOutputBytes) {
                        outputLimitExceeded = true;
                        return false;
                    }
                    outputCount++;
                    continue;
                }
                if (symbol == 256) return true;
                if (!TryReadMatch(reader, distance, symbol, out int matchLength, out int matchDistance)
                    || matchDistance > outputCount) return false;
                if (outputCount > maximumOutputBytes - matchLength) {
                    outputLimitExceeded = true;
                    return false;
                }
                outputCount += matchLength;
            }
        }

        private static bool TryReadMatch(DeflateBitReader reader, HuffmanTable distances, int symbol,
            out int length, out int distance, bool deflate64 = false) {
            length = distance = 0;
            int lengthIndex = symbol - 257;
            if ((uint)lengthIndex >= (uint)LengthBases.Length) return false;
            bool extendedLength = deflate64 && symbol == 285;
            if (!reader.TryReadBits(extendedLength ? 16 : LengthExtraBits[lengthIndex], out int lengthExtra) ||
                !distances.TryDecode(reader, out int distanceSymbol)) return false;
            length = (extendedLength ? 3 : LengthBases[lengthIndex]) + lengthExtra;
            if ((uint)distanceSymbol < (uint)DistanceBases.Length) {
                if (!reader.TryReadBits(DistanceExtraBits[distanceSymbol], out int distanceExtra)) return false;
                distance = DistanceBases[distanceSymbol] + distanceExtra;
                return true;
            }
            if (!deflate64 || distanceSymbol is not (30 or 31) || !reader.TryReadBits(14, out int extendedDistance))
                return false;
            distance = (distanceSymbol == 30 ? 32769 : 49153) + extendedDistance;
            return true;
        }

        private readonly partial struct HuffmanTable {
            private readonly int[]? _counts;
            private readonly int[]? _firstCodes;
            private readonly int[]? _firstSymbols;
            private readonly int[]? _symbols;
            private readonly int _maximumLength;
            private readonly int[]? _lookup;
            private readonly int _lookupBits;

            private HuffmanTable(
                int[] counts,
                int[] firstCodes,
                int[] firstSymbols,
                int[] symbols,
                int maximumLength,
                int[]? lookup,
                int lookupBits) {
                _counts = counts;
                _firstCodes = firstCodes;
                _firstSymbols = firstSymbols;
                _symbols = symbols;
                _maximumLength = maximumLength;
                _lookup = lookup;
                _lookupBits = lookupBits;
            }

            /// <summary>Builds canonical codes while allowing the one-bit literal/distance and empty-distance alphabets.</summary>
            internal static bool TryCreate(int[] lengths, out HuffmanTable table, bool allowEmpty = false,
                int logicalCount = -1, DeflateWorkspace? workspace = null, bool buildLookup = true, bool requireComplete = false) {
                table = default;
                int lengthCount = logicalCount < 0 ? lengths.Length : logicalCount;
                var counts = RentHeaderArray(16, workspace);
                int symbolCount = 0;
                int maximumLength = 0;
                for (int symbol = 0; symbol < lengthCount; symbol++) {
                    int length = lengths[symbol];
                    if (length < 0 || length > 15) return false;
                    if (length == 0) continue;
                    counts[length]++;
                    symbolCount++;
                    maximumLength = Math.Max(maximumLength, length);
                }
                if (symbolCount == 0) return allowEmpty;

                int remaining = 1;
                for (int length = 1; length <= 15; length++) {
                    remaining = (remaining << 1) - counts[length];
                    if (remaining < 0) return false;
                }
                if (remaining != 0 && (requireComplete || maximumLength != 1)) return false;

                var firstCodes = RentHeaderArray(16, workspace);
                var firstSymbols = RentHeaderArray(16, workspace);
                int code = 0;
                int firstSymbol = 0;
                for (int length = 1; length <= 15; length++) {
                    code = (code + counts[length - 1]) << 1;
                    firstCodes[length] = code;
                    firstSymbols[length] = firstSymbol;
                    firstSymbol += counts[length];
                }

                var symbols = RentHeaderArray(symbolCount, workspace);
                var nextSymbol = RentHeaderArray(16, workspace);
                Array.Copy(firstSymbols, nextSymbol, 16);
                for (int symbol = 0; symbol < lengthCount; symbol++) {
                    int length = lengths[symbol];
                    if (length == 0) continue;
                    symbols[nextSymbol[length]++] = symbol;
                }
                int lookupBits = buildLookup ? Math.Min(9, maximumLength) : 0;
                int lookupLength = buildLookup ? 1 << lookupBits : 0;
                int[]? lookup = buildLookup ? RentHeaderArray(lookupLength, workspace) : null;
                for (int length = 1; length <= lookupBits; length++) {
                    for (int codeOffset = 0; codeOffset < counts[length]; codeOffset++) {
                        int canonicalCode = firstCodes[length] + codeOffset;
                        int reversedCode = 0;
                        for (int bit = 0; bit < length; bit++) {
                            reversedCode = (reversedCode << 1) | ((canonicalCode >> bit) & 1);
                        }
                        int entry = (symbols[firstSymbols[length] + codeOffset] << 4) | length;
                        for (int index = reversedCode; index < lookupLength; index += 1 << length) {
                            lookup![index] = entry;
                        }
                    }
                }
                table = new HuffmanTable(counts, firstCodes, firstSymbols, symbols, maximumLength, lookup, lookupBits);
                return true;
            }

            internal bool TryDecode(DeflateBitReader reader, out int symbol) {
                symbol = -1;
                // Peeking may read ahead, but only the matched code's bits are
                // consumed. Exact payload accounting must ignore lookahead.
                if (_lookup != null && reader.TryPeekBits(_lookupBits, out int prefix)) {
                    int entry = _lookup[prefix];
                    if (entry != 0) {
                        reader.DropBits(entry & 15);
                        symbol = entry >> 4;
                        return true;
                    }
                }
                if (_symbols == null || _counts == null || _firstCodes == null || _firstSymbols == null) return false;
                int code = 0;
                for (int length = 1; length <= _maximumLength; length++) {
                    if (!reader.TryReadBits(1, out int bit)) return false;
                    code = (code << 1) | bit;
                    int codeOffset = code - _firstCodes[length];
                    if (codeOffset >= 0 && codeOffset < _counts[length]) {
                        symbol = _symbols[_firstSymbols[length] + codeOffset];
                        return true;
                    }
                }
                return false;
            }
        }

        private sealed partial class DeflateBitReader : IDisposable {
            private byte[] _bytes;
            private readonly long _start;
            private readonly long _end;
            private long _byteOffset;
            private int _bitOffset;
            private long _readOffset;
            private readonly Stream? _stream;
            private readonly long _streamStart;
            private long _streamBufferStart = -1;
            private int _streamBufferCount;
#if NET8_0_OR_GREATER
            private ulong _buffer;
#else
            private uint _buffer;
#endif
            private int _bufferedBits;

            internal DeflateBitReader(byte[] bytes, int offset, int count) {
                _bytes = bytes;
                _start = offset;
                _end = offset + count;
                _byteOffset = offset;
                _readOffset = offset;
            }

            internal DeflateBitReader(Stream source, long count) {
                _stream = source;
                _streamStart = source.Position;
                _bytes = RentBytes((int)Math.Max(1, Math.Min(81920, count)));
                _end = count;
            }

            /// <summary>Gives a stream reader's input buffer back, once. The reader can't be used afterwards.</summary>
            public void Dispose() {
                if (_stream == null || _bytes.Length == 0) return;
                byte[] rented = _bytes;
                _bytes = Array.Empty<byte>();
                _streamBufferCount = 0;
                ReturnBytes(rented);
            }

            /// <summary>The most compressed and decoded bytes together.</summary>
            internal long MaximumWork { get; set; } = long.MaxValue;

            /// <summary>The compressed bytes that the source has, also those behind the work limit.</summary>
            internal long SourceBytes { get; set; } = long.MaxValue;

            internal bool WorkExceeded { get; private set; }

            /// <summary>Whether bits after the end were needed. Looking ahead for a code doesn't count.</summary>
            internal bool NeededMore { get; private set; }

            internal bool IsWithinWork(long outputBytes) {
                if (outputBytes <= MaximumWork - ConsumedBytes) return true;
                WorkExceeded = true;
                return false;
            }

            internal long ConsumedBytes => _byteOffset - _start + (_bitOffset == 0 ? 0 : 1);

            internal bool TryReadBits(int count, out int value) {
                if (!TryPeekBits(count, out value)) {
                    NeededMore = _readOffset >= _end;
                    return false;
                }
                DropBits(count);
                return true;
            }

            internal bool TryPeekBits(int count, out int value) {
                value = 0;
                if (count < 0 || count > 16) return false;
                while (_bufferedBits < count) {
#if NET8_0_OR_GREATER
                    // At most 15 buffered bits plus a 32-bit refill fit the
                    // ulong reservoir. Lookahead does not advance consumption.
                    if (_stream == null && _end - _readOffset >= 4) {
                        _buffer |= (ulong)System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(
                            _bytes.AsSpan((int)_readOffset, 4)) << _bufferedBits;
                        _readOffset += 4;
                        _bufferedBits += 32;
                        continue;
                    }
                    if (_stream == null && _end - _readOffset >= 2) {
                        _buffer |= (ulong)System.Buffers.Binary.BinaryPrimitives.ReadUInt16LittleEndian(
                            _bytes.AsSpan((int)_readOffset, 2)) << _bufferedBits;
                        _readOffset += 2;
                        _bufferedBits += 16;
                        continue;
                    }
#endif
                    if (!TryReadNextByte(out byte next)) return false;
                    _buffer |= (uint)next << _bufferedBits;
                    _bufferedBits += 8;
                }
                value = (int)(_buffer & ((1U << count) - 1));
                return true;
            }

            private bool TryReadNextByte(out byte value) {
                value = 0;
                if (_readOffset >= _end) return false;
                if (_stream == null) { value = _bytes[(int)_readOffset++]; return true; }
                if (!TryBufferAt(_readOffset)) return false;
                value = _bytes[(int)(_readOffset++ - _streamBufferStart)];
                return true;
            }

            private bool TryBufferAt(long offset) {
                if (offset >= _streamBufferStart && offset - _streamBufferStart < _streamBufferCount) return true;
                _stream!.Position = _streamStart + offset;
                _streamBufferStart = offset;
                _streamBufferCount = _stream.Read(_bytes, 0, (int)Math.Min(_bytes.Length, _end - offset));
                return _streamBufferCount > 0;
            }

            internal void DropBits(int count) {
                _buffer >>= count;
                _bufferedBits -= count;
                _bitOffset += count;
                _byteOffset += _bitOffset >> 3;
                _bitOffset &= 7;
            }

            internal void AlignToByte() {
                if (_bitOffset == 0) return;
                DropBits(8 - _bitOffset);
            }

            internal bool TryCopyBytes(byte[] destination, int offset, int count) {
                if (_bitOffset != 0 || count < 0 || count > _end - _byteOffset) return false;
                if (_stream == null) Buffer.BlockCopy(_bytes, checked((int)_byteOffset), destination, offset, count);
                else {
                    for (int copied = 0; copied < count;) {
                        long input = _byteOffset + copied;
                        if (!TryBufferAt(input)) return false;
                        int start = (int)(input - _streamBufferStart);
                        int length = Math.Min(count - copied, _streamBufferCount - start);
                        Buffer.BlockCopy(_bytes, start, destination, offset + copied, length);
                        copied += length;
                    }
                }
                return TrySkipBytes(count);
            }

            internal bool TrySkipBytes(int count) {
                if (_bitOffset != 0 || count < 0 || count > _end - _byteOffset) return false;
                _byteOffset += count;
                // A compressed block can have prefetched the next stored
                // header. Restart at the logical position after the skip.
                _readOffset = _byteOffset;
                _buffer = 0;
                _bufferedBits = 0;
                return true;
            }
        }
    }
}
