namespace OfficeIMO.Core.Internal;

internal static partial class OfficeDeflateStreamValidator {
    /// <summary>Opens one bounded RFC 1951 payload at the current position of a seekable source. The returned stream
    /// owns the source and checks the exact packed and decoded sizes when read to EOF.</summary>
    internal static Stream OpenInflateStream(Stream source, long expectedLength, CancellationToken cancellationToken) =>
        OpenInflateStream(source, expectedLength, deflate64: false, cancellationToken);

    /// <summary>Opens one exact raw Deflate64 stream, with its extended length code and 64 KiB history.</summary>
    internal static Stream OpenInflate64Stream(Stream source, long expectedLength, CancellationToken cancellationToken) =>
        OpenInflateStream(source, expectedLength, deflate64: true, cancellationToken);

    internal static int InflateHistorySize(long expectedLength, bool deflate64) {
        int maximum = deflate64 ? 65536 : 32768;
        int size = 1;
        while (size < maximum && size < expectedLength) size <<= 1;
        return size;
    }

    private static Stream OpenInflateStream(Stream source, long expectedLength, bool deflate64, CancellationToken cancellationToken) {
        try {
            return new DeflateReadStream(source, expectedLength, deflate64, cancellationToken);
        } catch {
            source.Dispose();
            throw;
        }
    }

    private sealed class DeflateReadStream : Stream {
        private readonly Stream _source;
        private readonly DeflateBitReader _reader;
        private readonly CancellationToken _token;
        private readonly long _compressedLength;
        private readonly long _expectedLength;
        private readonly bool _deflate64;
        private readonly byte[] _history;
        private readonly int _windowMask;
        private DeflateWorkspace? _workspace;
        private HuffmanTable _literals;
        private HuffmanTable _distances;
        private long _produced;
        private int _storedRemaining;
        private int _matchRemaining;
        private int _distance;
        private bool _finalBlock;
        private bool _compressedBlock;
        private bool _finished;
        private bool _disposed;
        private FastBlockTables? _fast;
        private int _fastSymbols;

        internal DeflateReadStream(Stream source, long expectedLength, bool deflate64, CancellationToken token) {
            _source = source;
            _compressedLength = source.Length - source.Position;
            _reader = new DeflateBitReader(source, _compressedLength);
            _expectedLength = expectedLength;
            _deflate64 = deflate64;
            _token = token;
            int historySize = InflateHistorySize(expectedLength, deflate64);
            // Once the output can outgrow the window, plain Deflate keeps twice the window. Everything just ahead of the
            // write position is then older than any distance can reach, so a match may be copied in whole vectors past
            // its end. A smaller entry fits its history whole and never wraps, so nothing ahead was written yet.
            int windowSize = deflate64 || expectedLength <= historySize ? historySize : historySize * 2;
            _windowMask = windowSize - 1;
            _history = RentBytes(windowSize);
        }

        public override bool CanRead => !_disposed;
        public override bool CanSeek => false;
        public override bool CanWrite => false;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count) {
            if (_disposed) throw new ObjectDisposedException(nameof(DeflateReadStream));
            ArgumentNullException.ThrowIfNull(buffer);
            if (offset < 0 || count < 0 || offset > buffer.Length - count)
                throw new ArgumentOutOfRangeException(nameof(offset));
            _token.ThrowIfCancellationRequested();
            int written = 0;
            while (written < count && !_finished) {
                long before = _produced;
                int start = (int)before & _windowMask;
                FillHistory(start, start + Math.Min(count - written, _windowMask + 1 - start));
                int available = (int)(_produced - before);
                Buffer.BlockCopy(_history, start, buffer, offset + written, available);
                written += available;
            }
            return written;
        }

        private void FillHistory(int start, int end) {
            int head = start;
            int steps = 0;
            while (head < end && !_finished) {
                if ((steps++ & 4095) == 0) _token.ThrowIfCancellationRequested();
                if (_storedRemaining != 0) {
                    int length = Math.Min(_storedRemaining, end - head);
                    if (!_reader.TryCopyBytes(_history, head, length)) throw InvalidFraming();
                    _storedRemaining -= length;
                    _produced += length;
                    head += length;
                    if (_storedRemaining == 0) EndBlock();
                } else if (_matchRemaining != 0) {
                    int length = Math.Min(_matchRemaining, end - head);
                    CopyMatch(head, length);
                    _matchRemaining -= length;
                    _produced += length;
                    head += length;
                } else if (_compressedBlock) {
                    if (_fast is { Ready: true }) {
                        int before = head;
                        head = InflateFast(head, end);
                        if (head != before || !_compressedBlock || _matchRemaining != 0) continue;
                    }
                    if (!_literals.TryDecode(_reader, out int symbol)) throw InvalidFraming();
                    if (symbol < 256) {
                        CheckOutput(1);
                        _history[head++] = (byte)symbol;
                        _produced++;
                    } else if (symbol == 256) EndBlock();
                    else {
                        if (!TryReadMatch(_reader, _distances, symbol, out _matchRemaining, out _distance, _deflate64)
                            || _distance > _produced) throw InvalidFraming();
                        CheckOutput(_matchRemaining);
                    }
                } else ReadBlockHeader();
            }
        }

        private void ReadBlockHeader() {
            if (!_reader.TryReadBits(1, out int final) || !_reader.TryReadBits(2, out int kind)) throw InvalidFraming();
            _finalBlock = final != 0;
            switch (kind) {
                case 0:
                    if (!TryReadStoredLength(_reader, out _storedRemaining)) throw InvalidFraming();
                    CheckOutput(_storedRemaining);
                    if (_storedRemaining == 0) EndBlock();
                    return;
                case 1:
                    _literals = FixedLiteralLength;
                    _distances = FixedDistance;
                    break;
                case 2:
                    _workspace ??= DeflateWorkspace.Rent();
                    _workspace.Reset();
                    // Preserve the established archive profile for reserved dynamic distance slots.
                    if (!TryReadDynamicTables(_reader, out _literals, out _distances, out int distanceSymbols, _token, _workspace)
                        || distanceSymbols > (_deflate64 ? 32 : DistanceBases.Length)) throw InvalidFraming();
                    break;
                default:
                    throw InvalidFraming();
            }
            _compressedBlock = true;
            // Deflate64's extended length and distance codes stay with the bit-at-a-time decoder.
            if (!_deflate64) {
                _fast ??= new FastBlockTables();
                _fast.Build(_literals, _distances);
            }
        }

        /// <summary>
        /// Decodes symbols with the block's lookup tables into history from <paramref name="head"/> up to
        /// <paramref name="end"/>. Stops before any symbol it can't settle, leaving it to the bit-at-a-time decoder; a
        /// match longer than the space left is handed over as the pending match.
        /// </summary>
        private int InflateFast(int head, int end) {
            if (!_reader.TryBeginWindow(out byte[] window, out int position, out int windowEnd, out ulong reservoir, out int available)) return head;
            FastBlockTables tables = _fast!;
            int[] literalTable = tables.Literals, distanceTable = tables.Distances;
            int literalBits = tables.LiteralBits, distanceBits = tables.DistanceBits;
            int literalMask = (1 << literalBits) - 1, distanceMask = (1 << distanceBits) - 1;
            byte[] history = _history;
#if NET8_0_OR_GREATER
            ref byte input = ref System.Runtime.InteropServices.MemoryMarshal.GetArrayDataReference(window);
            ref byte output = ref System.Runtime.InteropServices.MemoryMarshal.GetArrayDataReference(history);
#else
            byte[] input = window, output = history;
#endif
            int symbols = _fastSymbols;
            long produced = _produced;
            long expected = _expectedLength;
            bool ended = false;
            // The last match of a run is up to 258 bytes long, and its copy can write 31 more. The loop after this one is left
            // with the last symbols and with whatever this one doesn't settle.
            int limit = (int)Math.Min(Math.Min(end - 257, history.Length - 288), head + Math.Min(expected - produced, int.MaxValue / 2) - 257);
            while (head < limit && position <= windowEnd - 8) {
                _token.ThrowIfCancellationRequested();
                int before = head;
                InflateRun run = DeflateBitReader.InflateSymbols(window, windowEnd - 8, ref position, ref reservoir, ref available, literalTable, literalBits,
                    distanceTable, distanceBits, history, ref head, Math.Min(limit, head + 16384), _windowMask + 1, produced - head);
                produced += head - before;
                if (run == InflateRun.Paused) continue;
                ended = run == InflateRun.BlockEnd;
                break;
            }
            while (!ended && position <= windowEnd - 8 && head < end) {
                if ((symbols++ & 4095) == 0) _token.ThrowIfCancellationRequested();
                int startPosition = position, startAvailable = available;
                ulong startReservoir = reservoir;
                // A complete match takes at most 15 + 5 + 15 + 13 bits.
                if (available < 48) DeflateBitReader.Refill64(ref input, ref position, ref reservoir, ref available);
                int entry = DeflateBitReader.LookupEntry(literalTable, reservoir, literalBits, literalMask);
                if (entry == 0 || (entry & InflateInvalid) != 0 || ((entry & InflateLiteral) != 0 && produced >= expected)) {
                    position = startPosition; reservoir = startReservoir; available = startAvailable;
                    break;
                }
                int length = DeflateBitReader.InflateValue(entry, reservoir);
                reservoir >>= entry;
                available -= entry & 255;
                if ((entry & InflateLiteral) != 0) {
                    // The loop condition keeps head below end, which lies within history.
                    DeflateBitReader.StoreInflated(ref output, head++, (byte)length);
                    produced++;
                    continue;
                }
                if ((entry & InflateEnd) != 0) {
                    ended = true;
                    break;
                }
                entry = DeflateBitReader.LookupEntry(distanceTable, reservoir, distanceBits, distanceMask);
                if (entry == 0 || (entry & InflateInvalid) != 0) {
                    position = startPosition; reservoir = startReservoir; available = startAvailable;
                    break;
                }
                int distance = DeflateBitReader.InflateValue(entry, reservoir);
                reservoir >>= entry;
                available -= entry & 255;
                if (distance > produced || length > expected - produced) {
                    position = startPosition; reservoir = startReservoir; available = startAvailable;
                    break;
                }
                _distance = distance;
                if (length > end - head) {
                    _matchRemaining = length;
                    break;
                }
                if (head >= distance && head + length + 31 <= history.Length) {
                    DeflateBitReader.CopyInflateMatch(ref output, head, length, distance);
                } else CopyMatch(head, length);
                head += length;
                produced += length;
            }
            _reader.EndWindow(position, reservoir, available);
            _produced = produced;
            _fastSymbols = symbols;
            if (ended) EndBlock();
            return head;
        }

        private void CopyMatch(int head, int length) {
            int source = (head - _distance) & _windowMask;
            if (_distance == 1) {
                byte value = _history[source];
#if NET8_0_OR_GREATER
                _history.AsSpan(head, length).Fill(value);
#else
                for (int index = head, end = head + length; index < end; index++) _history[index] = value;
#endif
                return;
            }
            // The first period comes from produced history. A wrapped prefix lies entirely before the destination.
            int copied = Math.Min(length, _distance);
            int first = Math.Min(copied, _windowMask + 1 - source);
            Buffer.BlockCopy(_history, source, _history, head, first);
            if (first < copied) Buffer.BlockCopy(_history, 0, _history, head + first, copied - first);
            // An overlapping match repeats that period using the contiguous bytes just produced.
            while (copied < length) {
                int chunk = Math.Min(copied, length - copied);
                Buffer.BlockCopy(_history, head, _history, head + copied, chunk);
                copied += chunk;
            }
        }

        private void EndBlock() {
            _compressedBlock = false;
            if (!_finalBlock) return;
            if (_produced != _expectedLength || _reader.ConsumedBytes != _compressedLength) throw InvalidFraming();
            _finished = true;
        }

        private void CheckOutput(int count) {
            if (count > _expectedLength - _produced) throw InvalidFraming();
        }

        private static InvalidDataException InvalidFraming() =>
            new("The Deflate payload is malformed or its packed or decoded size does not match.");

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

        protected override void Dispose(bool disposing) {
            if (disposing && !_disposed) {
                _disposed = true;
                _workspace?.Dispose();
                _fast?.Dispose();
                _reader.Dispose();
                ReturnBytes(_history);
                _source.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
