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

        internal DeflateReadStream(Stream source, long expectedLength, bool deflate64, CancellationToken token) {
            _source = source;
            _compressedLength = source.Length - source.Position;
            _reader = new DeflateBitReader(source, _compressedLength);
            _expectedLength = expectedLength;
            _deflate64 = deflate64;
            _token = token;
            int historySize = InflateHistorySize(expectedLength, deflate64);
            _history = new byte[historySize];
            _windowMask = historySize - 1;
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
                FillHistory(start, start + Math.Min(count - written, _history.Length - start));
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
                    _workspace ??= new DeflateWorkspace();
                    _workspace.Reset();
                    // Preserve the established archive profile for reserved dynamic distance slots.
                    if (!TryReadDynamicTables(_reader, out _literals, out _distances, out int distanceSymbols, _token, _workspace)
                        || distanceSymbols > (_deflate64 ? 32 : DistanceBases.Length)) throw InvalidFraming();
                    break;
                default:
                    throw InvalidFraming();
            }
            _compressedBlock = true;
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
            int first = Math.Min(copied, _history.Length - source);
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
                _source.Dispose();
            }
            base.Dispose(disposing);
        }
    }
}
