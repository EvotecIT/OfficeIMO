using static OfficeIMO.Compression.ManagedBrotliData;

namespace OfficeIMO.Compression;

/// <summary>Forward-only RFC 7932 decoder with a bounded history and no meta-block output buffer.</summary>
internal sealed partial class ManagedBrotliReadStream : Stream {
    internal const string OutputLimitName = "MaxOutputBytes";
    // A command can be empty, so commands count as work of their own.
    private const int CommandsPerCharge = 256;
    private readonly Stream _source;
    private readonly bool _leaveOpen;
    private readonly long _maxOutput, _maxWindow;
    private readonly Action<long>? _chargeWork;
    private readonly Action<int>? _chargeMetadata, _chargeOutput;
    private readonly CancellationToken _cancellationToken;
    private readonly ManagedBrotliBitReader _input;
    private readonly int[] _recent = { 4, 11, 15, 16 };
    private readonly byte[] _word = new byte[37];

    private byte[]? _history;
    private int _window, _mask, _remaining;
    private long _total;
    private byte _last, _previous;
    private bool _lastBlock, _finished, _disposed, _failed;
    private ManagedBrotliMetaBlock? _block;
    private readonly ManagedBrotliTables _tables = new();
    private int _literals, _copyLength, _command, _pending, _copyDistance, _wordOffset, _uncharged, _readActive;

    internal ManagedBrotliReadStream(Stream source, long maxOutput, long maxWindow = MaximumWindow, bool leaveOpen = false,
        Action<long>? chargeWork = null, Action<int>? chargeMetadata = null, Action<int>? chargeOutput = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentOutOfRangeException.ThrowIfNegative(maxOutput);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxWindow);
        if (!source.CanRead) throw new ArgumentException("The Brotli source must be readable.", nameof(source));
        _source = source;
        _maxOutput = maxOutput;
        _maxWindow = maxWindow;
        _leaveOpen = leaveOpen;
        _input = new ManagedBrotliBitReader(source);
        _chargeWork = chargeWork;
        _chargeMetadata = chargeMetadata;
        _chargeOutput = chargeOutput;
        _cancellationToken = cancellationToken;
    }

    public override bool CanRead => !_disposed;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }

    public override int Read(byte[] buffer, int offset, int count) => ReadRequest(buffer, offset, count, null);

    // Keep one bounded parser stack. Async callers schedule it on a worker and
    // refill through the source's cancellable ReadAsync, including async-only sources.
    public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        using CancellationTokenSource? linked = _cancellationToken.CanBeCanceled && cancellationToken.CanBeCanceled
            && cancellationToken != _cancellationToken
            ? CancellationTokenSource.CreateLinkedTokenSource(_cancellationToken, cancellationToken)
            : null;
        CancellationToken token = linked?.Token ?? (cancellationToken.CanBeCanceled ? cancellationToken : _cancellationToken);
        return await Task.Run(() => ReadRequest(buffer, offset, count, token), token).ConfigureAwait(false);
    }

    private int ReadRequest(byte[] buffer, int offset, int count, CancellationToken? asyncToken) {
        if (_disposed) throw new ObjectDisposedException(nameof(ManagedBrotliReadStream));
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
        if (Interlocked.CompareExchange(ref _readActive, 1, 0) != 0) throw new InvalidOperationException("A Brotli read is already in progress.");
        try {
            if (_failed) throw new InvalidOperationException("The Brotli decoder cannot resume after a failed read.");
            if (count == 0 || _finished) return 0;
            _input.AsyncInputToken = asyncToken;
            CheckCancellation();
            return ReadCore(buffer, offset, count);
        } catch {
            _failed = true;
            // The commands of a failed read were work too, but a refusal to charge them must not hide why it failed.
            try { ChargeCommands(); } catch { }
            throw;
        } finally {
            _input.AsyncInputToken = null;
            Volatile.Write(ref _readActive, 0);
        }
    }

    private void CheckCancellation() {
        _cancellationToken.ThrowIfCancellationRequested();
        _input.AsyncInputToken?.ThrowIfCancellationRequested();
    }

    private void ChargeCommands() {
        int commands = _uncharged;
        _uncharged = 0;
        if (commands != 0) _chargeWork?.Invoke(commands);
    }

    private int ReadCore(byte[] output, int offset, int count) {
        if (_window == 0) ReadWindow();
        int start = offset, end = offset + count, charged = offset;
        while (offset != end && !_finished) {
            if (_remaining == 0) {
                if (_lastBlock) {
                    _input.RequireEnd();
                    _finished = true;
                    break;
                }
                ReadBlock();
                continue;
            }

            // A meta-block has exactly the size that it declares, so its part of this read is charged at once, before any of it
            // is decoded. A charge for every match would cost more than the match.
            if (offset == charged) {
                int part = Math.Min(end - offset, _remaining);
                _chargeOutput?.Invoke(part);
                charged += part;
            }

            if (_block == null) {
                int read = _input.NextAligned(Math.Min(_remaining, end - offset));
                _input.ReadAligned(output, offset, read);
                Advance(output, offset, read);
                offset += read;
            } else if (_pending != 0) {
                int take = Math.Min(end - offset, _pending);
                if (_copyDistance == 0) {
                    Buffer.BlockCopy(_word, _wordOffset, output, offset, take);
                    _wordOffset += take;
                } else {
                    CopyHistory(output, start, offset, take, _copyDistance, _total);
                }
                Advance(output, offset, take);
                offset += take;
                _pending -= take;
            } else {
                if (_literals == 0 && _copyLength == 0) {
                    int read = ReadCommands(output, start, offset, end);
                    if (read != offset || _literals != 0 || _copyLength != 0 || _pending != 0) {
                        offset = read;
                        continue;
                    }
                    CheckCancellation();
                    if (++_uncharged == CommandsPerCharge) ChargeCommands();
                    _command = _block.ReadCommand(_input, out _literals, out _copyLength);
                    if (_literals > _remaining) throw _input.Invalid("insert length within the meta-block");
                }

                int literals = Math.Min(end - offset, _literals);
                if (literals != 0) {
                    _block.ReadLiterals(_input, output, offset, literals, _last, _previous);
                    Advance(output, offset, literals);
                    offset += literals;
                }
                _literals -= literals;
                if (_literals == 0 && _remaining != 0) ReadCopy(_block);
            }
        }
        ChargeCommands();
        if (offset != start) Remember(output, start, offset - start);
        return offset - start;
    }

    private void ReadWindow() {
        int bits = 16;
        if (_input.Read(1) != 0) {
            int shortCode = _input.Read(3);
            if (shortCode != 0) {
                bits = 17 + shortCode;
            } else {
                int longCode = _input.Read(3);
                if (longCode == 1) throw new NotSupportedException("Large-window Brotli is unsupported. RFC 7932 permits window bits 10 through 24.");
                bits = longCode == 0 ? 17 : 8 + longCode;
            }
        }
        _window = (1 << bits) - 16;
        if (_window > _maxWindow) throw OfficeInspectionLimit.Exceeded("Brotli", "MaxWindowBytes", _maxWindow);
    }

    private void AllocateHistory() {
        int capacity = 1;
        // A stream with a smaller output ceiling can never look back that far.
        long historyNeeded = Math.Min(_maxOutput, _window + 16L);
        while (capacity < historyNeeded) capacity <<= 1;
        _history = new byte[capacity];
        _mask = capacity - 1;
    }

    private void ReadBlock() {
        CheckCancellation();
        _chargeWork?.Invoke(1);
        _lastBlock = _input.Read(1) != 0;
        if (_lastBlock && _input.Read(1) != 0) return;

        int nibbles = _input.Read(2) + 4;
        if (nibbles == 7) {
            ReadMetadata();
            return;
        }

        int length = _input.Read(nibbles * 4);
        if (nibbles > 4 && length >> ((nibbles - 1) * 4) == 0)
            throw new ManagedBrotliFormatException(_input.LastByteOffset, "a minimal meta-block length");
        _remaining = length + 1;
        if (_remaining > _maxOutput - _total) throw OfficeInspectionLimit.Exceeded("Brotli", OutputLimitName, _maxOutput);
        if (_history == null) AllocateHistory();
        _literals = _copyLength = 0;
        bool raw = !_lastBlock && _input.Read(1) != 0;
        _block = raw ? null : new ManagedBrotliMetaBlock(_input, _tables, _chargeWork);
        if (raw) _input.Align();
    }

    private void ReadMetadata() {
        if (_input.Read(1) != 0) throw new ManagedBrotliFormatException(_input.LastByteOffset, "a zero metadata reserved bit");
        int sizeBytes = _input.Read(2);
        int size = 0;
        if (sizeBytes != 0) {
            size = _input.Read(sizeBytes * 8);
            if (sizeBytes > 1 && size >> ((sizeBytes - 1) * 8) == 0)
                throw new ManagedBrotliFormatException(_input.LastByteOffset, "a minimal metadata length");
            size++;
        }
        _input.Align();
        _chargeMetadata?.Invoke(size);
        _chargeWork?.Invoke(size);
        while (size != 0) {
            CheckCancellation();
            size -= _input.ReadAligned(null, 0, size);
        }
    }

    private void ReadCopy(ManagedBrotliMetaBlock block) {
        int length = _copyLength;
        _copyLength = 0;
        bool push = false;
        int distance = _command < 128 ? _recent[0] : block.ReadDistance(_input, length, _recent, out push);
        if (distance <= 0) throw _input.Invalid("a positive backward distance");

        int available = (int)Math.Min(_total, _window);
        if (distance > available) {
            _pending = TransformWord(_input, length, distance - available - 1, _word);
            _wordOffset = _copyDistance = 0;
        } else {
            _pending = length;
            _copyDistance = distance;
            if (push) {
                _recent[3] = _recent[2];
                _recent[2] = _recent[1];
                _recent[1] = _recent[0];
                _recent[0] = distance;
            }
        }
        if (_pending > _remaining) throw _input.Invalid("copy length within the meta-block");
    }

    /// <summary>Copies a match. The history ends where this read's output starts, and what follows is still in the output.</summary>
    private void CopyHistory(byte[] output, int start, int offset, int count, int distance, long total) {
        int older = distance - (offset - start);
        if (older > 0) {
            older = Math.Min(older, count);
            int source = (int)(total - distance) & _mask;
            int first = Math.Min(older, _history!.Length - source);
            Buffer.BlockCopy(_history, source, output, offset, first);
            if (first < older) Buffer.BlockCopy(_history, 0, output, offset + first, older - first);
            offset += older;
            count -= older;
        }
        // An overlapping match repeats the same prefix at its backward distance.
        for (int from = offset - distance; count > 0; ) {
            int take = Math.Min(offset - from, count);
            Buffer.BlockCopy(output, from, output, offset, take);
            offset += take;
            count -= take;
        }
    }

    private void Advance(byte[] output, int offset, int count) {
        _previous = count == 1 ? _last : output[offset + count - 2];
        _last = output[offset + count - 1];
        _total += count;
        _remaining -= count;
    }

    /// <summary>Keeps the end of this read's output for matches in later reads.</summary>
    private void Remember(byte[] output, int offset, int count) {
        int keep = Math.Min(count, _history!.Length);
        int start = (int)(_total - keep) & _mask;
        int first = Math.Min(keep, _history.Length - start);
        int source = offset + count - keep;
        Buffer.BlockCopy(output, source, _history, start, first);
        if (first < keep) Buffer.BlockCopy(output, source + first, _history, 0, keep - first);
    }

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            _disposed = true;
            if (!_leaveOpen) _source.Dispose();
        }
        base.Dispose(disposing);
    }

    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
