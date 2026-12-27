namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one bzip2 member with deterministic block boundaries and block and member checksums.</summary>
internal sealed class BZip2WriteStream : CompressionWriteStream {
    private readonly CancellationToken _token;
    private readonly BZip2BitEncoder _output;
    private readonly int _blockCapacity;
    private byte[] _input = Array.Empty<byte>();
    private readonly int _iterations;
    private BZip2BlockEncoder? _encoder;
    private readonly ArchiveEncoderCache? _encoders;
    private int _buffered;
    private uint _combinedCrc;

    private static (int Digit, int Iterations) Profile(ArchiveCompressionLevel level) => ArchiveCompressionLevels.Validate(level) switch {
        ArchiveCompressionLevel.Fastest => (1, 1),
        ArchiveCompressionLevel.Fast => (3, 2),
        ArchiveCompressionLevel.Best => (9, 6),
        ArchiveCompressionLevel.Smallest => (9, 8),
        _ => (9, 4)
    };

    /// <summary>Conservative packed size for a member with a known ZIP32 input extent.</summary>
    internal static long MaximumEncodedSize(uint rawSize, ArchiveCompressionLevel level = ArchiveCompressionLevel.Default) {
        long minimumBlock = Profile(level).Digit * 80_000L - 4;
        long blocks = ((long)rawSize + minimumBlock - 1) / minimumBlock;
        // RLE1 can add at most one byte per four inputs. Each block adds an EOB token.
        long tokens = rawSize + (long)rawSize / 4 + blocks;
        // The encoder prices a two-table balanced fallback with at most nine bits per token,
        // one bit per selector and fewer than 2048 bits of per-block header and table fields.
        long bits = 112L + 9 * tokens + tokens / 50 + 2049 * blocks;
        return (bits + 7) / 8;
    }

    internal BZip2WriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken cancellationToken = default,
        ArchiveEncoderCache? encoders = null)
        : base("bzip2", destination, leaveOpen) {
        cancellationToken.ThrowIfCancellationRequested();

        _token = cancellationToken;
        _output = new BZip2BitEncoder(destination);
        (int digit, _iterations) = Profile(level);
        _blockCapacity = digit * 100_000;
        _encoders = encoders;
        byte[] header = { 0x42, 0x5a, 0x68, (byte)('0' + digit) };
        Destination.Write(header, 0, header.Length);
        if (encoders == null) return;
        _encoder = encoders.TakeBZip2(out byte[]? input);
        if (input != null) _input = input;
    }

    protected override void FlushCore() {
        _token.ThrowIfCancellationRequested();
        _output.FlushBytes();
        Destination.Flush();
    }

    protected override void WriteCore(byte[] buffer, int offset, int count) {
        _token.ThrowIfCancellationRequested();
        while (count != 0) {
            int take = Math.Min(count, _blockCapacity - _buffered);
            EnsureInputCapacity(_buffered + take);
            Buffer.BlockCopy(buffer, offset, _input, _buffered, take);
            _buffered += take;
            offset += take;
            count -= take;
            if (_buffered == _blockCapacity) WriteBlock();
        }
    }

    /// <summary>Completes the member, including its combined CRC and final byte padding.</summary>
    protected override void FinishCore() {
        _token.ThrowIfCancellationRequested();
        while (_buffered > 0) WriteBlock();
        _output.Write(0x177245, 24);
        _output.Write(0x385090, 24);
        _output.Write(_combinedCrc, 32);
        _output.Finish();
    }

    protected override void Release(bool completed) {
        if (completed && _encoder != null) _encoders?.Return(_encoder, _input);
        _encoder = null;
        _input = Array.Empty<byte>();
    }

    private void WriteBlock() {
        _token.ThrowIfCancellationRequested();
        int required = Math.Min(_blockCapacity, _buffered + _buffered / 4);
        if (_encoder == null || _encoder.Capacity < required) _encoder = new BZip2BlockEncoder(required, _iterations);
        int consumed = _encoder.WriteBlock(_input, _buffered, _output, _token, out uint blockCrc);
        _output.FlushBytes();
        _token.ThrowIfCancellationRequested();
        _combinedCrc = BZip2Crc.Combine(_combinedCrc, blockCrc);
        _buffered -= consumed;
        if (_buffered != 0) Buffer.BlockCopy(_input, consumed, _input, 0, _buffered);
    }

    private void EnsureInputCapacity(int required) {
        if (required <= _input.Length) return;
        int capacity = Math.Min(_blockCapacity, Math.Max(4096, Math.Max(required, _input.Length * 2)));
        Array.Resize(ref _input, capacity);
    }
}
