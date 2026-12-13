using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Compression;

/// <summary>The seek table of the Zstandard seekable format: a skippable frame at the end of the stream that lists every
/// frame's compressed and decompressed size, and optionally the low 32 bits of the XXH64 of its content.</summary>
internal sealed class ZstandardSeekTable {
    internal const uint SkippableMagic = 0x184D2A5E;
    internal const uint SeekableMagic = 0x8F92EAB1;
    internal const int FooterSize = 9;
    internal const byte ChecksumFlag = 0x80;
    // Bits 6-2 are reserved for changes a reader must understand; bits 1-0 may be ignored.
    private const byte ReservedBits = 0x7C;
    // Bounds the table's memory at about 20 bytes per frame; a larger table is decoded as an ordinary stream.
    internal const int MaximumFrames = 1 << 20;
    // The largest byte array the runtime allocates; a decoded frame is held in one.
    private const int MaximumFrameBytes = 0x7FFFFFC7;

    // _compressed[i] and _plain[i] are where frame i starts; the last element of each is the total.
    private readonly long[] _compressed;
    private readonly long[] _plain;
    private readonly uint[]? _checksums;

    private ZstandardSeekTable(long[] compressed, long[] plain, uint[]? checksums) {
        _compressed = compressed;
        _plain = plain;
        _checksums = checksums;
    }

    internal int FrameCount => _plain.Length - 1;
    internal long Length => _plain[_plain.Length - 1];
    internal bool Checksummed => _checksums != null;
    internal long CompressedStart(int frame) => _compressed[frame];
    internal long CompressedSize(int frame) => _compressed[frame + 1] - _compressed[frame];
    internal long PlainStart(int frame) => _plain[frame];
    internal int PlainSize(int frame) => (int)(_plain[frame + 1] - _plain[frame]);
    internal uint? Checksum(int frame) => _checksums?[frame];

    /// <summary>The frame that holds decompressed byte <paramref name="position"/>, which must be below <see cref="Length"/>.</summary>
    internal int FrameAt(long position) {
        int low = 0, high = FrameCount - 1;
        while (low < high) {
            int middle = low + (high - low + 1) / 2;
            if (_plain[middle] <= position) low = middle;
            else high = middle - 1;
        }
        return low;
    }

    /// <summary>Reads the seek table at the end of <paramref name="source"/>. Returns null unless the stream ends with a
    /// table this reader understands whose frames, laid end to end, reach exactly the table, and whose frames each
    /// decompress to at most <paramref name="maximumFrame"/> bytes and fit in one array. The source position is not restored.</summary>
    internal static ZstandardSeekTable? TryRead(Stream source, long maximumFrame, CancellationToken token) {
        long length = source.Length;
        if (length < 8 + FooterSize) return null;
        var footer = new byte[FooterSize];
        if (!ReadAt(source, length - FooterSize, footer, FooterSize)) return null;
        uint frames = ArchiveLittleEndian.Read32(footer, 0);
        byte descriptor = footer[4];
        if (ArchiveLittleEndian.Read32(footer, 5) != SeekableMagic || (descriptor & ReservedBits) != 0) return null;
        if (frames == 0 || frames > MaximumFrames) return null;
        bool checksummed = (descriptor & ChecksumFlag) != 0;
        int entrySize = checksummed ? 12 : 8;
        long frameSize = (long)frames * entrySize + FooterSize;
        long tableStart = length - 8 - frameSize;
        if (tableStart < 0) return null;
        var header = new byte[8];
        if (!ReadAt(source, tableStart, header, 8)
            || ArchiveLittleEndian.Read32(header, 0) != SkippableMagic || ArchiveLittleEndian.Read32(header, 4) != frameSize)
            return null;

        var compressed = new long[frames + 1];
        var plain = new long[frames + 1];
        uint[]? checksums = checksummed ? new uint[frames] : null;
        var entries = new byte[Math.Min(frameSize - FooterSize, 64 * 1024 / entrySize * entrySize)];
        source.Position = tableStart + 8;
        for (int frame = 0; frame < frames;) {
            token.ThrowIfCancellationRequested();
            int batch = (int)Math.Min(frames - frame, entries.Length / entrySize);
            if (!ReadAt(source, source.Position, entries, batch * entrySize)) return null;
            for (int index = 0; index < batch; index++, frame++) {
                int at = index * entrySize;
                uint compressedSize = ArchiveLittleEndian.Read32(entries, at);
                uint plainSize = ArchiveLittleEndian.Read32(entries, at + 4);
                // Every listed frame holds at least a frame header, and the decoded frame is held in memory.
                if (compressedSize == 0 || plainSize > Math.Min(maximumFrame, MaximumFrameBytes)) return null;
                compressed[frame + 1] = compressed[frame] + compressedSize;
                plain[frame + 1] = plain[frame] + plainSize;
                if (checksums != null) checksums[frame] = ArchiveLittleEndian.Read32(entries, at + 8);
            }
        }
        return compressed[frames] == tableStart ? new ZstandardSeekTable(compressed, plain, checksums) : null;
    }

    private static bool ReadAt(Stream source, long position, byte[] buffer, int count) {
        source.Position = position;
        int total = 0, read;
        while (total < count && (read = source.Read(buffer, total, count - total)) > 0) total += read;
        return total == count;
    }
}

/// <summary>Decode work charged by every stream opened on one seekable file, so they share one allowance. Each charge is
/// claimed atomically against the limit, so streams decoding at the same time can't together exceed it.</summary>
internal sealed class ZstandardSeekableWork {
    private long _total;

    /// <param name="initial">Work already charged for this input before the table was read.</param>
    internal ZstandardSeekableWork(long initial = 0) => _total = initial;

    internal long Total => Interlocked.Read(ref _total);

    /// <summary>Adds <paramref name="work"/>, or throws without adding it when the total would exceed
    /// <paramref name="maximum"/>.</summary>
    internal void Claim(long work, long maximum) {
        long current = Interlocked.Read(ref _total);
        while (true) {
            long next = current;
            ArchiveLimits.Add(ref next, work, maximum, nameof(ArchiveReaderOptions.MaxDecompressionWorkBytes));
            long seen = Interlocked.CompareExchange(ref _total, next, current);
            if (seen == current) return;
            current = seen;
        }
    }

    internal void Release(long work) => Interlocked.Add(ref _total, -work);
}

/// <summary>A read-only, seekable view of the content of a Zstandard stream with a seek table. Only the frame that holds
/// the requested position is decoded, and the most recent one is kept for the next read. Each frame must decode to
/// exactly the size its table entry gives, with a valid content checksum when the frame has one and a matching table
/// checksum when the table has them; otherwise the read fails with <see cref="ArchiveCorruptionException"/>. Frames listed as
/// empty hold no position, so they are checked by the read that reaches the end of the content.</summary>
internal sealed class ZstandardSeekableStream : Stream {
    private readonly Stream _source;
    private readonly bool _ownsSource;
    private readonly ZstandardSeekTable _table;
    private readonly ArchiveLimits _limits;
    private readonly ZstandardSeekableWork _work;
    private readonly long _maximumWindow;
    private readonly CancellationToken _token;
    private bool _emptyFramesChecked;
    private bool _decodedContent;
    private bool _framesChecksummed = true;
    private byte[] _frame = Array.Empty<byte>();
    private int _frameIndex = -1;
    private long _position;
    private bool _disposed;

    /// <param name="source">The whole compressed stream, readable and seekable.</param>
    /// <param name="table">The seek table read from <paramref name="source"/>.</param>
    /// <param name="limits">Window and decode-work limits; decoding charges work to their operation budget, as the
    /// expansion was already reserved when the content was selected.</param>
    /// <param name="work">Work charged by every stream on this file, which counts against the same
    /// MaxDecompressionWorkBytes; this stream claims its own decoding from it as it goes, including failed attempts.</param>
    /// <param name="ownsSource">Disposes <paramref name="source"/> with this stream.</param>
    /// <param name="token">Cancels synchronous reads, for a stream that serves one operation; asynchronous reads use
    /// their own token as well.</param>
    internal ZstandardSeekableStream(Stream source, ZstandardSeekTable table, ArchiveLimits limits, ZstandardSeekableWork work,
        bool ownsSource, CancellationToken token = default) {
        _source = source;
        _table = table;
        _ownsSource = ownsSource;
        _limits = limits;
        _work = work;
        _maximumWindow = limits.Window;
        _token = token;
    }

    /// <summary>Work this stream's own decoding has charged, as <see cref="ZstandardSeekableWork"/> counts every stream's.</summary>
    internal long ChargedWork { get; private set; }

    /// <summary>Whether a content checksum covered every nonempty frame this stream has decoded, and there was one.</summary>
    internal bool FramesChecksummed => _decodedContent && _framesChecksummed;

    public override bool CanRead => !_disposed;
    public override bool CanSeek => !_disposed;
    public override bool CanWrite => false;
    public override long Length { get { ThrowIfDisposed(); return _table.Length; } }
    public override long Position {
        get { ThrowIfDisposed(); return _position; }
        set => Seek(value, SeekOrigin.Begin);
    }

    public override int Read(byte[] buffer, int offset, int count) => Read(buffer, offset, count, _token);

    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        if (cancellationToken.IsCancellationRequested) return Task.FromCanceled<int>(cancellationToken);
        try {
            if (!_token.CanBeCanceled) return Task.FromResult(Read(buffer, offset, count, cancellationToken));
            using var both = CancellationTokenSource.CreateLinkedTokenSource(_token, cancellationToken);
            return Task.FromResult(Read(buffer, offset, count, both.Token));
        } catch (OperationCanceledException) when (cancellationToken.IsCancellationRequested) {
            return Task.FromCanceled<int>(cancellationToken);
        } catch (Exception error) {
            return Task.FromException<int>(error);
        }
    }

    private int Read(byte[] buffer, int offset, int count, CancellationToken token) {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        if (count == 0) return 0;
        token.ThrowIfCancellationRequested();
        if (_position >= _table.Length) {
            CheckEmptyFrames(token);
            return 0;
        }
        int frame = _table.FrameAt(_position);
        Load(frame, token);
        int within = (int)(_position - _table.PlainStart(frame));
        int take = Math.Min(count, _table.PlainSize(frame) - within);
        Buffer.BlockCopy(_frame, within, buffer, offset, take);
        _position += take;
        // Readers bounded to the content length never ask past it, so the end is checked on the read that reaches it.
        if (_position == _table.Length) CheckEmptyFrames(token);
        return take;
    }

    public override long Seek(long offset, SeekOrigin origin) {
        ThrowIfDisposed();
        long target = origin switch {
            SeekOrigin.Begin => offset,
            SeekOrigin.Current => checked(_position + offset),
            SeekOrigin.End => checked(_table.Length + offset),
            _ => throw new ArgumentOutOfRangeException(nameof(origin))
        };
        if (target < 0) throw new IOException("The stream cannot be positioned before its start.");
        _position = target;
        return target;
    }

    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (!_disposed) {
            _disposed = true;
            if (disposing && _ownsSource) _source.Dispose();
        }
        base.Dispose(disposing);
    }

    /// <summary>Decodes every frame the table lists as empty, once, so that a frame hiding content behind a zero size
    /// fails a read that reaches the end.</summary>
    private void CheckEmptyFrames(CancellationToken token) {
        if (_emptyFramesChecked) return;
        for (int frame = 0; frame < _table.FrameCount; frame++) {
            if (_table.PlainSize(frame) == 0) Load(frame, token);
        }
        _emptyFramesChecked = true;
    }

    private void Load(int frame, CancellationToken token) {
        if (frame == _frameIndex) return;
        _frameIndex = -1;
        int size = _table.PlainSize(frame);
        if (_frame.Length < size) _frame = new byte[size];
        long start = _table.CompressedStart(frame);
        var output = new FrameBuffer(_frame, size);
        var window = new SeekableReadWindowStream(_source, start, _table.CompressedSize(frame), cancellationToken: token);
        // Each charge claims its share of the work allowance the streams on this file have together. Nothing reserves a
        // seekable file's expansion up front, so every decode, including a frame decoded again after a seek, counts its
        // decoded bytes against the operation's MaxExpandedBytes and MaxCompressionRatio.
        var budget = new ArchiveBlockBudget(_limits, _work);
        var settings = new ZstandardDecoderSettings(_maximumWindow, nameof(ArchiveReaderOptions.MaxWindowBytes), _maximumWindow,
            budget, null, null, token);
        ZstandardDecodeResult result;
        try {
            result = ZstandardDecoder.Decode(window, output, settings);
        } catch (ArchiveCorruptionException error) when (error.Offset is long at) {
            // Report the offset in the whole stream rather than within the frame.
            throw new ArchiveCorruptionException(ZstandardDecoder.FormatName, start + at, error.Expected ?? "valid frame content");
        } finally {
            ChargedWork += budget.Work;
        }
        if (result.Frames + result.SkippableFrames != 1)
            throw ZstandardDecoder.Corrupt(start, "exactly one frame where the seek table lists one");
        if (output.Count != size)
            throw ZstandardDecoder.Corrupt(start, $"a frame of {size} decompressed bytes, as the seek table lists");
        if (_table.Checksum(frame) is uint expected && unchecked((uint)XxHash64.Compute(_frame, 0, size)) != expected)
            throw ZstandardDecoder.Corrupt(start, "frame content that matches its seek table checksum");
        if (size > 0) {
            _decodedContent = true;
            _framesChecksummed &= result.Checksummed;
        }
        _frameIndex = frame;
    }

    private void ThrowIfDisposed() {
        if (_disposed) throw new ObjectDisposedException(nameof(ZstandardSeekableStream));
    }

    /// <summary>Receives one decoded frame into a fixed buffer and rejects anything beyond the size the table lists.
    /// Its errors carry offsets within the frame, which the caller moves to the whole stream.</summary>
    private sealed class FrameBuffer : Stream {
        private readonly byte[] _buffer;
        private readonly int _capacity;

        internal FrameBuffer(byte[] buffer, int capacity) {
            _buffer = buffer;
            _capacity = capacity;
        }

        internal int Count { get; private set; }

        public override void Write(byte[] buffer, int offset, int count) {
            if (count > _capacity - Count)
                throw ZstandardDecoder.Corrupt(0, $"a frame of {_capacity} decompressed bytes, as the seek table lists");
            Buffer.BlockCopy(buffer, offset, _buffer, Count, count);
            Count += count;
        }

        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => Count;
        public override long Position { get => Count; set => throw new NotSupportedException(); }
        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }
}
