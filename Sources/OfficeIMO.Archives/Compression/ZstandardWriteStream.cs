namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one checksummed streaming frame, with block boundaries independent of the caller's write sizes.</summary>
internal sealed class ZstandardWriteStream : Stream {
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly XxHash64 _checksum = new();
    private readonly byte[] _block;
    private readonly ArchiveCompressionLevel _level;
    private readonly int _window;
    private readonly byte[] _header = new byte[4];
    private ZstandardBlockEncoder? _encoder;
    private int _count;
    private bool _faulted;
    private bool _disposed;

    internal ZstandardWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination;
        _leaveOpen = leaveOpen;
        _level = ArchiveCompressionLevels.Validate(level);
        int windowLog = _level switch {
            ArchiveCompressionLevel.Fastest => 16,
            ArchiveCompressionLevel.Fast => 18,
            ArchiveCompressionLevel.Best => 22,
            ArchiveCompressionLevel.Smallest => 23,
            _ => 21
        };
        _window = 1 << windowLog;
        _block = new byte[Math.Min(_window, ZstandardBlockEncoder.MaximumBlockCapacity)];
        // RFC 8878 frame header without a declared source length, with a content checksum.
        var header = new byte[] { 0x28, 0xB5, 0x2F, 0xFD, 0x04, (byte)((windowLog - 10) << 3) };
        _destination.Write(header, 0, header.Length);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_disposed && !_faulted;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Flush() {
        EnsureWritable();
        try {
            _destination.Flush();
        } catch {
            _faulted = true;
            throw;
        }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfNegative(count);
        if (count > buffer.Length - offset) throw new ArgumentException("The offset and count exceed the source buffer.");
        try {
            while (count > 0) {
                int take = Math.Min(count, _block.Length - _count);
                Buffer.BlockCopy(buffer, offset, _block, _count, take);
                _count += take;
                offset += take;
                count -= take;
                if (_count == _block.Length) EmitBlock(final: false);
            }
        } catch {
            _faulted = true;
            throw;
        }
    }

    internal void Abort() => _faulted = true;

    protected override void Dispose(bool disposing) {
        if (!disposing || _disposed) return;
        _disposed = true;
        try {
            if (!_faulted) {
                EmitBlock(final: true);
                StoreHeader(unchecked((uint)_checksum.Complete()));
                _destination.Write(_header, 0, 4);
            }
        } finally {
            if (!_leaveOpen) _destination.Dispose();
            base.Dispose(disposing);
        }
    }

    private void EmitBlock(bool final) {
        _checksum.Append(_block, 0, _count);
        bool uniform = _count > 1 && IsUniform();
        int encoded = 0;
        if (_count >= 4 && !(uniform && final)) {
            if (_encoder == null) {
                int capacity = _block.Length;
                if (final) {
                    capacity = 4;
                    while (capacity < _count) capacity <<= 1;
                }
                _encoder = new ZstandardBlockEncoder(_window, capacity, _level);
            }
            encoded = _encoder.Encode(_block, _count, uniform);
        }
        if (uniform) {
            WriteBlockHeader(1, _count, final);
            _destination.Write(_block, 0, 1);
        } else {
            if (encoded > 0) {
                WriteBlockHeader(2, encoded, final);
                _destination.Write(_encoder!.Payload, 0, encoded);
            } else {
                WriteBlockHeader(0, _count, final);
                _destination.Write(_block, 0, _count);
            }
        }
        _count = 0;
    }

    private bool IsUniform() {
        for (int i = 1; i < _count; i++) {
            if (_block[i] != _block[0]) return false;
        }
        return true;
    }

    private void WriteBlockHeader(int type, int count, bool final) {
        StoreHeader((uint)((count << 3) | (type << 1) | (final ? 1 : 0)));
        _destination.Write(_header, 0, 3);
    }

    private void StoreHeader(uint word) {
        _header[0] = (byte)word;
        _header[1] = (byte)(word >> 8);
        _header[2] = (byte)(word >> 16);
        _header[3] = (byte)(word >> 24);
    }

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(ZstandardWriteStream));
        if (_faulted) throw new InvalidOperationException("A previous write failed; the Zstandard frame is incomplete.");
    }
}
