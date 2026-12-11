using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one lzip version 1 member: header, an LZMA stream ending with the end-of-stream marker, and the
/// CRC-32, data size and member size trailer. Nothing is seeked or spooled.</summary>
internal sealed class LzipWriteStream : Stream, IAbortableWriteStream {
    private const int HeaderBytes = 6;
    private const int TrailerBytes = 20;
    private readonly CountingStream _destination;
    private readonly bool _leaveOpen;
    private readonly CancellationToken _token;
    private readonly byte[] _input;
    private LzmaArchiveEncoder? _encoder;
    private int _buffered;
    private long _plainBytes;
    private uint _crc = OfficeCrc32.Begin();
    private bool _finished;
    private bool _faulted;
    private bool _disposed;

    internal LzipWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken token = default) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _leaveOpen = leaveOpen;
        _token = token;
        _token.ThrowIfCancellationRequested();
        _encoder = new LzmaArchiveEncoder(level, lzma1: true);
        _input = new byte[_encoder.ChunkBytes];
        _destination = new CountingStream(destination);
        // The encoder's dictionaries are powers of two from 64 KiB to 64 MiB, so the coded size is just the exponent.
        int log = 0;
        for (int bytes = _encoder.DictionaryBytes; bytes > 1; bytes >>= 1) log++;
        _destination.Write(new byte[] { (byte)'L', (byte)'Z', (byte)'I', (byte)'P', 1, (byte)log }, 0, HeaderBytes);
    }

    public override bool CanRead => false;
    public override bool CanSeek => false;
    public override bool CanWrite => !_disposed && !_finished && !_faulted;
    public override long Length => throw new NotSupportedException();
    public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
    public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();

    public override void Flush() {
        EnsureWritable();
        // Encoding boundaries stay independent of the caller's write and flush pattern.
        try { _destination.Flush(); }
        catch { Abort(); throw; }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        try {
            while (count > 0) {
                _token.ThrowIfCancellationRequested();
                int take = Math.Min(count, _input.Length - _buffered);
                Buffer.BlockCopy(buffer, offset, _input, _buffered, take);
                _buffered += take;
                offset += take;
                count -= take;
                if (_buffered == _input.Length) WriteChunk();
            }
        } catch {
            Abort();
            throw;
        }
    }

    internal void Finish() {
        if (_finished) return;
        EnsureWritable();
        try {
            _token.ThrowIfCancellationRequested();
            if (_buffered != 0) WriteChunk();
            _encoder!.Finish(_destination, endMarker: true);
            var trailer = new byte[TrailerBytes];
            ArchiveLittleEndian.Write32(trailer, 0, OfficeCrc32.Complete(_crc));
            WriteUInt64(trailer, 4, (ulong)_plainBytes);
            WriteUInt64(trailer, 12, (ulong)checked(_destination.Written + TrailerBytes));
            _destination.Write(trailer, 0, trailer.Length);
            _destination.Flush();
            _finished = true;
            ReleaseEncoder();
        } catch {
            Abort();
            throw;
        }
    }

    public void Abort() {
        _faulted = true;
        ReleaseEncoder();
    }

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            try {
                if (!_faulted) Finish();
            } finally {
                _disposed = true;
                ReleaseEncoder();
                if (!_leaveOpen) _destination.Inner.Dispose();
            }
        }
        base.Dispose(disposing);
    }

    private void WriteChunk() {
        _plainBytes = checked(_plainBytes + _buffered);
        _crc = OfficeCrc32.Append(_crc, _input, 0, _buffered);
        _encoder!.WriteChunk(_destination, _input, _buffered, _token);
        _buffered = 0;
    }

    private void ReleaseEncoder() {
        _encoder?.Dispose();
        _encoder = null;
    }

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(LzipWriteStream));
        if (_faulted) throw new InvalidOperationException("The lzip writer failed and cannot accept more data.");
        if (_finished) throw new InvalidOperationException("The lzip member is already finished.");
    }

    private static void WriteUInt64(byte[] buffer, int offset, ulong value) {
        ArchiveLittleEndian.Write32(buffer, offset, (uint)value);
        ArchiveLittleEndian.Write32(buffer, offset + 4, (uint)(value >> 32));
    }

    /// <summary>Counts the bytes passed to the destination, for the member size in the trailer.</summary>
    private sealed class CountingStream : Stream {
        internal CountingStream(Stream inner) => Inner = inner;
        internal Stream Inner { get; }
        internal long Written { get; private set; }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => throw new NotSupportedException();
        public override long Position { get => throw new NotSupportedException(); set => throw new NotSupportedException(); }
        public override void Flush() => Inner.Flush();
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) {
            Inner.Write(buffer, offset, count);
            Written += count;
        }
        public override void WriteByte(byte value) {
            Inner.WriteByte(value);
            Written++;
        }
    }
}
