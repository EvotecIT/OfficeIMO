using OfficeIMO.Archives.SevenZip;
using OfficeIMO.Drawing;

namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one CRC-32 checked XZ stream with at most one LZMA2 block, without seeking or spooling.</summary>
internal sealed class XzWriteStream : Stream {
    // Magic, stream flags (Check ID 1), and CRC-32 of the flags.
    private static readonly byte[] StreamHeader = { 0xfd, 0x37, 0x7a, 0x58, 0x5a, 0x00, 0x00, 0x01, 0x69, 0x22, 0xde, 0x36 };
    private readonly Stream _destination;
    private readonly bool _leaveOpen;
    private readonly CancellationToken _token;
    private readonly byte[] _input;
    private readonly byte[] _blockHeader;
    // The Index uses at most two one-byte fields, two nine-byte VLIs and a four-byte CRC, with padding to four bytes.
    private readonly byte[] _fields = new byte[24];
    private LzmaArchiveEncoder? _encoder;
    private int _buffered;
    private long _packedBytes;
    private long _plainBytes;
    private uint _blockCrc = OfficePngCrc32.Begin();
    private bool _finished;
    private bool _faulted;
    private bool _disposed;

    internal XzWriteStream(Stream destination, bool leaveOpen, ArchiveCompressionLevel level, CancellationToken token = default) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _destination = destination;
        _leaveOpen = leaveOpen;
        _token = token;
        _token.ThrowIfCancellationRequested();
        _encoder = new LzmaArchiveEncoder(level);
        _input = new byte[_encoder.ChunkBytes];
        _blockHeader = CreateBlockHeader(_encoder.DictionaryProperty);
        _destination.Write(StreamHeader, 0, StreamHeader.Length);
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
        // Keep chunk boundaries independent of the caller's write and flush pattern.
        try { _destination.Flush(); }
        catch { Abort(); throw; }
    }

    public override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count)
            throw new ArgumentOutOfRangeException(nameof(count));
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
            _token.ThrowIfCancellationRequested();
            if (_plainBytes != 0) WriteBlockTrailer();
            _token.ThrowIfCancellationRequested();
            WriteIndexAndFooter();
            _destination.Flush();
            _finished = true;
            ReleaseEncoder();
        } catch {
            Abort();
            throw;
        }
    }

    internal void Abort() {
        _faulted = true;
        ReleaseEncoder();
    }

    private void ReleaseEncoder() {
        _encoder?.Dispose();
        _encoder = null;
    }

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            try {
                if (!_faulted) Finish();
            } finally {
                _disposed = true;
                ReleaseEncoder();
                if (!_leaveOpen) _destination.Dispose();
            }
        }
        base.Dispose(disposing);
    }

    private static byte[] CreateBlockHeader(byte dictionaryProperty) {
        // One LZMA2 filter with a one-byte dictionary property and no optional sizes.
        byte[] header = { 2, 0, 0x21, 1, dictionaryProperty, 0, 0, 0, 0, 0, 0, 0 };
        ArchiveLittleEndian.Write32(header, 8, OfficePngCrc32.Compute(header, 0, 8));
        return header;
    }

    private void WriteChunk() {
        if (_plainBytes == 0) _destination.Write(_blockHeader, 0, _blockHeader.Length);
        _plainBytes = checked(_plainBytes + _buffered);
        _packedBytes = checked(_packedBytes + _encoder!.WriteChunk(_destination, _input, _buffered, _token));
        _blockCrc = OfficePngCrc32.Append(_blockCrc, _input, 0, _buffered);
        _buffered = 0;
    }

    private void WriteBlockTrailer() {
        _packedBytes = checked(_packedBytes + 1);
        _destination.WriteByte(0); // LZMA2 end marker is part of Compressed Data.
        int padding = Padding(_packedBytes); // The Block Header is already aligned.
        Array.Clear(_fields, 0, padding);
        ArchiveLittleEndian.Write32(_fields, padding, OfficePngCrc32.Complete(_blockCrc));
        _destination.Write(_fields, 0, padding + 4);
    }

    private void WriteIndexAndFooter() {
        _fields[0] = 0;
        _fields[1] = _plainBytes == 0 ? (byte)0 : (byte)1;
        int cursor = 2;
        if (_plainBytes != 0) {
            cursor = WriteVli(cursor, checked(_blockHeader.Length + _packedBytes + 4));
            cursor = WriteVli(cursor, _plainBytes);
        }
        int padding = Padding(cursor);
        Array.Clear(_fields, cursor, padding);
        cursor += padding;
        ArchiveLittleEndian.Write32(_fields, cursor, OfficePngCrc32.Compute(_fields, 0, cursor));
        int indexSize = cursor + 4;
        _destination.Write(_fields, 0, indexSize);

        _token.ThrowIfCancellationRequested();
        ArchiveLittleEndian.Write32(_fields, 4, (uint)(indexSize / 4 - 1));
        _fields[8] = StreamHeader[6];
        _fields[9] = StreamHeader[7];
        _fields[10] = (byte)'Y';
        _fields[11] = (byte)'Z';
        ArchiveLittleEndian.Write32(_fields, 0, OfficePngCrc32.Compute(_fields, 4, 6));
        _destination.Write(_fields, 0, 12);
    }

    private int WriteVli(int offset, long value) {
        while (value >= 0x80) {
            _fields[offset++] = (byte)(0x80 | (value & 0x7f));
            value >>= 7;
        }
        _fields[offset++] = (byte)value;
        return offset;
    }

    private static int Padding(long size) => (int)((4 - size % 4) % 4);

    private void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(nameof(XzWriteStream));
        if (_faulted || _finished) throw new InvalidOperationException("The xz stream writer has finished or failed.");
    }
}
