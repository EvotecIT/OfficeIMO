using System.IO.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Decodes a bounded ZIP member on demand and validates the payload when fully read.</summary>
internal sealed class OfficeZipMemberReadStream : Stream {
    private readonly Stream _compressed;
    private readonly Stream _reader;
    private readonly long _length;
    private readonly uint _expectedCrc;
    private uint _crc = OfficePngCrc32.Begin();
    private long _position;
    private bool _valid;
    private bool _disposed;

    internal OfficeZipMemberReadStream(Stream compressed, OfficeArchiveSafety.ZipCentralDirectoryRecord record) {
        _compressed = compressed;
        _reader = record.CompressionMethod == 0 ? compressed : new DeflateStream(compressed, CompressionMode.Decompress, leaveOpen: true);
        _length = record.UncompressedSize;
        _expectedCrc = record.Crc32;
    }

    public override bool CanRead => !_disposed;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => _length;
    public override long Position {
        get => _position;
        set => throw new NotSupportedException();
    }

    public override int Read(byte[] buffer, int offset, int count) {
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
#if NET8_0_OR_GREATER
        return Read(buffer.AsSpan(offset, count));
#else
        int requested = GetReadLength(count);
        int read = requested == 0 ? 0 : _reader.Read(buffer, offset, requested);
        _crc = OfficePngCrc32.Append(_crc, buffer, offset, read);
        CompleteRead(count, requested, read);
        return read;
#endif
    }

#if NET8_0_OR_GREATER
    public override int Read(Span<byte> buffer) {
        int requested = GetReadLength(buffer.Length);
        int read = requested == 0 ? 0 : _reader.Read(buffer.Slice(0, requested));
        _crc = OfficePngCrc32.Append(_crc, buffer.Slice(0, read));
        CompleteRead(buffer.Length, requested, read);
        return read;
    }
#endif

    private int GetReadLength(int count) {
        if (_disposed) throw new ObjectDisposedException(nameof(OfficeZipMemberReadStream));
        return (int)Math.Min(count, _length - _position);
    }

    private void CompleteRead(int count, int requested, int read) {
        if (requested > 0 && read == 0) throw new InvalidDataException("A package member ends before its declared length.");
        _position += read;
        if (count == 0 || _position != _length || _valid) return;
        if (_reader.ReadByte() != -1) throw new InvalidDataException("A package member inflates past its declared length.");
        if (!ReferenceEquals(_reader, _compressed)) {
            _compressed.Position = 0;
            bool exact = _compressed is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> segment)
                ? OfficeDeflateStreamValidator.TryValidateExact(segment.Array!, segment.Offset, segment.Count, _length)
                : OfficeDeflateStreamValidator.TryValidateExact(_compressed, _length);
            if (!exact) throw new InvalidDataException("A package member has invalid or incomplete Deflate framing.");
        }
        if (OfficePngCrc32.Complete(_crc) != _expectedCrc) throw new InvalidDataException("A package member does not match its ZIP checksum.");
        _valid = true;
    }

    public override void Flush() { }
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            _disposed = true;
            if (!ReferenceEquals(_reader, _compressed)) _reader.Dispose();
            _compressed.Dispose();
        }
        base.Dispose(disposing);
    }
}
