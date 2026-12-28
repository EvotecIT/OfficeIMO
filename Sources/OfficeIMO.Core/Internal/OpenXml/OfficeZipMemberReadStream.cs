using System.Buffers;
using System.IO.Compression;
using OfficeIMO.Drawing;

namespace OfficeIMO.Core.Internal.OpenXml;

/// <summary>Decodes a bounded ZIP member on demand and validates the payload when fully read.</summary>
internal sealed class OfficeZipMemberReadStream : Stream {
    private readonly Stream _compressed;
    private readonly Stream _reader;
    private readonly long _length;
    private readonly uint _expectedCrc;
    private readonly bool _validates;
    private uint _crc = OfficeCrc32.Begin();
    private long _position;
    private bool _valid;
    private bool _disposed;

    /// <param name="compressed">The stored bytes of the member.</param>
    /// <param name="record">The member's central directory record.</param>
    /// <param name="validateWhileReading">Checks the Deflate framing while decoding, for members read in pieces;
    /// otherwise a second pass checks it at the end.</param>
    internal OfficeZipMemberReadStream(Stream compressed, OfficeArchiveSafety.ZipCentralDirectoryRecord record, bool validateWhileReading = false) {
        _compressed = compressed;
        _validates = validateWhileReading;
        _reader = record.CompressionMethod == 0 ? compressed
            : validateWhileReading ? OfficeDeflateStreamValidator.OpenInflateStream(compressed, record.UncompressedSize, CancellationToken.None)
            : new DeflateStream(compressed, CompressionMode.Decompress, leaveOpen: true);
        _length = record.UncompressedSize;
        _expectedCrc = record.Crc32;
    }

    public override bool CanRead => !_disposed;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => _length;
    /// <summary>
    /// The declared size, or less when it is far more than parts of this compressed size usually hold. Room reserved for
    /// this many bytes is in proportion to the file, whatever its headers say; a reader of an unusual part grows it.
    /// </summary>
    internal long ReservableLength => Math.Min(_length, ReferenceEquals(_reader, _compressed)
        ? _compressed.Length : _compressed.Length * 64L);
    public override long Position {
        get => _position;
        set => throw new NotSupportedException();
    }

    public override int Read(byte[] buffer, int offset, int count) {
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(offset));
#if NET8_0_OR_GREATER
        if (offset == 0 && TryReadWhole(buffer, count)) return (int)_length;
        return Read(buffer.AsSpan(offset, count));
#else
        int requested = GetReadLength(count);
        int read = requested == 0 ? 0 : _reader.Read(buffer, offset, requested);
        _crc = OfficeCrc32.Append(_crc, buffer, offset, read);
        CompleteRead(count, requested, read);
        return read;
#endif
    }

#if NET8_0_OR_GREATER
    /// <summary>
    /// Decodes and validates the member in one pass when the caller has room for all of it. Returns false with nothing
    /// consumed when it cannot, or when the payload is damaged: the ordinary read then reports what is wrong.
    /// </summary>
    private bool TryReadWhole(byte[] buffer, int count) {
        if (_disposed || _position != 0 || _length == 0 || count < _length || ReferenceEquals(_reader, _compressed)
            || _compressed.Position != 0 || _compressed.Length > int.MaxValue) return false;
        if (_compressed is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> segment)) {
            return TryInflateWhole(segment.Array!, segment.Offset, segment.Count, buffer);
        }
        // Payloads larger than their content are damaged or padded, and are read in small pieces instead.
        if (_compressed.Length > _length + _length / 8 + 1024) return false;
        int size = (int)_compressed.Length;
        byte[] payload = ArrayPool<byte>.Shared.Rent(size);
        try {
            bool complete = _compressed.ReadAtLeast(payload.AsSpan(0, size), size, throwOnEndOfStream: false) == size;
            _compressed.Position = 0;
            return complete && TryInflateWhole(payload, 0, size, buffer);
        } finally {
            ArrayPool<byte>.Shared.Return(payload);
        }
    }

    private bool TryInflateWhole(byte[] payload, int offset, int size, byte[] buffer) {
        int length = (int)_length;
        if (!OfficeDeflateStreamValidator.TryInflateExact(payload, offset, size, buffer, length, publish: null)) return false;
        uint crc = OfficeCrc32.Append(_crc, buffer.AsSpan(0, length));
        if (OfficeCrc32.Complete(crc) != _expectedCrc) return false;
        _crc = crc;
        _position = length;
        _valid = true;
        return true;
    }

    public override int Read(Span<byte> buffer) {
        int requested = GetReadLength(buffer.Length);
        int read = requested == 0 ? 0 : _reader.Read(buffer.Slice(0, requested));
        _crc = OfficeCrc32.Append(_crc, buffer.Slice(0, read));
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
        if (!_validates && !ReferenceEquals(_reader, _compressed)) {
            _compressed.Position = 0;
            bool exact = _compressed is MemoryStream memory && memory.TryGetBuffer(out ArraySegment<byte> segment)
                ? OfficeDeflateStreamValidator.TryValidateExact(segment.Array!, segment.Offset, segment.Count, _length)
                : OfficeDeflateStreamValidator.TryValidateExact(_compressed, _length);
            if (!exact) throw new InvalidDataException("A package member has invalid or incomplete Deflate framing.");
        }
        if (OfficeCrc32.Complete(_crc) != _expectedCrc) throw new InvalidDataException("A package member does not match its ZIP checksum.");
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
