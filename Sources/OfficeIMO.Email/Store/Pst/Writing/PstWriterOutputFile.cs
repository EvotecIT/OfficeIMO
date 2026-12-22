using System.Buffers;

namespace OfficeIMO.Email.Store;

/// <summary>
/// The PST being written. Blocks and pages are appended in ascending order through one buffer; the header and the
/// allocation maps are written over the space reserved for them at the end.
/// </summary>
internal sealed class PstWriterOutputFile : IDisposable {
    private const int BufferSize = 128 * 1024;
    private readonly FileStream _file;
    private byte[]? _buffer = ArrayPool<byte>.Shared.Rent(BufferSize);
    private long _bufferOffset;
    private int _bufferCount;
    private long _fileLength;

    internal PstWriterOutputFile(string path, bool resume) {
        try {
            _file = new FileStream(path, resume ? FileMode.Open : FileMode.CreateNew,
                FileAccess.ReadWrite, FileShare.Read, bufferSize: 1);
        } catch {
            ReturnBuffer();
            throw;
        }
        _bufferOffset = _fileLength = Length = _file.Length;
    }

    internal long Length { get; private set; }

    /// <summary>Changes the length. Bytes that are never written read as zero.</summary>
    internal void SetLength(long value) {
        if (value < _bufferOffset + _bufferCount) {
            _bufferCount = (int)Math.Max(0, value - _bufferOffset);
            _bufferOffset = Math.Min(_bufferOffset, value);
        }
        if (_fileLength > value) {
            _file.SetLength(value);
            _fileLength = value;
        }
        Length = value;
    }

    internal void Write(long offset, byte[] bytes, int count) {
        long end = checked(offset + count);
        long bufferEnd = _bufferOffset + _bufferCount;
        if (offset >= bufferEnd) {
            // A gap is filled with zeros, so it must not lie over bytes the file already has.
            if (end - _bufferOffset > BufferSize || offset > bufferEnd && bufferEnd < _fileLength) WriteBuffer();
            // An empty buffer starts at the write; the space before it stays unwritten.
            if (_bufferCount == 0) _bufferOffset = offset;
            int start = (int)(offset - _bufferOffset);
            Array.Clear(_buffer!, _bufferCount, start - _bufferCount);
            Buffer.BlockCopy(bytes, 0, _buffer!, start, count);
            _bufferCount = start + count;
        } else {
            WriteBuffer();
            WriteFile(offset, bytes, count);
        }
        Length = Math.Max(Length, end);
    }

    internal void Read(long offset, byte[] bytes) {
        WriteBuffer();
        _file.Position = offset;
        int total = 0;
        while (total < bytes.Length) {
            int read = _file.Read(bytes, total, bytes.Length - total);
            if (read == 0) throw new EndOfStreamException("The PST block payload is truncated.");
            total += read;
        }
    }

    /// <summary>Writes everything so far through to the disk.</summary>
    internal void FlushToDisk() {
        WriteBuffer();
        if (_fileLength < Length) {
            _file.SetLength(Length);
            _fileLength = Length;
        }
        _file.Flush(flushToDisk: true);
    }

    /// <summary>Closes the file. Anything after the last <see cref="FlushToDisk"/> is not needed, so it may be lost.</summary>
    public void Dispose() {
        _file.Dispose();
        ReturnBuffer();
    }

    private void WriteBuffer() {
        if (_bufferCount == 0) return;
        WriteFile(_bufferOffset, _buffer!, _bufferCount);
        _bufferOffset += _bufferCount;
        _bufferCount = 0;
    }

    private void WriteFile(long offset, byte[] bytes, int count) {
        _file.Position = offset;
        _file.Write(bytes, 0, count);
        _fileLength = Math.Max(_fileLength, offset + count);
    }

    private void ReturnBuffer() {
        if (_buffer != null) ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = null;
    }
}
