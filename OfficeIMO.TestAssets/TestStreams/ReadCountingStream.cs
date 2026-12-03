namespace OfficeIMO.Tests;

/// <summary>A read-only, seekable stream over a byte array that counts the bytes read from it.</summary>
internal sealed class ReadCountingStream : Stream {
    private readonly MemoryStream _inner;

    public ReadCountingStream(byte[] bytes) {
        _inner = new MemoryStream(bytes, writable: false);
    }

    /// <summary>The total number of bytes returned by reads so far.</summary>
    public long BytesRead { get; private set; }

    public override bool CanRead => _inner.CanRead;
    public override bool CanSeek => _inner.CanSeek;
    public override bool CanWrite => false;
    public override long Length => _inner.Length;
    public override long Position {
        get => _inner.Position;
        set => _inner.Position = value;
    }

    public override void Flush() { }

    public override int Read(byte[] buffer, int offset, int count) {
        int read = _inner.Read(buffer, offset, count);
        BytesRead += read;
        return read;
    }

    public override int ReadByte() {
        int value = _inner.ReadByte();
        if (value >= 0) BytesRead++;
        return value;
    }

    public override long Seek(long offset, SeekOrigin origin) => _inner.Seek(offset, origin);
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing) _inner.Dispose();
        base.Dispose(disposing);
    }
}
