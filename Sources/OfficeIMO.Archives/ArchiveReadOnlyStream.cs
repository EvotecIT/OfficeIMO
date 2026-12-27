namespace OfficeIMO.Archives;

/// <summary>A read-only view of a stream, which it owns unless told to leave it open.</summary>
internal class ArchiveReadOnlyStream(Stream inner, bool leaveOpen = false) : Stream {
    public override bool CanRead => inner.CanRead;
    public override bool CanSeek => inner.CanSeek;
    public override bool CanWrite => false;
    public override long Length => inner.Length;
    public override long Position { get => inner.Position; set => inner.Position = value; }
    public override void Flush() { }

    public override int Read(byte[] buffer, int offset, int count) {
        int read = inner.Read(buffer, offset, count);
        OnRead(read);
        return read;
    }

    public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        int read = await inner.ReadAsync(buffer, offset, count, cancellationToken).ConfigureAwait(false);
        OnRead(read);
        return read;
    }

    /// <summary>Called with the number of bytes each read returned.</summary>
    protected virtual void OnRead(int count) { }

    public override long Seek(long offset, SeekOrigin origin) => inner.Seek(offset, origin);
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    protected override void Dispose(bool disposing) {
        if (disposing && !leaveOpen) inner.Dispose();
        base.Dispose(disposing);
    }
}
