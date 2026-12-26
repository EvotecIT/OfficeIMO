using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

/// <summary>
/// Holds a message until it is complete, so a failed save does not touch the destination. Small messages stay in memory. A
/// larger one moves to a temporary file that is deleted when the buffer closes.
/// </summary>
internal sealed class EmailSaveBuffer : Stream {
    internal const int MaximumMemoryBytes = 1024 * 1024;
    private readonly FileOptions _fileOptions;
    private Stream _content = new MemoryStream();

    internal EmailSaveBuffer(bool isAsync = false) =>
        _fileOptions = FileOptions.SequentialScan | (isAsync ? FileOptions.Asynchronous : FileOptions.None);

    public override bool CanRead => _content.CanRead;
    public override bool CanSeek => _content.CanSeek;
    public override bool CanWrite => _content.CanWrite;
    public override long Length => _content.Length;
    public override long Position { get => _content.Position; set => _content.Position = value; }

    public override void Flush() => _content.Flush();
    public override Task FlushAsync(CancellationToken cancellationToken) => _content.FlushAsync(cancellationToken);
    public override int Read(byte[] buffer, int offset, int count) => _content.Read(buffer, offset, count);
    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
        _content.ReadAsync(buffer, offset, count, cancellationToken);
    public override long Seek(long offset, SeekOrigin origin) => _content.Seek(offset, origin);

    public override void SetLength(long value) {
        Reserve(value);
        _content.SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count) {
        Reserve(_content.Position + count);
        _content.Write(buffer, offset, count);
    }

    public override void WriteByte(byte value) {
        Reserve(_content.Position + 1);
        _content.WriteByte(value);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        Reserve(_content.Position + count);
        return _content.WriteAsync(buffer, offset, count, cancellationToken);
    }

    private void Reserve(long length) {
        if (length <= MaximumMemoryBytes || _content is not MemoryStream memory) return;
        FileStream file = OfficeTemporaryFile.Create("officeimo-email-write-", ".tmp", _fileOptions, out _);
        try {
            long position = memory.Position;
            memory.WriteTo(file);
            file.Position = position;
        } catch {
            file.Dispose();
            throw;
        }
        _content = file;
        memory.Dispose();
    }

    protected override void Dispose(bool disposing) {
        if (disposing) _content.Dispose();
        base.Dispose(disposing);
    }
}
