namespace OfficeIMO.Core.Internal;

/// <summary>A seekable, owner-only temporary file with a limit on its written extent.</summary>
internal sealed class OfficeBoundedTemporaryStream : Stream {
    private readonly FileStream _file;
    private readonly long _maximumBytes;
    private readonly bool _isInput;

    internal OfficeBoundedTemporaryStream(long maximumBytes, bool isInput = false) {
        ArgumentOutOfRangeException.ThrowIfNegative(maximumBytes);
        _maximumBytes = maximumBytes;
        _isInput = isInput;
        _file = OfficeTemporaryFile.Create("officeimo-conversion-", ".tmp", FileOptions.Asynchronous, out _);
    }

    public override bool CanRead => _file.CanRead;
    public override bool CanSeek => _file.CanSeek;
    public override bool CanWrite => _file.CanWrite;
    public override long Length => _file.Length;
    public override long Position { get => _file.Position; set => _file.Position = value; }
    public override void Flush() => _file.Flush();
    public override Task FlushAsync(CancellationToken cancellationToken) => _file.FlushAsync(cancellationToken);
    public override int Read(byte[] buffer, int offset, int count) => _file.Read(buffer, offset, count);
    public override Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) =>
        _file.ReadAsync(buffer, offset, count, cancellationToken);
    public override long Seek(long offset, SeekOrigin origin) => _file.Seek(offset, origin);

    public override void SetLength(long value) {
        if (value > _maximumBytes) ThrowLimit();
        _file.SetLength(value);
    }

    public override void Write(byte[] buffer, int offset, int count) {
        if (_file.Position > _maximumBytes - count) ThrowLimit();
        _file.Write(buffer, offset, count);
    }

    public override Task WriteAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (_file.Position > _maximumBytes - count) ThrowLimit();
        return _file.WriteAsync(buffer, offset, count, cancellationToken);
    }

    private void ThrowLimit() {
        if (_isInput) throw new OfficeLimitExceededException(OfficeLimitOwners.Office, "MaxInputBytes", _maximumBytes, message: $"The input exceeds the configured input limit of {_maximumBytes} bytes.");
        throw OfficeOutputLimit.Create($"The artifact exceeds the configured output limit of {_maximumBytes} bytes.");
    }

    protected override void Dispose(bool disposing) {
        if (disposing) _file.Dispose();
        base.Dispose(disposing);
    }
}
