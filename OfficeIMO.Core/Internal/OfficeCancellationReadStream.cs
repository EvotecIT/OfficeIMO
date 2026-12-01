namespace OfficeIMO.Core.Internal;

/// <summary>Observes the operation token at each read without disposing the underlying stream.</summary>
internal sealed class OfficeCancellationReadStream : Stream {
    private readonly Stream _source;
    private readonly CancellationToken _token;
    internal OfficeCancellationReadStream(Stream source, CancellationToken token) { _source = source; _token = token; }
    public override bool CanRead => _source.CanRead;
    public override bool CanSeek => _source.CanSeek;
    public override bool CanWrite => false;
    public override long Length => _source.Length;
    public override long Position { get => _source.Position; set => _source.Position = value; }
    public override int Read(byte[] buffer, int offset, int count) {
        _token.ThrowIfCancellationRequested();
        int result = _source.Read(buffer, offset, count);
        _token.ThrowIfCancellationRequested();
        return result;
    }
    public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        _token.ThrowIfCancellationRequested();
        int result = await _source.ReadAsync(buffer, offset, count, _token).ConfigureAwait(false);
        _token.ThrowIfCancellationRequested();
        return result;
    }
    public override long Seek(long offset, SeekOrigin origin) => _source.Seek(offset, origin);
    public override void Flush() { }
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
}
