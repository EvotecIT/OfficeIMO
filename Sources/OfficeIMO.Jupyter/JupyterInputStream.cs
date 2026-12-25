using System.Runtime.InteropServices;
using System.Text;

namespace OfficeIMO.Jupyter;

// Lets the JSON parser own the single retained stream buffer. The wrapper never owns the caller's stream.
internal sealed class JupyterInputStream : Stream {
    private readonly Stream _source;
    private readonly long _limit;
    private readonly CancellationToken _cancellationToken;
    private long _remaining;
    // The JSON parser accepts invalid UTF-8 inside a string and fails only when the string is read.
    private static readonly UTF8Encoding StrictUtf8 = new(false, throwOnInvalidBytes: true);
    private readonly Decoder _decoder = StrictUtf8.GetDecoder();
    private readonly char[] _decoded = new char[2050];

    internal JupyterInputStream(Stream source, long limit, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        if (!source.CanRead) throw new ArgumentException("The notebook source must be readable.", nameof(source));
        cancellationToken.ThrowIfCancellationRequested();
        if (source.CanSeek && source.Length - source.Position > limit) throw InputLimit(limit);
        _source = source;
        _limit = limit;
        _remaining = limit;
        _cancellationToken = cancellationToken;
    }

    public override bool CanRead => true;
    public override bool CanSeek => false;
    public override bool CanWrite => false;
    public override long Length => throw new NotSupportedException();
    public override long Position {
        get => throw new NotSupportedException();
        set => throw new NotSupportedException();
    }

    public override int Read(byte[] buffer, int offset, int count) {
        _cancellationToken.ThrowIfCancellationRequested();
        int read = RecordRead(_source.Read(buffer, offset, ReadCount(count)));
        CheckText(buffer, offset, read);
        return read;
    }

    public override async Task<int> ReadAsync(byte[] buffer, int offset, int count, CancellationToken cancellationToken) {
        _cancellationToken.ThrowIfCancellationRequested();
        int read = RecordRead(await _source.ReadAsync(buffer, offset, ReadCount(count), cancellationToken).ConfigureAwait(false));
        CheckText(buffer, offset, read);
        return read;
    }

#if NET8_0_OR_GREATER
    public override int Read(Span<byte> buffer) {
        _cancellationToken.ThrowIfCancellationRequested();
        int read = RecordRead(_source.Read(buffer.Slice(0, ReadCount(buffer.Length))));
        CheckText(buffer.Slice(0, read));
        return read;
    }

    public override async ValueTask<int> ReadAsync(Memory<byte> buffer, CancellationToken cancellationToken = default) {
        _cancellationToken.ThrowIfCancellationRequested();
        int read = RecordRead(await _source.ReadAsync(buffer.Slice(0, ReadCount(buffer.Length)), cancellationToken).ConfigureAwait(false));
        CheckText(buffer.Span.Slice(0, read));
        return read;
    }
#endif

    public override void Flush() => throw new NotSupportedException();
    public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
    public override void SetLength(long value) => throw new NotSupportedException();
    public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();

    internal static OfficeLimitExceededException InputLimit(long limit) =>
        new(OfficeLimitOwners.Jupyter, nameof(JupyterLoadOptions.MaxInputBytes), limit,
            message: $"Notebook input exceeds the configured MaxInputBytes limit of {limit.ToString(CultureInfo.InvariantCulture)} bytes.");

    internal static void CheckText(ReadOnlyMemory<byte> bytes) {
        if (!MemoryMarshal.TryGetArray(bytes, out ArraySegment<byte> segment)) segment = new ArraySegment<byte>(bytes.ToArray());
        try {
            _ = StrictUtf8.GetCharCount(segment.Array!, segment.Offset, segment.Count);
        } catch (DecoderFallbackException error) {
            throw InvalidText(error);
        }
    }

    private static InvalidDataException InvalidText(Exception error) => new("Notebook input is not valid UTF-8 JSON.", error);

    private void CheckText(byte[] buffer, int offset, int count) {
        try {
            for (int end = offset + count; offset < end; offset += 2048) {
                _decoder.GetChars(buffer, offset, Math.Min(2048, end - offset), _decoded, 0, flush: false);
            }
        } catch (DecoderFallbackException error) {
            throw InvalidText(error);
        }
    }

#if NET8_0_OR_GREATER
    private void CheckText(ReadOnlySpan<byte> bytes) {
        try {
            for (; !bytes.IsEmpty; bytes = bytes.Slice(Math.Min(2048, bytes.Length))) {
                _decoder.GetChars(bytes.Slice(0, Math.Min(2048, bytes.Length)), _decoded, flush: false);
            }
        } catch (DecoderFallbackException error) {
            throw InvalidText(error);
        }
    }
#endif

    private int ReadCount(int requested) => _remaining < requested ? (int)_remaining + 1 : requested;

    private int RecordRead(int read) {
        _remaining -= read;
        if (_remaining < 0) throw InputLimit(_limit);
        return read;
    }
}
