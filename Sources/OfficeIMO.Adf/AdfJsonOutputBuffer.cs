using System.Buffers;
using System.Text;

namespace OfficeIMO.Adf;

/// <summary>Collects a JSON writer's UTF-8 output and stops it before the output grows beyond the operation budget.</summary>
internal sealed class AdfJsonOutputBuffer : IBufferWriter<byte>, IDisposable {
    private readonly AdfProcessingOptions _options;
    private byte[] _buffer = ArrayPool<byte>.Shared.Rent(4096);
    private int _length;

    internal AdfJsonOutputBuffer(AdfProcessingOptions options) => _options = options;

    public void Advance(int count) {
        _options.CancellationToken.ThrowIfCancellationRequested();
        if ((long)_length + count > _options.MaxOutputBytes) throw new OfficeLimitExceededException(OfficeLimitOwners.Output, "MaxOutputBytes", _options.MaxOutputBytes, message: "ADF operation exceeded MaxOutputBytes.");
        _length += count;
    }

    public Memory<byte> GetMemory(int sizeHint = 0) {
        Reserve(sizeHint);
        return _buffer.AsMemory(_length);
    }

    public Span<byte> GetSpan(int sizeHint = 0) {
        Reserve(sizeHint);
        return _buffer.AsSpan(_length);
    }

    internal string GetText() => Encoding.UTF8.GetString(_buffer, 0, _length);

    public void Dispose() {
        byte[] buffer = _buffer;
        _buffer = Array.Empty<byte>();
        _length = 0;
        if (buffer.Length > 0) ArrayPool<byte>.Shared.Return(buffer);
    }

    private void Reserve(int sizeHint) {
        int required = checked(_length + Math.Max(sizeHint, 1));
        if (required <= _buffer.Length) return;
        byte[] larger = ArrayPool<byte>.Shared.Rent((int)Math.Min(Math.Max(required, (long)_buffer.Length * 2), int.MaxValue - 64));
        Buffer.BlockCopy(_buffer, 0, larger, 0, _length);
        ArrayPool<byte>.Shared.Return(_buffer);
        _buffer = larger;
    }
}
