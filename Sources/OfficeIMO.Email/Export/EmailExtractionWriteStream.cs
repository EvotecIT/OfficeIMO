using OfficeIMO.Core.Internal;
using System.Security.Cryptography;

namespace OfficeIMO.Email;

/// <summary>Observes serialized bytes and cancellation without taking ownership of the destination.</summary>
internal sealed class EmailExtractionWriteStream : OfficeForwardWriteStream {
    private readonly Stream _output;
    private readonly CancellationToken _cancellation;
    private readonly Action<int> _written;
    private readonly IncrementalHash _hash;

    internal EmailExtractionWriteStream(Stream output, CancellationToken cancellation, Action<int> written, IncrementalHash hash) {
        _output = output; _cancellation = cancellation; _written = written; _hash = hash;
    }
    public override void Flush() { _cancellation.ThrowIfCancellationRequested(); _output.Flush(); }
    public override void Write(byte[] buffer, int offset, int count) {
        _cancellation.ThrowIfCancellationRequested();
        _output.Write(buffer, offset, count);
        _written(count);
        _hash.AppendData(buffer, offset, count);
    }
}
