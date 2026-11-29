namespace OfficeIMO.Archives.SevenZip;

/// <summary>Receives completed output from a streaming LZMA decoder and enforces its output limit before any
/// history is grown for it.</summary>
internal abstract class LzmaOutputSink {
    internal long Written { get; private set; }

    /// <summary>Checks that <paramref name="total"/> decoded bytes stay within the limit.</summary>
    internal abstract void Admit(long total);

    /// <summary>The most decoded bytes the sink accepts in total.</summary>
    internal abstract long MaximumTotal { get; }

    internal void Write(byte[] buffer, int offset, int count) {
        Admit(Written + count);
        Consume(buffer, offset, count);
        Written += count;
    }

    /// <summary>True once the destination has refused a write, so the decoder's handling of malformed input leaves
    /// that exception as it was.</summary>
    internal bool DestinationFailed { get; private set; }

    protected abstract void Consume(byte[] buffer, int offset, int count);

    /// <summary>Publishes decoded bytes unless cancellation has arrived since they were filtered or hashed.</summary>
    protected void WriteDestination(Stream destination, byte[] buffer, int offset, int count, CancellationToken token) {
        token.ThrowIfCancellationRequested();
        try {
            destination.Write(buffer, offset, count);
        } catch {
            DestinationFailed = true;
            throw;
        }
    }
}
