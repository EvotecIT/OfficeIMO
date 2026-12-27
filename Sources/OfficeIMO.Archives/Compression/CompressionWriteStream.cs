using OfficeIMO.Core.Internal;

namespace OfficeIMO.Archives.Compression;

/// <summary>Writes one compressed stream, which disposing completes. After a failure or <see cref="Abort"/> nothing more is
/// written, so incomplete data never ends like a complete stream.</summary>
internal abstract class CompressionWriteStream : OfficeForwardWriteStream {
    private readonly string _format;
    private readonly bool _leaveOpen;
    private bool _finished;
    private bool _faulted;
    private bool _disposed;

    protected CompressionWriteStream(string format, Stream destination, bool leaveOpen) {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("A writable destination stream is required.", nameof(destination));
        _format = format;
        Destination = destination;
        _leaveOpen = leaveOpen;
    }

    protected Stream Destination { get; }

    public sealed override bool CanWrite => !_disposed && !_finished && !_faulted;

    /// <summary>Flushes what is encoded. Block boundaries do not depend on when the caller writes or flushes.</summary>
    public sealed override void Flush() {
        EnsureWritable();
        try {
            FlushCore();
        } catch {
            Abort();
            throw;
        }
    }

    public sealed override void Write(byte[] buffer, int offset, int count) {
        EnsureWritable();
        ArgumentNullException.ThrowIfNull(buffer);
        if (offset < 0 || count < 0 || offset > buffer.Length - count) throw new ArgumentOutOfRangeException(nameof(count));
        try {
            WriteCore(buffer, offset, count);
        } catch {
            Abort();
            throw;
        }
    }

    /// <summary>Writes the end of the stream. Later calls do nothing.</summary>
    internal void Finish() {
        if (_finished) return;
        EnsureWritable();
        try {
            FinishCore();
            Destination.Flush();
            _finished = true;
            Release(completed: true);
        } catch {
            Abort();
            throw;
        }
    }

    /// <summary>Gives up: disposing neither encodes the data still held nor writes the end of the stream.</summary>
    internal void Abort() {
        _faulted = true;
        Release(completed: false);
    }

    protected sealed override void Dispose(bool disposing) {
        if (disposing && !_disposed) {
            try {
                if (!_faulted) Finish();
            } finally {
                _disposed = true;
                if (!_leaveOpen) Destination.Dispose();
            }
        }
        base.Dispose(disposing);
    }

    protected virtual void FlushCore() => Destination.Flush();

    protected abstract void WriteCore(byte[] buffer, int offset, int count);

    protected abstract void FinishCore();

    /// <summary>Lets go of the encoder, which can be used again when the stream was completed. Can be called twice.</summary>
    protected virtual void Release(bool completed) { }

    protected void EnsureWritable() {
        if (_disposed) throw new ObjectDisposedException(GetType().Name);
        if (_finished || _faulted) throw new InvalidOperationException("The " + _format + " writer has finished or failed.");
    }
}
