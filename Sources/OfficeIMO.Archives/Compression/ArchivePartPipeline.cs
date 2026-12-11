namespace OfficeIMO.Archives.Compression;

/// <summary>
/// Cuts written bytes into parts of a fixed size and encodes each one independently, on up to
/// <c>maxDegreeOfParallelism</c> threads, writing the encoded parts in input order. Part boundaries depend only on the
/// part size, so the output is the same for every thread count and every pattern of writes.
/// </summary>
/// <remarks>
/// At most one part per thread is in flight, and each thread keeps its own encoder state between parts. With one thread
/// every part is encoded on the calling thread.
/// </remarks>
internal sealed class ArchivePartPipeline<TEncoder> : IDisposable where TEncoder : class, IDisposable {
    /// <summary>Encodes <paramref name="count"/> bytes of <paramref name="input"/> into <paramref name="output"/> and
    /// returns a value the caller gets back with the part's output, such as its block sizes.</summary>
    internal delegate long PartEncoder(TEncoder encoder, byte[] input, int count, MemoryStream output, CancellationToken token);

    private readonly int _partSize;
    private readonly int _threads;
    private readonly Func<TEncoder> _createEncoder;
    private readonly PartEncoder _encode;
    private readonly Action<MemoryStream, byte[], int, long> _emit;
    private readonly CancellationToken _token;
    private readonly Queue<Slot> _running = new();
    private readonly Stack<Slot> _idle = new();
    private Slot? _filling;
    private bool _disposed;

    /// <param name="partSize">The number of input bytes in every part but the last.</param>
    /// <param name="maxDegreeOfParallelism">The number of parts encoded at once.</param>
    /// <param name="createEncoder">Creates the state one thread reuses for its parts.</param>
    /// <param name="encode">Encodes one part; it runs on a pool thread unless there is one thread.</param>
    /// <param name="emit">Receives each part's output, input, input length and result in input order, on the writing thread.</param>
    /// <param name="token">Cancels encoding.</param>
    internal ArchivePartPipeline(int partSize, int maxDegreeOfParallelism, Func<TEncoder> createEncoder, PartEncoder encode,
        Action<MemoryStream, byte[], int, long> emit, CancellationToken token) {
        _partSize = partSize;
        _threads = maxDegreeOfParallelism;
        _createEncoder = createEncoder;
        _encode = encode;
        _emit = emit;
        _token = token;
    }

    /// <summary>Adds bytes to the current part, starting the part's encoding once it is full.</summary>
    internal void Write(byte[] buffer, int offset, int count) {
        while (count > 0) {
            _token.ThrowIfCancellationRequested();
            Slot slot = _filling ??= Rent();
            int take = Math.Min(count, _partSize - slot.Count);
            Buffer.BlockCopy(buffer, offset, slot.Input, slot.Count, take);
            slot.Count += take;
            offset += take;
            count -= take;
            if (slot.Count == _partSize) Submit();
        }
    }

    /// <summary>Reads <paramref name="source"/> to its end straight into the part buffers.</summary>
    internal void WriteFrom(Stream source) {
        while (true) {
            _token.ThrowIfCancellationRequested();
            Slot slot = _filling ??= Rent();
            int read = source.Read(slot.Input, slot.Count, _partSize - slot.Count);
            _token.ThrowIfCancellationRequested();
            if (read == 0) return;
            slot.Count += read;
            if (slot.Count == _partSize) Submit();
        }
    }

    /// <summary>Encodes the last, partial part and writes every part still in flight.</summary>
    internal void Finish() {
        if (_filling is { Count: > 0 }) Submit();
        while (_running.Count > 0) Complete();
    }

    private Slot Rent() {
        if (_idle.Count > 0) return _idle.Pop();
        return new Slot(new byte[_partSize]);
    }

    private void Submit() {
        Slot slot = _filling!;
        _filling = null;
        if (_threads == 1) {
            slot.Encoder ??= _createEncoder();
            slot.Output.SetLength(0);
            slot.Result = _encode(slot.Encoder, slot.Input, slot.Count, slot.Output, _token);
            Emit(slot);
            return;
        }
        // Wait for the oldest part when every thread is busy, so memory stays bounded by the thread count.
        if (_running.Count == _threads) Complete();
        slot.Output.SetLength(0);
        slot.Work = Task.Run(() => {
            slot.Encoder ??= _createEncoder();
            slot.Result = _encode(slot.Encoder, slot.Input, slot.Count, slot.Output, _token);
        }, _token);
        _running.Enqueue(slot);
    }

    private void Complete() {
        Slot slot = _running.Dequeue();
        try {
            slot.Work!.GetAwaiter().GetResult();
        } catch {
            slot.Dispose();
            throw;
        }
        slot.Work = null;
        Emit(slot);
    }

    private void Emit(Slot slot) {
        _emit(slot.Output, slot.Input, slot.Count, slot.Result);
        slot.Count = 0;
        _idle.Push(slot);
    }

    /// <summary>Waits for parts still being encoded, so no thread touches the buffers afterwards, and releases the encoders.</summary>
    public void Dispose() {
        if (_disposed) return;
        _disposed = true;
        foreach (Slot slot in _running) {
            try { slot.Work?.Wait(); } catch (AggregateException) { } // The failure was reported, or the write was abandoned.
            slot.Dispose();
        }
        _running.Clear();
        foreach (Slot slot in _idle) slot.Dispose();
        _idle.Clear();
        _filling?.Dispose();
        _filling = null;
    }

    private sealed class Slot : IDisposable {
        internal Slot(byte[] input) => Input = input;

        internal byte[] Input { get; }
        internal MemoryStream Output { get; } = new();
        internal int Count { get; set; }
        internal long Result { get; set; }
        internal TEncoder? Encoder { get; set; }
        internal Task? Work { get; set; }

        public void Dispose() {
            Encoder?.Dispose();
            Encoder = null;
            Output.Dispose();
        }
    }
}
