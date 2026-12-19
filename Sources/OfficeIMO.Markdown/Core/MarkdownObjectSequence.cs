namespace OfficeIMO.Markdown;

/// <summary>
/// Append-only object list. Items are written to a buffer shared by the recordings of a thread and
/// moved to arrays of their exact size, so a kept recording holds no spare room.
/// </summary>
internal sealed class MarkdownObjectSequence {
    // Objects are stored in a struct so writing one into a chunk needs no array type check:
    // MarkdownObject is not sealed, so a MarkdownObject[] store checks the element's type every time.
    internal struct Slot {
        internal MarkdownObject Value;
    }

    private const int FirstBufferSize = 64;
    private const int ChunkSize = 4096;

    [ThreadStatic] private static Slot[]? t_buffer;

    private readonly List<Slot[]> _chunks = new();
    private Slot[] _buffer = Array.Empty<Slot>();
    private int _bufferCount;
    private int _completedCount;

    internal int Count => _completedCount + _bufferCount;

    internal void Add(MarkdownObject item) {
        if (_bufferCount == _buffer.Length) {
            GrowBuffer();
        }

        _buffer[_bufferCount++].Value = item;
    }

    internal void AddRange(Slot[] items, int count) {
        for (int i = 0; i < count; i++) {
            Add(items[i].Value);
        }
    }

    private void GrowBuffer() {
        if (_buffer.Length == 0) {
            _buffer = t_buffer ?? new Slot[FirstBufferSize];
            t_buffer = null;
        } else if (_buffer.Length < ChunkSize) {
            Array.Resize(ref _buffer, _buffer.Length * 2);
        } else {
            MoveBufferToChunk();
        }
    }

    private void MoveBufferToChunk() {
        if (_bufferCount == 0) {
            return;
        }

        var chunk = new Slot[_bufferCount];
        Array.Copy(_buffer, chunk, _bufferCount);
        _chunks.Add(chunk);
        _completedCount += _bufferCount;
        _bufferCount = 0;
    }

    /// <summary>Ends a recording: stores what the buffer holds and gives the buffer back to the thread.</summary>
    internal void Complete() {
        int used = _completedCount > 0 ? _buffer.Length : _bufferCount;
        MoveBufferToChunk();
        if (_buffer.Length == 0) {
            return;
        }

        Array.Clear(_buffer, 0, used);
        t_buffer = _buffer;
        _buffer = Array.Empty<Slot>();
    }

    internal MarkdownObject[] ToArray() {
        var items = new MarkdownObject[Count];
        int index = 0;
        foreach (MarkdownObject item in this) {
            items[index++] = item;
        }

        return items;
    }

    /// <summary>Visits the items in the order they were added.</summary>
    public Enumerator GetEnumerator() => new(this);

    // Items must not be added while an enumeration is running.
    public struct Enumerator {
        private readonly MarkdownObjectSequence _sequence;
        private int _chunk;
        private Slot[] _items;
        private int _length;
        private int _index;

        internal Enumerator(MarkdownObjectSequence sequence) {
            _sequence = sequence;
            _chunk = -1;
            _items = Array.Empty<Slot>();
            _length = 0;
            _index = -1;
        }

        public MarkdownObject Current => _items[_index].Value;

        public bool MoveNext() {
            if (++_index < _length) {
                return true;
            }

            var chunks = _sequence._chunks;
            while (++_chunk <= chunks.Count) {
                bool isBuffer = _chunk == chunks.Count;
                _items = isBuffer ? _sequence._buffer : chunks[_chunk];
                _length = isBuffer ? _sequence._bufferCount : _items.Length;
                _index = 0;
                if (_length > 0) {
                    return true;
                }
            }

            _length = 0;
            return false;
        }
    }
}
