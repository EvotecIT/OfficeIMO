using System.Collections;

namespace OfficeIMO.Pdf;

/// <summary>
/// An append-only list stored in fixed-size chunks. Adding never copies the items already added, and no chunk
/// is large enough for the large object heap, which matters for big structs such as visual primitives.
/// </summary>
internal sealed class PdfChunkedList<T> : IReadOnlyList<T> {
    private const int ChunkShift = 6;
    private const int ChunkSize = 1 << ChunkShift;
    private const int ChunkMask = ChunkSize - 1;
    private T[][] _chunks = Array.Empty<T[]>();
    private int _count;

    public int Count => _count;

    public T this[int index] {
        get {
            if ((uint)index >= (uint)_count) throw new ArgumentOutOfRangeException(nameof(index));
            return _chunks[index >> ChunkShift][index & ChunkMask];
        }
    }

    public void Add(T item) {
        int chunk = _count >> ChunkShift;
        if (chunk == _chunks.Length) Array.Resize(ref _chunks, Math.Max(4, _chunks.Length * 2));
        T[] items = _chunks[chunk] ??= new T[ChunkSize];
        items[_count & ChunkMask] = item;
        _count++;
    }

    public IEnumerator<T> GetEnumerator() {
        for (int index = 0; index < _count; index++) {
            yield return _chunks[index >> ChunkShift][index & ChunkMask];
        }
    }

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}
