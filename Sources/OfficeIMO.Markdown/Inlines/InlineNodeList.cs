namespace OfficeIMO.Markdown;

/// <summary>
/// The list <see cref="InlineSequence.Nodes"/> returns. It is a live, read-only view: changes made through
/// <see cref="InlineSequence"/> show through references callers already hold.
/// </summary>
internal sealed class InlineNodeList : IList<IMarkdownInline>, IReadOnlyList<IMarkdownInline> {
    private readonly InlineSequence _sequence;
    // Nodes after the first, kept here for the sequence once this list exists.
    internal IMarkdownInline[]? Rest;

    internal InlineNodeList(InlineSequence sequence) {
        _sequence = sequence;
    }

    public int Count => _sequence.NodeCount;

    public bool IsReadOnly => true;

    public IMarkdownInline this[int index] {
        get => _sequence.NodeAt(index);
        set => throw new NotSupportedException();
    }

    public int IndexOf(IMarkdownInline item) {
        int count = Count;
        for (int i = 0; i < count; i++) {
            if (EqualityComparer<IMarkdownInline>.Default.Equals(this[i], item)) {
                return i;
            }
        }

        return -1;
    }

    public bool Contains(IMarkdownInline item) => IndexOf(item) >= 0;

    public void CopyTo(IMarkdownInline[] array, int arrayIndex) {
        ArgumentNullException.ThrowIfNull(array);
        int count = Count;
        if (arrayIndex < 0 || array.Length - arrayIndex < count) {
            throw new ArgumentOutOfRangeException(nameof(arrayIndex));
        }

        for (int i = 0; i < count; i++) {
            array[arrayIndex + i] = this[i];
        }
    }

    public Enumerator GetEnumerator() => new Enumerator(this);

    IEnumerator<IMarkdownInline> IEnumerable<IMarkdownInline>.GetEnumerator() => GetEnumerator();

    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();

    void IList<IMarkdownInline>.Insert(int index, IMarkdownInline item) => throw new NotSupportedException();

    void IList<IMarkdownInline>.RemoveAt(int index) => throw new NotSupportedException();

    void ICollection<IMarkdownInline>.Add(IMarkdownInline item) => throw new NotSupportedException();

    void ICollection<IMarkdownInline>.Clear() => throw new NotSupportedException();

    bool ICollection<IMarkdownInline>.Remove(IMarkdownInline item) => throw new NotSupportedException();

    internal struct Enumerator : IEnumerator<IMarkdownInline> {
        private readonly InlineNodeList _list;
        private int _index;

        internal Enumerator(InlineNodeList list) {
            _list = list;
            _index = -1;
        }

        public IMarkdownInline Current => _list[_index];

        object System.Collections.IEnumerator.Current => Current;

        public bool MoveNext() => ++_index < _list.Count;

        public void Reset() => _index = -1;

        public void Dispose() {
        }
    }
}
