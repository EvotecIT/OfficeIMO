namespace OfficeIMO.Reporting;

// ReadOnlyCollection exposes the wrapped array or list through ICollection.SyncRoot.
// Keep public definition metadata isolated from both callers and the source collection.
internal sealed class ReportReadOnlyList<T>(IEnumerable<T> items) : IReadOnlyList<T> {
    private readonly T[] _items = items.ToArray();

    public int Count => _items.Length;
    public T this[int index] => _items[index];
    public IEnumerator<T> GetEnumerator() => ((IEnumerable<T>)_items).GetEnumerator();
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}
