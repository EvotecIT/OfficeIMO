namespace OfficeIMO;

/// <summary>Write-only collection that forwards each added diagnostic to a caller callback.</summary>
internal sealed class OfficeDiagnosticCallbackCollection : ICollection<OfficeDiagnostic> {
    private readonly Action<OfficeDiagnostic> _callback;
    private int _count;

    internal OfficeDiagnosticCallbackCollection(Action<OfficeDiagnostic> callback) => _callback = callback;

    public int Count => _count;
    public bool IsReadOnly => false;

    public void Add(OfficeDiagnostic item) {
        _callback(item);
        _count++;
    }

    public void Clear() => _count = 0;
    public bool Contains(OfficeDiagnostic item) => false;
    public void CopyTo(OfficeDiagnostic[] array, int arrayIndex) { }
    public bool Remove(OfficeDiagnostic item) => false;
    public IEnumerator<OfficeDiagnostic> GetEnumerator() { yield break; }
    System.Collections.IEnumerator System.Collections.IEnumerable.GetEnumerator() => GetEnumerator();
}
