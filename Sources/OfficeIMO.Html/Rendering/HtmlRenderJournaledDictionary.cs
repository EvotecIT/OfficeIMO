namespace OfficeIMO.Html;

/// <summary>
/// A dictionary that can return to an earlier state. While it records, each change keeps the value it replaced, so a
/// checkpoint costs nothing and a rollback costs only the changes made since, however many entries the document has.
/// </summary>
internal sealed class HtmlRenderJournaledDictionary<TKey, TValue> where TKey : notnull {
    private readonly Dictionary<TKey, TValue> _entries = new();
    private readonly List<(TKey Key, bool Existed, TValue Previous)> _changes = new();
    private bool _recording;

    /// <summary>The number of recorded changes, which identifies the current state for <see cref="RollBack"/>.</summary>
    internal int Checkpoint => _changes.Count;

    internal TValue this[TKey key] {
        get => _entries[key];
        set {
            if (_recording) Record(key);
            _entries[key] = value;
        }
    }

    internal bool TryGetValue(TKey key, out TValue value) =>
        _entries.TryGetValue(key, out value!);

    internal bool ContainsKey(TKey key) => _entries.ContainsKey(key);

    internal void Remove(TKey key) {
        if (_recording && _entries.ContainsKey(key)) Record(key);
        _entries.Remove(key);
    }

    /// <summary>Drops every entry and stops recording.</summary>
    internal void Clear() {
        StopRecording();
        _entries.Clear();
    }

    internal void StartRecording() {
        _changes.Clear();
        _recording = true;
    }

    internal void StopRecording() {
        _changes.Clear();
        _recording = false;
    }

    /// <summary>Undoes the changes made after a checkpoint, latest first.</summary>
    internal void RollBack(int checkpoint) {
        for (int index = _changes.Count - 1; index >= checkpoint; index--) {
            (TKey key, bool existed, TValue previous) = _changes[index];
            if (existed) _entries[key] = previous;
            else _entries.Remove(key);
        }
        if (_changes.Count > checkpoint) _changes.RemoveRange(checkpoint, _changes.Count - checkpoint);
    }

    private void Record(TKey key) {
        bool existed = _entries.TryGetValue(key, out TValue? previous);
        _changes.Add((key, existed, previous!));
    }
}
