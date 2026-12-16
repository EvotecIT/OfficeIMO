using System.Collections;

namespace OfficeIMO;

/// <summary>
/// The custom document properties of a Word, Excel or PowerPoint file, by name. Changes apply to the document
/// they came from.
/// </summary>
public sealed class OfficeCustomPropertyCollection : IReadOnlyCollection<KeyValuePair<string, OfficeCustomProperty>> {
    private readonly IOfficeCustomPropertyStore _store;

    internal OfficeCustomPropertyCollection(IOfficeCustomPropertyStore store) {
        _store = store ?? throw new ArgumentNullException(nameof(store));
    }

    /// <summary>Gets the property with the given name.</summary>
    /// <param name="name">The property name.</param>
    /// <exception cref="KeyNotFoundException">The document has no property with that name.</exception>
    public OfficeCustomProperty this[string name] =>
        TryGetValue(name, out OfficeCustomProperty? value) ? value! : throw new KeyNotFoundException("The document has no custom property '" + name + "'.");

    /// <summary>Gets the number of custom properties.</summary>
    public int Count => _store.Count;

    /// <summary>Adds the property, or replaces the value of an existing property with the same name.</summary>
    /// <param name="name">The property name.</param>
    /// <param name="value">The value.</param>
    public void Set(string name, OfficeCustomProperty value) {
        ArgumentException.ThrowIfNullOrWhiteSpace(name);
        ArgumentNullException.ThrowIfNull(value);
        _store.Set(name, value);
    }

    /// <summary>Removes the property with the given name.</summary>
    /// <param name="name">The property name.</param>
    /// <returns><see langword="true"/> when a property was removed.</returns>
    public bool Remove(string name) {
        ArgumentNullException.ThrowIfNull(name);
        return _store.Remove(name);
    }

    /// <summary>Gets the property with the given name, when there is one.</summary>
    /// <param name="name">The property name.</param>
    /// <param name="value">The property, or <see langword="null"/> when there is none.</param>
    /// <returns><see langword="true"/> when the property exists.</returns>
    public bool TryGetValue(string name,
#if NETCOREAPP3_0_OR_GREATER
        [System.Diagnostics.CodeAnalysis.NotNullWhen(true)]
#endif
        out OfficeCustomProperty? value) {
        ArgumentNullException.ThrowIfNull(name);
        return _store.TryGetValue(name, out value);
    }

    /// <summary>Returns whether a property with the given name exists.</summary>
    /// <param name="name">The property name.</param>
    /// <returns><see langword="true"/> when the property exists.</returns>
    public bool ContainsKey(string name) => TryGetValue(name, out _);

    /// <summary>Returns the properties by name, in document order.</summary>
    /// <returns>An enumerator over a snapshot of the properties.</returns>
    public IEnumerator<KeyValuePair<string, OfficeCustomProperty>> GetEnumerator() => _store.Snapshot().GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();
}

/// <summary>Reads and writes a format's custom properties for <see cref="OfficeCustomPropertyCollection"/>.</summary>
internal interface IOfficeCustomPropertyStore {
    int Count { get; }
    bool TryGetValue(string name, out OfficeCustomProperty? value);
    void Set(string name, OfficeCustomProperty value);
    bool Remove(string name);
    IReadOnlyList<KeyValuePair<string, OfficeCustomProperty>> Snapshot();
}
