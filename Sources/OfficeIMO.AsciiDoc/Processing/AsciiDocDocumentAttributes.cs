namespace OfficeIMO.AsciiDoc;

/// <summary>Effective case-insensitive document attribute values.</summary>
public sealed class AsciiDocDocumentAttributes {
    private readonly AsciiDocAttributeMap _values;
    private readonly AsciiDocExpansionBudget? _budget;

    internal AsciiDocDocumentAttributes(Dictionary<string, string> values)
        : this(new AsciiDocAttributeMap(values)) { }

    internal AsciiDocDocumentAttributes(AsciiDocAttributeMap values, AsciiDocExpansionBudget? budget = null) {
        _values = values;
        _budget = budget;
    }

    /// <summary>Limits the text that references can add, shared by this snapshot and every one derived from it.</summary>
    internal AsciiDocExpansionBudget? Budget => _budget;

    internal AsciiDocDocumentAttributes WithExpansionBudget() => _budget != null ? this
        : new AsciiDocDocumentAttributes(_values, new AsciiDocExpansionBudget());

    /// <summary>The same values charged to a budget, or to none. A budget belongs to one operation, so snapshots that outlive it carry none.</summary>
    internal AsciiDocDocumentAttributes WithBudget(AsciiDocExpansionBudget? budget) => ReferenceEquals(budget, _budget) ? this
        : new AsciiDocDocumentAttributes(_values, budget);

    /// <summary>Creates an attribute snapshot from caller-supplied values.</summary>
    public static AsciiDocDocumentAttributes Create(IReadOnlyDictionary<string, string>? values = null) =>
        new AsciiDocDocumentAttributes(new AsciiDocAttributeMap(values));

    /// <summary>Applies an assignment or unset, optionally resolving value references against the preceding snapshot.</summary>
    public AsciiDocDocumentAttributes Apply(AsciiDocAttributeEntry entry, bool expandReferences = false) {
        ArgumentNullException.ThrowIfNull(entry);
        if (entry.IsUnset) return new AsciiDocDocumentAttributes(_values.Remove(entry.Name), _budget);
        string value = expandReferences ? AsciiDocAttributeSubstitutor.Substitute(entry.Value, this).Value : entry.Value;
        return new AsciiDocDocumentAttributes(_values.Set(entry.Name, value), _budget);
    }

    /// <summary>Number of set attributes.</summary>
    public int Count => _values.Count;

    /// <summary>Set attribute names and values.</summary>
    public IReadOnlyDictionary<string, string> Values => _values;

    /// <summary>Tests whether an attribute is set.</summary>
    public bool Contains(string name) {
        ArgumentNullException.ThrowIfNull(name);
        return _values.ContainsKey(name);
    }

    /// <summary>Gets an attribute value when set.</summary>
    public bool TryGetValue(string name, out string value) {
        ArgumentNullException.ThrowIfNull(name);
        return _values.TryGetValue(name, out value!);
    }

    /// <summary>Gets an attribute value or null.</summary>
    public string? GetValueOrDefault(string name) => TryGetValue(name, out string value) ? value : null;

}
