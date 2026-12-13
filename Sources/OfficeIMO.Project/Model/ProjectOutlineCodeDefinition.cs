namespace OfficeIMO.Project;

/// <summary>A hierarchical lookup table and masks used by one or more outline-code fields.</summary>
public sealed class ProjectOutlineCodeDefinition : ProjectObject {
    internal ProjectOutlineCodeDefinition(ProjectDocument document) : base(document) {
        Masks = new ProjectCollection<ProjectOutlineCodeMask>(document, () => new ProjectOutlineCodeMask(document), owner: this);
        Values = new ProjectCollection<ProjectOutlineCodeLookupValue>(document, () => new ProjectOutlineCodeLookupValue(document), owner: this);
    }
    /// <summary>Ordered masks belonging to this definition.</summary>
    public ProjectCollection<ProjectOutlineCodeMask> Masks { get; }
    /// <summary>Ordered values belonging to this definition.</summary>
    public ProjectCollection<ProjectOutlineCodeLookupValue> Values { get; }

    /// <summary>Appends a root entry to a flat text lookup table and assigns its next ID and a new GUID.</summary>
    public ProjectOutlineCodeLookupValue AddTextValue(string value, string? description = null) {
        if (value == null) throw new ArgumentNullException(nameof(value));
        if (string.IsNullOrWhiteSpace(value) || value.Any(char.IsControl))
            throw new ArgumentException("Supply a nonempty single-line lookup label.", nameof(value));
        if (description != null && (description.Length == 0 || description.Any(char.IsControl)))
            throw new ArgumentException("Supply a nonempty single-line description or omit it.", nameof(description));
        if (Masks.Count != 1 || Masks[0].Level != 1 || Masks[0].Type != 3 || Masks[0].Length != 0)
            throw new InvalidOperationException("The table must have one variable-length text mask.");
        int last = 0;
        string label = value.Trim();
        foreach (var existing in Values) {
            if (existing.Type != 21 || existing.ParentValueId is not (null or 0) || existing.ValueId is not int id || id <= 0)
                throw new InvalidOperationException("The table must contain only root text entries with positive IDs.");
            if (string.Equals(label, existing.Value?.Trim(), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("The table already contains this label.", nameof(value));
            last = Math.Max(last, id);
        }
        // Project's native lookup records use a document-wide value ID.
        foreach (var table in Document.OutlineCodes) {
            if (ReferenceEquals(table, this)) continue;
            foreach (var other in table.Values) last = Math.Max(last, other.ValueId ?? 0);
        }
        int next = checked(last + 1);
        var row = Values.Add();
        row.ValueId = next;
        row.Guid = System.Guid.NewGuid().ToString("D").ToUpperInvariant();
        row.ParentValueId = 0;
        row.Type = 21;
        row.Value = value;
        row.Description = description;
        return row;
    }

    private string? _guid;
    /// <summary>Lookup-table identity referenced by a custom field's LookupTableGuid.</summary>
    public string? Guid { get => _guid; set => Set(ref _guid, value); }
    private string? _fieldId;
    /// <summary>Optional legacy field identity.</summary>
    public string? FieldId { get => _fieldId; set => Set(ref _fieldId, value); }
    private string? _fieldName;
    /// <summary>Optional legacy field name.</summary>
    public string? FieldName { get => _fieldName; set => Set(ref _fieldName, value); }
    private string? _alias;
    /// <summary>Optional display alias.</summary>
    public string? Alias { get => _alias; set => Set(ref _alias, value); }
    private bool? _leafOnly;
    /// <summary>Whether selection is restricted to leaf values.</summary>
    public bool? LeafOnly { get => _leafOnly; set => Set(ref _leafOnly, value); }
    private bool? _allLevelsRequired;
    /// <summary>Whether selected values must contain every mask level.</summary>
    public bool? AllLevelsRequired { get => _allLevelsRequired; set => Set(ref _allLevelsRequired, value); }
    private bool? _onlyTableValuesAllowed;
    /// <summary>Whether free-text outline values are forbidden.</summary>
    public bool? OnlyTableValuesAllowed { get => _onlyTableValuesAllowed; set => Set(ref _onlyTableValuesAllowed, value); }
}
