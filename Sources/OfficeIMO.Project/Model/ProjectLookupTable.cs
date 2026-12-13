namespace OfficeIMO.Project;

/// <summary>The values a custom field or outline code offers. Outline codes nest entries and describe each level with a mask.</summary>
/// <remarks>Tables in <see cref="ProjectDocument.LookupTables"/> can serve several fields. Older files keep a flat list inside one field;
/// <see cref="ProjectCustomFieldDefinition.LookupTable"/> returns that list as a table without masks, nesting or an identity of its own.</remarks>
public sealed class ProjectLookupTable : ProjectObject {
    private readonly ProjectCustomFieldDefinition? _inlineField;
    internal ProjectLookupTable(ProjectDocument document, ProjectCustomFieldDefinition? inlineField = null) : base(document) {
        _inlineField = inlineField;
        Masks = new ProjectCollection<ProjectLookupMask>(document, () => { RequireShared(); return new ProjectLookupMask(document); }, owner: this);
        Values = new ProjectCollection<ProjectLookupValue>(document, () => new ProjectLookupValue(document, this), owner: this);
        Owner = inlineField;
    }
    internal bool IsInline => _inlineField != null;
    internal void RequireShared() {
        if (IsInline) throw new InvalidOperationException("This list is stored inside its field and holds only values. Add a table to LookupTables for masks, nesting or sharing.");
    }

    /// <summary>The field this table names through <see cref="FieldId"/>, or the field that stores the list. Null when fields refer to the table instead.</summary>
    /// <remarks>Project 2003 files name the outline-code field only here. For those files the result is a read-only description that
    /// <see cref="ProjectDocument.GetCustomFieldValue"/> and SetCustomFieldValue accept.</remarks>
    public ProjectCustomFieldDefinition? Field => _inlineField ?? (FieldId == null ? null :
        Document.CustomFields.FirstOrDefault(f => ProjectCustomFieldIdentity.SameId(f.FieldId, FieldId)) ?? new ProjectCustomFieldDefinition(this));

    /// <summary>Level rules, in order.</summary>
    public ProjectCollection<ProjectLookupMask> Masks { get; }
    /// <summary>Entries, in display order.</summary>
    public ProjectCollection<ProjectLookupValue> Values { get; }

    /// <summary>Appends a root text entry to a flat table and assigns its next ID. Entries in shared tables also get a new GUID.</summary>
    public ProjectLookupValue AddTextValue(string value, string? description = null) {
        if (value == null) throw new ArgumentNullException(nameof(value));
        if (string.IsNullOrWhiteSpace(value) || value.Any(char.IsControl))
            throw new ArgumentException("Supply a nonempty single-line lookup label.", nameof(value));
        if (description != null && (description.Length == 0 || description.Any(char.IsControl)))
            throw new ArgumentException("Supply a nonempty single-line description or omit it.", nameof(description));
        if (!IsInline && (Masks.Count != 1 || Masks[0].Level != 1 || Masks[0].Type != ProjectLookupMaskType.Characters || Masks[0].Length != 0))
            throw new InvalidOperationException("The table must have one variable-length text mask.");
        int last = 0;
        string label = value.Trim();
        foreach (var existing in Values) {
            if (!IsInline && existing.Type != ProjectLookupValueType.Text || existing.ParentId is not (null or 0) || existing.Id is not int id || id <= 0)
                throw new InvalidOperationException("The table must contain only root text entries with positive IDs.");
            if (string.Equals(label, existing.Value?.Trim(), StringComparison.OrdinalIgnoreCase))
                throw new ArgumentException("The table already contains this label.", nameof(value));
            last = Math.Max(last, id);
        }
        // Project's native lookup records use a document-wide value ID.
        if (!IsInline) foreach (var table in Document.LookupTables) {
            if (ReferenceEquals(table, this)) continue;
            foreach (var other in table.Values) last = Math.Max(last, other.Id ?? 0);
        }
        int next = checked(last + 1);
        var row = Values.Add();
        row.Id = next;
        if (!IsInline) {
            row.Guid = System.Guid.NewGuid();
            row.ParentId = 0;
            row.Type = ProjectLookupValueType.Text;
        }
        row.Value = value;
        row.Description = description;
        return row;
    }

    private Guid? _guid;
    /// <summary>Identity that custom fields use to refer to this table.</summary>
    public Guid? Guid { get => _guid; set { RequireShared(); Set(ref _guid, value); } }
    private string? _fieldId;
    /// <summary>Field ID stored on the table itself, as written by Project 2003.</summary>
    public string? FieldId { get => _fieldId; set { RequireShared(); Set(ref _fieldId, value); } }
    private string? _fieldName;
    /// <summary>Field name stored on the table itself, as written by Project 2003.</summary>
    public string? FieldName { get => _fieldName; set { RequireShared(); Set(ref _fieldName, value); } }
    private string? _alias;
    /// <summary>Display name of the table.</summary>
    public string? Alias { get => _alias; set { RequireShared(); Set(ref _alias, value); } }
    private bool? _leafOnly;
    /// <summary>Whether only entries without children can be selected.</summary>
    public bool? LeafOnly { get => _leafOnly; set { RequireShared(); Set(ref _leafOnly, value); } }
    private bool? _allLevelsRequired;
    /// <summary>Whether a selected entry must reach the last mask level.</summary>
    public bool? AllLevelsRequired { get => _allLevelsRequired; set { RequireShared(); Set(ref _allLevelsRequired, value); } }
    private bool? _onlyTableValuesAllowed;
    /// <summary>Whether fields accept only entries from this table.</summary>
    public bool? OnlyTableValuesAllowed {
        get => _inlineField != null ? _inlineField.RestrictValues : _onlyTableValuesAllowed;
        set { if (_inlineField != null) _inlineField.RestrictValues = value; else Set(ref _onlyTableValuesAllowed, value); }
    }
}
