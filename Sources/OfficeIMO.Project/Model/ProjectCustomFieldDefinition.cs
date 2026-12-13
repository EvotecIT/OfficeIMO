namespace OfficeIMO.Project;

/// <summary>A custom field and its settings, identified by Project's numeric field ID.</summary>
public sealed class ProjectCustomFieldDefinition : ProjectObject {
    internal ProjectCustomFieldDefinition(ProjectDocument document) : base(document) {
        InlineLookup = new ProjectLookupTable(document, this);
    }
    // Describes a field that only its lookup table names. It is never part of the document, so it stays read-only.
    internal ProjectCustomFieldDefinition(ProjectLookupTable table) : this(table.Document) {
        NamedByTable = table;
        _fieldId = table.FieldId; _fieldName = table.FieldName; _alias = table.Alias;
        Attached = false;
    }
    internal ProjectLookupTable? NamedByTable { get; }
    internal ProjectLookupTable InlineLookup { get; private set; }

    /// <summary>The values this field offers, or null when it has none. Assign a table from <see cref="ProjectDocument.LookupTables"/>, or null to detach the field.</summary>
    /// <remarks>Files can refer to a missing table. <see cref="ProjectDocument.Validate"/> reports that and this property returns null.</remarks>
    public ProjectLookupTable? LookupTable {
        get => Document.FindLookupTable(this, out _);
        set {
            EnsureAttached();
            if (value == null) {
                using (Document.BeginUpdate()) {
                    LookupTableGuid = null;
                    // A malformed reference reads as null, so writing null would look unchanged and keep the old text.
                    if (Document.Source?.DiscardUnread(this, "Ltuid") == true) Document.Touch(false);
                    DropInlineLookup();
                    // Older files link the other way: the table names the field.
                    foreach (var table in Document.LookupTables)
                        if (FieldId != null && ProjectCustomFieldIdentity.SameId(table.FieldId, FieldId)) table.FieldId = null;
                }
                return;
            }
            if (ReferenceEquals(value, LookupTable)) return;
            CheckReference(value);
            if (value.IsInline) throw new ArgumentException("The list belongs to another field. Add a table to LookupTables to share it.", nameof(value));
            using (Document.BeginUpdate()) {
                if (!value.Guid.HasValue) value.Guid = System.Guid.NewGuid();
                LookupTableGuid = value.Guid;
                DropInlineLookup();
            }
        }
    }
    private void DropInlineLookup() {
        foreach (var entry in InlineLookup.Values.ToArray()) InlineLookup.Values.Remove(entry);
        // A list the caller still holds can no longer add values that this field would not offer.
        InlineLookup.Attached = false;
        InlineLookup = new ProjectLookupTable(Document, this);
    }

    private string? _fieldId;
    /// <summary>Project's numeric field ID, for example 188743731 for the task field Text1.</summary>
    public string? FieldId { get => _fieldId; set => Set(ref _fieldId, value); }

    private string? _fieldName;
    /// <summary>Built-in field name, for example Text1.</summary>
    public string? FieldName { get => _fieldName; set => Set(ref _fieldName, value); }

    private string? _alias;
    /// <summary>Name shown to users instead of the built-in name.</summary>
    public string? Alias { get => _alias; set => Set(ref _alias, value); }

    private ProjectCustomFieldType? _fieldType;
    /// <summary>Data type of the field.</summary>
    public ProjectCustomFieldType? FieldType { get => _fieldType; set => Set(ref _fieldType, value); }

    private string? _formula;
    /// <summary>Project formula that calculates the field.</summary>
    public string? Formula { get => _formula; set => Set(ref _formula, value, true); }

    private ProjectSummaryCalculation? _summaryCalculation;
    /// <summary>How summary tasks get their value.</summary>
    public ProjectSummaryCalculation? SummaryCalculation { get => _summaryCalculation; set => Set(ref _summaryCalculation, value, true); }

    private ProjectRollupType? _rollupType;
    /// <summary>How summary tasks combine their children when <see cref="SummaryCalculation"/> is <see cref="ProjectSummaryCalculation.Rollup"/>.</summary>
    public ProjectRollupType? RollupType { get => _rollupType; set => Set(ref _rollupType, value, true); }

    private Guid? _guid;
    /// <summary>GUID of the field.</summary>
    public Guid? Guid { get => _guid; set => Set(ref _guid, value); }

    private Guid? _lookupTableGuid;
    internal Guid? LookupTableGuid { get => _lookupTableGuid; set => Set(ref _lookupTableGuid, value); }

    private bool? _restrictValues;
    /// <summary>Whether the field accepts only the values it offers.</summary>
    public bool? RestrictValues { get => _restrictValues; set => Set(ref _restrictValues, value); }
}
