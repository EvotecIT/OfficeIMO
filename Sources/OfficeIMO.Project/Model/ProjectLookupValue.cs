namespace OfficeIMO.Project;

/// <summary>One entry of a lookup table. In a hierarchical table it holds a single level of the value.</summary>
public sealed class ProjectLookupValue : ProjectObject {
    internal ProjectLookupValue(ProjectDocument document, ProjectLookupTable table) : base(document) { Table = table; }
    internal ProjectLookupTable Table { get; }

    private int? _id;
    /// <summary>Identity within the lookup table, referenced by assigned values.</summary>
    public int? Id { get => _id; set => Set(ref _id, value); }
    private Guid? _guid;
    /// <summary>Optional GUID referenced by assigned values together with <see cref="Id"/>.</summary>
    public Guid? Guid { get => _guid; set => Set(ref _guid, value); }
    private int? _parentId;
    /// <summary>Parent entry; zero or null denotes a root entry.</summary>
    public int? ParentId { get => _parentId; set { if (value.HasValue) Table.RequireShared(); Set(ref _parentId, value); } }
    private ProjectLookupValueType? _type;
    /// <summary>Data type of <see cref="Value"/>.</summary>
    public ProjectLookupValueType? Type { get => _type; set { if (value.HasValue) Table.RequireShared(); Set(ref _type, value); } }
    private string? _value;
    /// <summary>Text of this entry, without its ancestors.</summary>
    public string? Value { get => _value; set => Set(ref _value, value); }
    private string? _description;
    /// <summary>Optional description shown beside the value.</summary>
    public string? Description { get => _description; set => Set(ref _description, value); }
}
