namespace OfficeIMO.Project;

/// <summary>A stored custom-field value or outline-code selection.</summary>
/// <remarks><see cref="ProjectDocument.GetCustomFieldValue"/> resolves lookup selections to text.</remarks>
public sealed class ProjectCustomFieldValue : ProjectObject {
    internal ProjectCustomFieldValue(ProjectDocument document) : base(document) {
    }

    private string? _fieldId;
    /// <summary>Field ID of the <see cref="ProjectCustomFieldDefinition"/> this value belongs to.</summary>
    public string? FieldId { get => _fieldId; set => Set(ref _fieldId, value); }

    private string? _value;
    /// <summary>Stored text, in the form the field's data type uses. Outline-code selections store no text.</summary>
    public string? Value { get => _value; set => Set(ref _value, value, Owner is not ProjectTask || !ProjectCustomFieldIdentity.IsTaskText(FieldId)); }

    private string? _valueId;
    /// <summary>ID of the selected lookup entry.</summary>
    public string? ValueId { get => _valueId; set => Set(ref _valueId, value); }

    private Guid? _valueGuid;
    /// <summary>GUID of the selected lookup entry.</summary>
    public Guid? ValueGuid { get => _valueGuid; set => Set(ref _valueGuid, value); }

    private ProjectDurationFormat? _durationFormat;
    /// <summary>Display format of a duration value.</summary>
    public ProjectDurationFormat? DurationFormat { get => _durationFormat; set => Set(ref _durationFormat, value); }
}
