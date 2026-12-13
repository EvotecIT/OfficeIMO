namespace OfficeIMO.Project;

/// <summary>Formatting rule for one level of a lookup table.</summary>
public sealed class ProjectLookupMask : ProjectObject {
    internal ProjectLookupMask(ProjectDocument document) : base(document) {
    }
    private int? _level;
    /// <summary>One-based level.</summary>
    public int? Level { get => _level; set => Set(ref _level, value); }
    private ProjectLookupMaskType? _type;
    /// <summary>Characters this level accepts.</summary>
    public ProjectLookupMaskType? Type { get => _type; set => Set(ref _type, value); }
    private int? _length;
    /// <summary>Required length; zero permits any positive length.</summary>
    public int? Length { get => _length; set => Set(ref _length, value); }
    private string? _separator;
    /// <summary>Text between this level and the next one.</summary>
    public string? Separator { get => _separator; set => Set(ref _separator, value); }
}
