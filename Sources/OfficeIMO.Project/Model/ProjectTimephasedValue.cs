namespace OfficeIMO.Project;

/// <summary>Work, cost or progress recorded for one span of time.</summary>
public sealed class ProjectTimephasedValue : ProjectObject {
    internal ProjectTimephasedValue(ProjectDocument document) : base(document) {
    }

    private ProjectTimephasedType? _type;
    /// <summary>What the interval records.</summary>
    public ProjectTimephasedType? Type { get => _type; set => Set(ref _type, value, true); }

    private int? _uid;
    /// <summary>UID of the task, resource or assignment the interval belongs to.</summary>
    public int? Uid { get => _uid; set => Set(ref _uid, value); }

    private DateTime? _start;
    /// <summary>Start of the interval, in project-local time.</summary>
    public DateTime? Start { get => _start; set => Set(ref _start, value, true); }

    private DateTime? _finish;
    /// <summary>End of the interval, in project-local time.</summary>
    public DateTime? Finish { get => _finish; set => Set(ref _finish, value, true); }

    private ProjectTimephasedUnit? _unit;
    /// <summary>Time scale Project used when it wrote the interval.</summary>
    public ProjectTimephasedUnit? Unit { get => _unit; set => Set(ref _unit, value, true); }

    private string? _value;
    /// <summary>Stored value: an ISO 8601 duration such as PT8H0M0S for work, a decimal for cost and percentages.</summary>
    public string? Value { get => _value; set => Set(ref _value, value, true); }
}
