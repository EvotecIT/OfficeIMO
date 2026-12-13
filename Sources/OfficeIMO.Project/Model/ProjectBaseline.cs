namespace OfficeIMO.Project;

/// <summary>The plan of a task, resource or assignment as it was when the baseline was saved.</summary>
/// <remarks>A property is null when the file does not store it.</remarks>
public sealed class ProjectBaseline : ProjectObject {
    internal ProjectBaseline(ProjectDocument document) : base(document) {
        TimephasedData = new ProjectCollection<ProjectTimephasedValue>(document, () => new ProjectTimephasedValue(document), owner: this);
    }
    /// <summary>Compact source timephased intervals.</summary>
    public ProjectCollection<ProjectTimephasedValue> TimephasedData { get; }
    internal bool IsEmpty => Start == null && Finish == null && Duration == null && Work == null && Cost == null
        && FixedCost == null && PlannedValue == null && EarnedValue == null && TimephasedData.Count == 0;

    private int? _number;
    /// <summary>Baseline number from 0 to 10.</summary>
    public int? Number { get => _number; set => Set(ref _number, value); }

    private DateTime? _start;
    /// <summary>Start when the baseline was saved.</summary>
    public DateTime? Start { get => _start; set => Set(ref _start, value); }

    private DateTime? _finish;
    /// <summary>Finish when the baseline was saved.</summary>
    public DateTime? Finish { get => _finish; set => Set(ref _finish, value); }

    private ProjectDuration? _duration;
    /// <summary>Duration when the baseline was saved.</summary>
    public ProjectDuration? Duration { get => _duration; set => Set(ref _duration, value); }

    private ProjectWork? _work;
    /// <summary>Work when the baseline was saved.</summary>
    public ProjectWork? Work { get => _work; set => Set(ref _work, value); }

    private decimal? _cost;
    /// <summary>Cost when the baseline was saved.</summary>
    public decimal? Cost { get => _cost; set => Set(ref _cost, value); }

    private decimal? _fixedCost;
    /// <summary>Task baseline fixed cost. Not supported on resource or assignment baselines.</summary>
    public decimal? FixedCost { get => _fixedCost; set => Set(ref _fixedCost, value); }

    private decimal? _plannedValue;
    /// <summary>Budgeted cost of the work planned by the status date (BCWS).</summary>
    public decimal? PlannedValue { get => _plannedValue; set => Set(ref _plannedValue, value); }

    private decimal? _earnedValue;
    /// <summary>Budgeted cost of the work completed by the status date (BCWP).</summary>
    public decimal? EarnedValue { get => _earnedValue; set => Set(ref _earnedValue, value); }
}
