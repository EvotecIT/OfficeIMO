namespace OfficeIMO.Project;

/// <summary>A task, or a summary task when it has children.</summary>
/// <remarks>A property is null when the file does not store it. Setting a value does not recalculate the project;
/// call <see cref="ProjectDocument.Recalculate"/> to update the schedule.</remarks>
public sealed partial class ProjectTask : ProjectNamedEntity, IProjectNoteOwner {
    internal ProjectTask(ProjectDocument document, int uid) : base(document, uid) {
        TimephasedData = new ProjectCollection<ProjectTimephasedValue>(document, () => new ProjectTimephasedValue(document), true, this);
        Baselines = new ProjectCollection<ProjectBaseline>(document, () => new ProjectBaseline(document), owner: this);
        CustomFields = new ProjectCollection<ProjectCustomFieldValue>(document, () => new ProjectCustomFieldValue(document), owner: this);
        OutlineCodes = new ProjectCollection<ProjectCustomFieldValue>(document, () => new ProjectCustomFieldValue(document), owner: this);
        Children = new ProjectTaskCollection(document, this);
    }
    /// <summary>Compact source timephased intervals.</summary>
    public ProjectCollection<ProjectTimephasedValue> TimephasedData { get; }
    /// <summary>Stored baseline snapshots.</summary>
    public ProjectCollection<ProjectBaseline> Baselines { get; }
    /// <summary>Custom values and lookup references.</summary>
    public ProjectCollection<ProjectCustomFieldValue> CustomFields { get; }
    /// <summary>Outline-code selections referencing hierarchical lookup values.</summary>
    public ProjectCollection<ProjectCustomFieldValue> OutlineCodes { get; }
    private ProjectCalendar? _calendar;
    /// <summary>Assigns the shared calendar reference; the referenced calendar itself is not edited.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetCalendar(ProjectCalendar? calendar) { Calendar = calendar; }
    /// <summary>Explicit calendar reference; null means no explicit calendar on this object.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectCalendar? Calendar { get => _calendar; set => SetCalendarReference(ref _calendar, value, ref SourceCalendarUid); }
    internal int? SourceCalendarUid;
    /// <summary>Immediate child tasks in outline order.</summary>
    public ProjectTaskCollection Children { get; }
    /// <summary>Parent summary, or null for a top-level task.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectTask? Parent { get; internal set; }
    /// <summary>True for a summary task, including an imported summary with no modeled children.</summary>
    public bool IsSummary => Children.Count != 0 || SourceSummary;
    /// <summary>Inserted schedule reference when decoded from the source. Its tasks remain external.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectSubprojectReference? Subproject { get; internal set; }
    internal bool SourceSummary { get; set; }
    internal int? SourceOutlineLevel { get; set; }
    /// <summary>Moves this task and its children, retaining identities and relationships.</summary>
    public void MoveTo(ProjectTask? parent, int? index = null) => Document.MoveTask(this, parent, index);

    private int? _displayId;
    private bool _generatedDisplayId;
    /// <summary>Display row identifier, separate from the stable UID.</summary>
    public int? DisplayId {
        get => _displayId;
        set {
            bool explicitChange = _generatedDisplayId && _displayId == value;
            Set(ref _displayId, value);
            if (explicitChange) Document.Touch(false);
            _generatedDisplayId = false;
        }
    }

    internal bool HasExplicitDisplayId => !_generatedDisplayId && DisplayId.HasValue;

    internal void AssignDisplayId(int id, bool overwrite) {
        if (!overwrite && HasExplicitDisplayId) return;
        Set(ref _displayId, (int?)id);
        _generatedDisplayId = true;
    }

    private string? _wbs;
    /// <summary>Work breakdown structure code, for example "1.2.3".</summary>
    public string? Wbs { get => _wbs; set => Set(ref _wbs, value); }

    private ProjectDuration? _duration;
    /// <summary>Planned length of the task.</summary>
    public ProjectDuration? Duration { get => _duration; set => Set(ref _duration, value, true); }

    private ProjectDuration? _actualDuration;
    /// <summary>Time already spent.</summary>
    public ProjectDuration? ActualDuration { get => _actualDuration; set => Set(ref _actualDuration, value, true); }

    private ProjectDuration? _remainingDuration;
    /// <summary>Time left until the task is finished.</summary>
    public ProjectDuration? RemainingDuration { get => _remainingDuration; set => Set(ref _remainingDuration, value, true); }

    private ProjectWork? _work;
    /// <summary>Total work across the task's assignments.</summary>
    public ProjectWork? Work { get => _work; set => Set(ref _work, value, true); }

    private ProjectWork? _actualWork;
    /// <summary>Work already done.</summary>
    public ProjectWork? ActualWork { get => _actualWork; set => Set(ref _actualWork, value, true); }

    private ProjectWork? _remainingWork;
    /// <summary>Work still to do.</summary>
    public ProjectWork? RemainingWork { get => _remainingWork; set => Set(ref _remainingWork, value, true); }

    private DateTime? _start;
    /// <summary>Planned start.</summary>
    public DateTime? Start { get => _start; set => Set(ref _start, value, true); }

    private DateTime? _finish;
    /// <summary>Planned finish.</summary>
    public DateTime? Finish { get => _finish; set => Set(ref _finish, value, true); }

    private DateTime? _actualStart;
    /// <summary>When the task really started.</summary>
    public DateTime? ActualStart { get => _actualStart; set => Set(ref _actualStart, value, true); }

    private DateTime? _actualFinish;
    /// <summary>When the task was completed. Null while it is still open.</summary>
    public DateTime? ActualFinish { get => _actualFinish; set => Set(ref _actualFinish, value, true); }

    private DateTime? _deadline;
    /// <summary>Date the task should be finished by. It is shown on the Gantt chart and does not move the task.</summary>
    public DateTime? Deadline { get => _deadline; set => Set(ref _deadline, value, true); }

    private DateTime? _constraintDate;
    /// <summary>Date used by ConstraintType, for example the earliest allowed start.</summary>
    public DateTime? ConstraintDate { get => _constraintDate; set => Set(ref _constraintDate, value, true); }

    private ProjectConstraintType? _constraintType;
    /// <summary>Rule that limits when the task can start or finish. ConstraintDate holds the date it needs.</summary>
    public ProjectConstraintType? ConstraintType { get => _constraintType; set => Set(ref _constraintType, value, true); }

    private ProjectTaskType? _type;
    /// <summary>What stays fixed when the assignments change: units, duration or work.</summary>
    public ProjectTaskType? Type { get => _type; set => Set(ref _type, value, true); }

    private bool? _isManual;
    /// <summary>True when the dates are entered by hand instead of calculated.</summary>
    public bool? IsManual { get => _isManual; set => Set(ref _isManual, value, true); }

    private bool? _isMilestone;
    /// <summary>True when the task is shown as a milestone.</summary>
    public bool? IsMilestone { get => _isMilestone; set => Set(ref _isMilestone, value, true); }

    private bool? _effortDriven;
    /// <summary>True when adding resources shortens the task and keeps its total work.</summary>
    public bool? EffortDriven { get => _effortDriven; set => Set(ref _effortDriven, value, true); }

    private bool? _isActive;
    /// <summary>False when the task stays in the plan but is left out of the schedule.</summary>
    public bool? IsActive { get => _isActive; set => Set(ref _isActive, value, true); }

    private bool? _isNull;
    /// <summary>Marks an empty row in the task list.</summary>
    public bool? IsNull { get => _isNull; set => Set(ref _isNull, value, true); }

    private bool? _isCritical;
    /// <summary>True when a delay of the task delays the project.</summary>
    public bool? IsCritical { get => _isCritical; set => Set(ref _isCritical, value); }

    private int? _percentComplete;
    /// <summary>Completed duration as a percentage, from 0 to 100.</summary>
    public int? PercentComplete { get => _percentComplete; set => Set(ref _percentComplete, value, true); }

    private int? _percentWorkComplete;
    /// <summary>Completed work as a percentage, from 0 to 100.</summary>
    public int? PercentWorkComplete { get => _percentWorkComplete; set => Set(ref _percentWorkComplete, value, true); }

    private int? _physicalPercentComplete;
    /// <summary>Measured progress entered by hand, from 0 to 100. Earned value can use it instead of PercentComplete.</summary>
    public int? PhysicalPercentComplete { get => _physicalPercentComplete; set => Set(ref _physicalPercentComplete, value, true); }

    private int? _priority;
    /// <summary>Leveling priority from 0 to 1000. Microsoft Project uses 500 by default and never delays a task set to 1000.</summary>
    public int? Priority { get => _priority; set => Set(ref _priority, value, true); }

    private decimal? _cost;
    /// <summary>Total cost: assignments plus FixedCost.</summary>
    public decimal? Cost { get => _cost; set => Set(ref _cost, value, true); }

    private decimal? _actualCost;
    /// <summary>Cost incurred so far.</summary>
    public decimal? ActualCost { get => _actualCost; set => Set(ref _actualCost, value, true); }

    private decimal? _remainingCost;
    /// <summary>Cost still expected.</summary>
    public decimal? RemainingCost { get => _remainingCost; set => Set(ref _remainingCost, value, true); }

    private decimal? _fixedCost;
    /// <summary>Cost of the task itself, independent of its resources.</summary>
    public decimal? FixedCost { get => _fixedCost; set => Set(ref _fixedCost, value, true); }

    private ProjectNote _note;
    ref ProjectNote IProjectNoteOwner.Note => ref _note;
    /// <summary>Notes as plain text.</summary>
    public string? Notes { get => _note.Text; set => _note.SetText(this, value); }

    /// <summary>Copies formatted text paragraphs into the note and updates Notes. Use Notes = null to clear.
    /// The caller retains ownership of the RTF document. Plain-text exports report formatting loss.</summary>
    public ProjectTask RichNotes(OfficeIMO.Rtf.RtfDocument notes, CancellationToken cancellationToken = default) {
        _note.SetRich(this, notes, cancellationToken);
        return this;
    }

    /// <summary>Reads the original rich note into an independent RTF document.</summary>
    /// <returns>Null for a plain-text source or if the original native note is unavailable or has been replaced.</returns>
    public OfficeIMO.Rtf.RtfDocument? ReadRichNotes(CancellationToken cancellationToken = default) =>
        _note.ReadRich(cancellationToken);

    private string? _contact;
    /// <summary>Name of the person responsible for the task.</summary>
    public string? Contact { get => _contact; set => Set(ref _contact, value); }

    private string? _hyperlink;
    /// <summary>Text shown for the link.</summary>
    public string? Hyperlink { get => _hyperlink; set => Set(ref _hyperlink, value); }

    private string? _hyperlinkAddress;
    /// <summary>File or web address the link opens.</summary>
    public string? HyperlinkAddress { get => _hyperlinkAddress; set => Set(ref _hyperlinkAddress, value); }
}
