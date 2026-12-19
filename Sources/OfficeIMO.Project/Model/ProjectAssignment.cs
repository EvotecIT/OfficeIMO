namespace OfficeIMO.Project;

/// <summary>One resource working on one task, with its own work, cost and progress.</summary>
/// <remarks>A property is null when the file does not store it. Setting a value does not recalculate the project.</remarks>
public sealed partial class ProjectAssignment : ProjectEntity, IProjectNoteOwner {
    internal ProjectAssignment(ProjectDocument document, int uid) : base(document, uid) {
        TimephasedData = new ProjectCollection<ProjectTimephasedValue>(document, () => new ProjectTimephasedValue(document), true, this);
        Baselines = new ProjectCollection<ProjectBaseline>(document, () => new ProjectBaseline(document), owner: this);
        CustomFields = new ProjectCollection<ProjectCustomFieldValue>(document, () => new ProjectCustomFieldValue(document), owner: this);
    }
    /// <summary>Compact source timephased intervals.</summary>
    public ProjectCollection<ProjectTimephasedValue> TimephasedData { get; }
    /// <summary>Stored baseline snapshots.</summary>
    public ProjectCollection<ProjectBaseline> Baselines { get; }
    /// <summary>Custom values and lookup references.</summary>
    public ProjectCollection<ProjectCustomFieldValue> CustomFields { get; }
    /// <summary>The assigned task, or null for a preserved unresolved source reference.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectTask? Task { get; internal set; }
    /// <summary>The resource, or null for an unassigned/preserved unresolved source reference.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectResource? Resource { get; internal set; }
    internal int SourceTaskUid { get; set; }
    internal int SourceResourceUid { get; set; }

    private ProjectUnits? _units;
    /// <summary>Share of the resource's time, or the quantity of a material.</summary>
    public ProjectUnits? Units { get => _units; set => Set(ref _units, value, true); }

    private ProjectWork? _work;
    /// <summary>Total work, including overtime.</summary>
    public ProjectWork? Work { get => _work; set => Set(ref _work, value, true); }

    private ProjectWork? _actualWork;
    /// <summary>Work already done.</summary>
    public ProjectWork? ActualWork { get => _actualWork; set => Set(ref _actualWork, value, true); }

    private ProjectWork? _remainingWork;
    // Assignments read from a file keep a missing amount as missing.
    internal bool CanDefaultRemainingWork { get; init; }
    /// <summary>Work still to do. When null on an assignment added in code, native files store <see cref="Work"/> minus <see cref="ActualWork"/>.</summary>
    public ProjectWork? RemainingWork { get => _remainingWork; set => Set(ref _remainingWork, value, true); }

    private ProjectWork? _overtimeWork;
    /// <summary>The part of the work done as overtime.</summary>
    public ProjectWork? OvertimeWork { get => _overtimeWork; set => Set(ref _overtimeWork, value, true); }

    private ProjectWork? _actualOvertimeWork;
    /// <summary>Overtime already worked.</summary>
    public ProjectWork? ActualOvertimeWork { get => _actualOvertimeWork; set => Set(ref _actualOvertimeWork, value, true); }

    private DateTime? _start;
    /// <summary>When the resource starts on the task.</summary>
    public DateTime? Start { get => _start; set => Set(ref _start, value, true); }

    private DateTime? _finish;
    /// <summary>When the resource finishes on the task.</summary>
    public DateTime? Finish { get => _finish; set => Set(ref _finish, value, true); }

    private DateTime? _actualStart;
    /// <summary>When the work really started.</summary>
    public DateTime? ActualStart { get => _actualStart; set => Set(ref _actualStart, value, true); }

    private DateTime? _actualFinish;
    /// <summary>When the work was completed. Null while it is still open.</summary>
    public DateTime? ActualFinish { get => _actualFinish; set => Set(ref _actualFinish, value, true); }

    private decimal? _cost;
    /// <summary>Total cost of the assignment.</summary>
    public decimal? Cost { get => _cost; set => Set(ref _cost, value, true); }

    private decimal? _actualCost;
    /// <summary>Cost of the work already done.</summary>
    public decimal? ActualCost { get => _actualCost; set => Set(ref _actualCost, value, true); }

    private decimal? _remainingCost;
    /// <summary>Cost of the work still to do.</summary>
    public decimal? RemainingCost { get => _remainingCost; set => Set(ref _remainingCost, value, true); }

    private int? _percentWorkComplete;
    /// <summary>Completed work as a percentage of the total, from 0 to 100.</summary>
    public int? PercentWorkComplete { get => _percentWorkComplete; set => Set(ref _percentWorkComplete, value, true); }

    private ProjectNote _note;
    ref ProjectNote IProjectNoteOwner.Note => ref _note;
    /// <summary>Notes as plain text.</summary>
    public string? Notes { get => _note.Text; set => _note.SetText(this, value); }

    /// <summary>Copies formatted text paragraphs into the note and updates Notes. Use Notes = null to clear.
    /// The caller retains ownership of the RTF document. Plain-text exports report formatting loss.</summary>
    public ProjectAssignment RichNotes(OfficeIMO.Rtf.RtfDocument notes, CancellationToken cancellationToken = default) {
        _note.SetRich(this, notes, cancellationToken);
        return this;
    }

    /// <summary>Reads the original rich note into an independent RTF document.</summary>
    /// <returns>Null for a plain-text source or if the original native note is unavailable or has been replaced.</returns>
    public OfficeIMO.Rtf.RtfDocument? ReadRichNotes(CancellationToken cancellationToken = default) =>
        _note.ReadRich(cancellationToken);
}
