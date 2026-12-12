namespace OfficeIMO.Project;

/// <summary>A work, material, or cost resource; imported rates and actuals are retained without calculation.</summary>
public sealed partial class ProjectResource : ProjectNamedEntity, IProjectNoteOwner {
    internal ProjectResource(ProjectDocument document, int uid) : base(document, uid) {
        TimephasedData = new ProjectCollection<ProjectTimephasedValue>(document, () => new ProjectTimephasedValue(document), true, this);
        Baselines = new ProjectCollection<ProjectBaseline>(document, () => new ProjectBaseline(document), owner: this);
        CustomFields = new ProjectCollection<ProjectCustomFieldValue>(document, () => new ProjectCustomFieldValue(document), owner: this);
        OutlineCodes = new ProjectCollection<ProjectCustomFieldValue>(document, () => new ProjectCustomFieldValue(document), owner: this);
        AvailabilityPeriods = new ProjectCollection<ProjectResourceAvailability>(document, () => new ProjectResourceAvailability(document), true, this);
        Rates = new ProjectCollection<ProjectResourceRate>(document, () => new ProjectResourceRate(document), true, this);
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

    private ProjectResourceType? _type;
    /// <summary>Stored type; null represents an absent source value.</summary>
    public ProjectResourceType? Type { get => _type; set => Set(ref _type, value, true); }

    private string? _initials;
    /// <summary>Stored initials; null represents an absent source value.</summary>
    public string? Initials { get => _initials; set => Set(ref _initials, value); }

    private string? _group;
    /// <summary>Stored group; null represents an absent source value.</summary>
    public string? Group { get => _group; set => Set(ref _group, value); }

    private string? _emailAddress;
    /// <summary>Stored email address; null represents an absent source value.</summary>
    public string? EmailAddress { get => _emailAddress; set => Set(ref _emailAddress, value); }

    private string? _materialLabel;
    /// <summary>Stored material label; null represents an absent source value.</summary>
    public string? MaterialLabel { get => _materialLabel; set => Set(ref _materialLabel, value); }

    private ProjectUnits? _maxUnits;
    /// <summary>Stored max units; null represents an absent source value.</summary>
    public ProjectUnits? MaxUnits { get => _maxUnits; set => Set(ref _maxUnits, value, true); }

    private decimal? _standardRate;
    /// <summary>Stored standard rate; null represents an absent source value.</summary>
    public decimal? StandardRate { get => _standardRate; set => Set(ref _standardRate, value, true); }

    private decimal? _overtimeRate;
    /// <summary>Stored overtime rate; null represents an absent source value.</summary>
    public decimal? OvertimeRate { get => _overtimeRate; set => Set(ref _overtimeRate, value, true); }

    private decimal? _costPerUse;
    /// <summary>Currency charge per assigned work-resource unit, or once per material assignment regardless of quantity; null represents an absent source value.</summary>
    public decimal? CostPerUse { get => _costPerUse; set => Set(ref _costPerUse, value, true); }

    private decimal? _cost;
    /// <summary>Stored cost; null represents an absent source value.</summary>
    public decimal? Cost { get => _cost; set => Set(ref _cost, value, true); }

    private decimal? _actualCost;
    /// <summary>Stored actual cost; null represents an absent source value.</summary>
    public decimal? ActualCost { get => _actualCost; set => Set(ref _actualCost, value, true); }

    private decimal? _remainingCost;
    /// <summary>Stored remaining cost; explicit assignment calculation refreshes this resource total.</summary>
    public decimal? RemainingCost { get => _remainingCost; set => Set(ref _remainingCost, value, true); }

    private ProjectWork? _work;
    /// <summary>Stored work; null represents an absent source value.</summary>
    public ProjectWork? Work { get => _work; set => Set(ref _work, value, true); }

    private ProjectWork? _actualWork;
    /// <summary>Stored actual work; null represents an absent source value.</summary>
    public ProjectWork? ActualWork { get => _actualWork; set => Set(ref _actualWork, value, true); }

    private ProjectWork? _remainingWork;
    /// <summary>Stored remaining work; null represents an absent source value.</summary>
    public ProjectWork? RemainingWork { get => _remainingWork; set => Set(ref _remainingWork, value, true); }

    private ProjectNote _note;
    ref ProjectNote IProjectNoteOwner.Note => ref _note;
    /// <summary>Stored notes. Null represents an absent source value.</summary>
    public string? Notes { get => _note.Text; set => _note.SetText(this, value); }

    /// <summary>Copies formatted text paragraphs into the note and updates Notes. Use Notes = null to clear.
    /// The caller retains ownership of the RTF document. Plain-text exports report formatting loss.</summary>
    public void SetRichNotes(OfficeIMO.Rtf.RtfDocument notes, CancellationToken cancellationToken = default) =>
        _note.SetRich(this, notes, cancellationToken);

    /// <summary>Reads the original rich note into an independent RTF document.</summary>
    /// <returns>Null for a plain-text source or if the original native note is unavailable or has been replaced.</returns>
    public OfficeIMO.Rtf.RtfDocument? ReadRichNotes(CancellationToken cancellationToken = default) =>
        _note.ReadRich(cancellationToken);

    private bool? _isNull;
    /// <summary>Stored is null; null represents an absent source value.</summary>
    public bool? IsNull { get => _isNull; set => Set(ref _isNull, value, true); }
}
