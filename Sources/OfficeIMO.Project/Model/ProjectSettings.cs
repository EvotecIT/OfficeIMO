namespace OfficeIMO.Project;

/// <summary>Project-wide dates, working time, currency and defaults for new tasks.</summary>
/// <remarks>A property is null when the file does not store it. Setting a value does not recalculate the project.</remarks>
public sealed class ProjectSettings : ProjectObject {
    internal ProjectSettings(ProjectDocument document) : base(document) {
    }
    private bool? _externallyEdited;
    /// <summary>MSPDI external-edit marker. False is emitted after explicit schedule application so Microsoft Project imports calculated assignment progress and contours; it may still refresh derived task percentages.</summary>
    public bool? ExternallyEdited { get => _externallyEdited; set => Set(ref _externallyEdited, value); }
    private ProjectCalendar? _calendar;
    /// <summary>Assigns the shared calendar reference; the referenced calendar itself is not edited.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal void SetCalendar(ProjectCalendar? calendar) { Calendar = calendar; }
    /// <summary>Explicit calendar reference; null means no explicit calendar on this object.</summary>
    [PowerForge.Fluent.NoFluent]
    public ProjectCalendar? Calendar { get => _calendar; set => SetCalendarReference(ref _calendar, value, ref SourceCalendarUid); }
    internal int? SourceCalendarUid;

    private DateTime? _startDate;
    /// <summary>Project start. Forward scheduling begins here.</summary>
    public DateTime? StartDate { get => _startDate; set => Set(ref _startDate, value, true); }

    private DateTime? _finishDate;
    /// <summary>Project finish. Backward scheduling ends here.</summary>
    public DateTime? FinishDate { get => _finishDate; set => Set(ref _finishDate, value, true); }

    private bool? _scheduleFromStart;
    /// <summary>True to schedule forward from StartDate, false to schedule back from FinishDate.</summary>
    public bool? ScheduleFromStart { get => _scheduleFromStart; set => Set(ref _scheduleFromStart, value, true); }

    private bool? _multipleCriticalPaths;
    /// <summary>Use each terminal task's finish as its path boundary when calculating slack.</summary>
    public bool? MultipleCriticalPaths { get => _multipleCriticalPaths; set => Set(ref _multipleCriticalPaths, value, true); }

    private int? _criticalSlackLimitDays;
    /// <summary>Tasks with this much slack or less, in working days, are critical.</summary>
    public int? CriticalSlackLimitDays { get => _criticalSlackLimitDays; set => Set(ref _criticalSlackLimitDays, value, true); }

    private int? _minutesPerDay = 480;
    /// <summary>Working minutes in one day of duration.</summary>
    public int? MinutesPerDay { get => _minutesPerDay; set => Set(ref _minutesPerDay, value, true); }

    private int? _minutesPerWeek = 2400;
    /// <summary>Working minutes in one week of duration.</summary>
    public int? MinutesPerWeek { get => _minutesPerWeek; set => Set(ref _minutesPerWeek, value, true); }

    private int? _daysPerMonth = 20;
    /// <summary>Working days in one month of duration.</summary>
    public int? DaysPerMonth { get => _daysPerMonth; set => Set(ref _daysPerMonth, value, true); }

    private TimeSpan? _defaultStartTime;
    /// <summary>Start time given to tasks entered with a date only.</summary>
    public TimeSpan? DefaultStartTime { get => _defaultStartTime; set => Set(ref _defaultStartTime, value, true); }

    private TimeSpan? _defaultFinishTime;
    /// <summary>Finish time given to tasks entered with a date only.</summary>
    public TimeSpan? DefaultFinishTime { get => _defaultFinishTime; set => Set(ref _defaultFinishTime, value, true); }

    private string? _currencyCode;
    /// <summary>ISO 4217 currency code, for example "USD".</summary>
    public string? CurrencyCode { get => _currencyCode; set => Set(ref _currencyCode, value); }

    private string? _currencySymbol;
    /// <summary>Symbol shown with costs.</summary>
    public string? CurrencySymbol { get => _currencySymbol; set => Set(ref _currencySymbol, value); }

    private int? _currencyDigits;
    /// <summary>Decimal places shown with costs.</summary>
    public int? CurrencyDigits { get => _currencyDigits; set => Set(ref _currencyDigits, value); }

    private DateTime? _statusDate;
    /// <summary>Date up to which progress is reported. Earned value uses it.</summary>
    public DateTime? StatusDate { get => _statusDate; set => Set(ref _statusDate, value, true); }

    private ProjectTaskType? _defaultTaskType;
    /// <summary>Type given to new tasks.</summary>
    public ProjectTaskType? DefaultTaskType { get => _defaultTaskType; set => Set(ref _defaultTaskType, value, true); }

    private bool? _newTasksAreManual;
    /// <summary>True when new tasks start out manually scheduled.</summary>
    public bool? NewTasksAreManual { get => _newTasksAreManual; set => Set(ref _newTasksAreManual, value, true); }
}
