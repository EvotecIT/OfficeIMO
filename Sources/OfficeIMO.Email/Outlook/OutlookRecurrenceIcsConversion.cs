namespace OfficeIMO.Email;

/// <summary>One structured recurrence/iCalendar conversion issue.</summary>
public sealed class OutlookRecurrenceIcsIssue {
    internal OutlookRecurrenceIcsIssue(string code, string message, OfficeDiagnosticSeverity severity) {
        Code = code;
        Message = message;
        Severity = severity;
        LossKind = ResolveLossKind(code, severity);
    }
    /// <summary>Stable machine-readable issue code.</summary>
    public string Code { get; }
    /// <summary>Human-readable explanation.</summary>
    public string Message { get; }
    /// <summary>Issue severity.</summary>
    public OfficeDiagnosticSeverity Severity { get; }
    /// <summary>Exact fidelity-loss category represented by this issue.</summary>
    public OfficeConversionLossKind LossKind { get; }

    private static OfficeConversionLossKind ResolveLossKind(
        string code,
        OfficeDiagnosticSeverity severity) => severity switch {
            OfficeDiagnosticSeverity.Information => OfficeConversionLossKind.None,
            OfficeDiagnosticSeverity.Error => OfficeConversionLossKind.Failure,
            _ when code is "ICAL_EXCEPTION_EXTENSION_REQUIRED" or "ICAL_EXCEPTION_DESCRIPTION_OMITTED" or "ICAL_RRULE_PART_UNSUPPORTED" =>
                OfficeConversionLossKind.Omission,
            _ => OfficeConversionLossKind.Approximation
        };
}

/// <summary>Structured evidence for a recurrence/iCalendar conversion.</summary>
public sealed class OutlookRecurrenceIcsConversionReport : OfficeConversionReport {
    private readonly List<OutlookRecurrenceIcsIssue> _issues = new List<OutlookRecurrenceIcsIssue>();
    private readonly List<OfficeDiagnostic> _fidelityDiagnostics = new List<OfficeDiagnostic>();
    private readonly IReadOnlyList<OutlookRecurrenceIcsIssue> _readOnlyIssues;
    private readonly IReadOnlyList<OfficeDiagnostic> _readOnlyFidelityDiagnostics;
    /// <summary>Creates an empty recurrence conversion report.</summary>
    public OutlookRecurrenceIcsConversionReport() {
        _readOnlyIssues = _issues.AsReadOnly();
        _readOnlyFidelityDiagnostics = _fidelityDiagnostics.AsReadOnly();
    }
    /// <summary>Conversion issues in discovery order.</summary>
    public IReadOnlyList<OutlookRecurrenceIcsIssue> Issues => _readOnlyIssues;
    /// <summary>Whether no error prevented a trustworthy result.</summary>
    public bool Succeeded => _issues.All(issue => issue.Severity != OfficeDiagnosticSeverity.Error);
    /// <summary>Whether no warning or error indicates information loss.</summary>
    public bool IsLossless => !HasLoss;
    /// <summary>Category-preserving recurrence conversion evidence.</summary>
    protected override IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> GetDiagnostics() => FidelityDiagnostics;
    private IReadOnlyList<global::OfficeIMO.OfficeDiagnostic> FidelityDiagnostics => _readOnlyFidelityDiagnostics;
    /// <summary>Whether recurrence conversion approximated, omitted, or failed to preserve source content.</summary>
    public override bool HasLoss => _fidelityDiagnostics.Any(static diagnostic =>
        diagnostic.LossKind != OfficeConversionLossKind.None);
    internal void Add(string code, string message, OfficeDiagnosticSeverity severity) {
        var issue = new OutlookRecurrenceIcsIssue(code, message, severity);
        _issues.Add(issue);
        _fidelityDiagnostics.Add(new global::OfficeIMO.OfficeDiagnostic(
            issue.Code,
            issue.LossKind == global::OfficeIMO.OfficeConversionLossKind.None ? global::OfficeIMO.OfficeDiagnosticSeverity.Information : global::OfficeIMO.OfficeDiagnosticSeverity.Warning,
            string.IsNullOrWhiteSpace(issue.Message) ? issue.Code + " was reported without a diagnostic message." : issue.Message,
            null,
            "OfficeIMO.Email.Outlook",
            issue.LossKind));
    }
}

/// <summary>Options controlling recurrence export to iCalendar data.</summary>
/// <remarks>
/// The export returns a model and writes no file or stream, so the file, size and progress settings must keep their defaults.
/// <see cref="OfficeLossPolicy.Fail"/> throws when the recurrence cannot be represented exactly.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OutlookRecurrenceIcsExportOptions : OfficeOutputOptions {
    /// <summary>
    /// Embedded Outlook rules used to convert an end date to UTC. Local values carry the recurrence's own
    /// <see cref="OutlookRecurrence.TimeZoneId"/> as TZID, or this definition's key when the recurrence has none.
    /// </summary>
    public OutlookTimeZoneDefinition? TimeZone { get; set; }
    /// <summary>Whether temporal values use RFC 5545 DATE rather than DATE-TIME.</summary>
    public bool DateOnly { get; set; }
    /// <summary>Policy for a series end that lands in an ambiguous local time.</summary>
    public OutlookAmbiguousTimePolicy AmbiguousTimePolicy { get; set; } = OutlookAmbiguousTimePolicy.EarlierUtc;
    /// <summary>Names the zone of local values when the caller resolved it from the item.</summary>
    internal string? TimeZoneId { get; set; }
    /// <summary>Tells which changed occurrences the caller writes with everything their Outlook-only fields say.</summary>
    internal Func<OutlookRecurrenceException, bool>? WritesExtension { get; set; }

    /// <summary>Creates a copy. <see cref="TimeZone"/> is source data and is shared, not copied.</summary>
    public OutlookRecurrenceIcsExportOptions Clone() => (OutlookRecurrenceIcsExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new OutlookRecurrenceIcsExportOptions { TimeZone = TimeZone, DateOnly = DateOnly, AmbiguousTimePolicy = AmbiguousTimePolicy,
            TimeZoneId = TimeZoneId, WritesExtension = WritesExtension };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Recurrence");
        if (FileConflict != OfficeFileConflictPolicy.Replace || HasMaxOutputBytes || Progress != null)
            throw new ArgumentException("A recurrence export returns a model and writes no output, so FileConflict, MaxOutputBytes and Progress must keep their defaults.");
        if (!Enum.IsDefined(typeof(OutlookAmbiguousTimePolicy), AmbiguousTimePolicy)) throw new ArgumentOutOfRangeException(nameof(AmbiguousTimePolicy));
    }
}

/// <summary>Portable data for one recurrence exception component.</summary>
public sealed class OutlookRecurrenceIcsException {
    /// <summary>RECURRENCE-ID identifying the original occurrence.</summary>
    public IcsTemporalValue OriginalStart { get; set; }
    /// <summary>Replacement DTSTART.</summary>
    public IcsTemporalValue Start { get; set; }
    /// <summary>Replacement DTEND.</summary>
    public IcsTemporalValue End { get; set; }
    /// <summary>Replacement summary.</summary>
    public string? Subject { get; set; }
    /// <summary>Replacement location.</summary>
    public string? Location { get; set; }
    /// <summary>Replacement reminder lead time.</summary>
    public int? ReminderDeltaMinutes { get; set; }
    /// <summary>Replacement reminder enabled state.</summary>
    public bool? ReminderIsSet { get; set; }
    /// <summary>Replacement busy status.</summary>
    public int? BusyStatus { get; set; }
    /// <summary>Replacement all-day state.</summary>
    public bool? IsAllDay { get; set; }
    /// <summary>Replacement description, which Outlook does not keep in the recurrence.</summary>
    internal string? Description { get; set; }
}

/// <summary>Exported RRULE, exclusions, exceptions, and conversion evidence.</summary>
public sealed class OutlookRecurrenceIcsExportResult {
    internal OutlookRecurrenceIcsExportResult(IcsRecurrenceRule? rule, IReadOnlyList<IcsTemporalValue> excluded,
        IReadOnlyList<OutlookRecurrenceIcsException> exceptions, OutlookRecurrenceIcsConversionReport report) {
        Rule = rule;
        ExcludedDates = excluded;
        Exceptions = exceptions;
        Report = report;
    }
    /// <summary>Portable RRULE, or null when conversion failed.</summary>
    public IcsRecurrenceRule? Rule { get; }
    /// <summary>EXDATE values for genuinely deleted occurrences.</summary>
    public IReadOnlyList<IcsTemporalValue> ExcludedDates { get; }
    /// <summary>Exception components for modified occurrences.</summary>
    public IReadOnlyList<OutlookRecurrenceIcsException> Exceptions { get; }
    /// <summary>Conversion evidence.</summary>
    public OutlookRecurrenceIcsConversionReport Report { get; }
}

/// <summary>Options and associated component data for importing an RRULE.</summary>
[PowerForge.Fluent.Fluent]
public sealed class OutlookRecurrenceIcsImportOptions {
    /// <summary>Required DTSTART semantics.</summary>
    public IcsTemporalValue Start { get; set; }
    /// <summary>Base occurrence duration.</summary>
    public TimeSpan Duration { get; set; }
    /// <summary>Time-zone rules used when UTC exception or UNTIL values need local conversion.</summary>
    public OutlookTimeZoneDefinition? TimeZone { get; set; }
    /// <summary>Direct EXDATE values.</summary>
    public IList<IcsTemporalValue> ExcludedDates { get; } = new List<IcsTemporalValue>();
    /// <summary>Exception component data.</summary>
    public IList<OutlookRecurrenceIcsException> Exceptions { get; } = new List<OutlookRecurrenceIcsException>();
}

/// <summary>Imported Outlook recurrence and conversion evidence.</summary>
public sealed class OutlookRecurrenceIcsImportResult {
    internal OutlookRecurrenceIcsImportResult(OutlookRecurrence? recurrence,
        OutlookRecurrenceIcsConversionReport report) { Recurrence = recurrence; Report = report; }
    /// <summary>Imported recurrence, or null when the RRULE cannot be represented safely.</summary>
    public OutlookRecurrence? Recurrence { get; }
    /// <summary>Conversion evidence.</summary>
    public OutlookRecurrenceIcsConversionReport Report { get; }
}
