namespace OfficeIMO.Email;

/// <summary>Limits and interpretation settings for <see cref="IcsDocument.ExpandOccurrences"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class IcsOccurrenceExpansionOptions {
    /// <summary>
    /// The zone in which values without a time zone are placed on the time line: <c>DATE</c> values, which start at
    /// midnight, and floating date-times. Defaults to UTC. A floating <c>RDATE</c>,
    /// <c>EXDATE</c> or <c>RECURRENCE-ID</c> uses the zone of the series' <c>DTSTART</c> when it has one.
    /// </summary>
    public TimeZoneInfo FloatingTimeZone { get; set; } = TimeZoneInfo.Utc;
    /// <summary>Maximum number of returned occurrences. The earliest ones are kept.</summary>
    public int MaxOccurrences { get; set; } = 1000;
    /// <summary>
    /// Maximum number of recurrence periods, calendar dates and candidate times inspected for the whole document,
    /// including the rules of embedded time zones. It ends rules that never match.
    /// </summary>
    public int MaxCandidates { get; set; } = 1000000;
    /// <summary>
    /// Leaves out occurrences whose local time is skipped when clocks move forward. By default they keep the UTC
    /// offset from before the change, so a 02:30 occurrence takes place at 03:30 on that day. RFC 5545 section 3.3.10
    /// describes both behaviours.
    /// </summary>
    public bool OmitSkippedLocalTimes { get; set; }
}

/// <summary>One occurrence of a calendar event, task or journal entry.</summary>
public sealed class IcsOccurrence {
    internal IcsOccurrence(ContentLineComponent component, IcsTemporalValue recurrenceId, IcsTemporalValue start,
        IcsTemporalValue end, DateTimeOffset startInstant, DateTimeOffset endInstant, bool isOverride, bool hasPeriodEnd) {
        Component = component;
        RecurrenceId = recurrenceId;
        Start = start;
        End = end;
        StartInstant = startInstant;
        EndInstant = endInstant;
        IsOverride = isOverride;
        HasPeriodEnd = hasPeriodEnd;
    }

    /// <summary>
    /// The component that describes this occurrence: the series, or the component whose <c>RECURRENCE-ID</c> changed it.
    /// </summary>
    public ContentLineComponent Component { get; }
    /// <summary>The <c>UID</c> shared by every component of the series.</summary>
    public string? Uid => Component.GetFirstProperty("UID")?.Value;
    /// <summary>The start this occurrence had in the series before any change, which identifies it.</summary>
    public IcsTemporalValue RecurrenceId { get; }
    /// <summary>Effective start, in the form the component uses.</summary>
    public IcsTemporalValue Start { get; }
    /// <summary>Effective exclusive end, or the due time of a task. It equals the start when the component has no duration.</summary>
    public IcsTemporalValue End { get; }
    /// <summary>Effective start on the time line, with the UTC offset in force at that moment.</summary>
    public DateTimeOffset StartInstant { get; }
    /// <summary>Effective end on the time line, with the UTC offset in force at that moment.</summary>
    public DateTimeOffset EndInstant { get; }
    /// <summary>Whether a component with a <c>RECURRENCE-ID</c> replaced the values from the series.</summary>
    public bool IsOverride { get; }
    /// <summary>Whether an <c>RDATE</c> period gives this occurrence an end of its own.</summary>
    internal bool HasPeriodEnd { get; }
    /// <summary>Whether the component is marked with <c>STATUS:CANCELLED</c>.</summary>
    public bool IsCanceled => string.Equals(Component.GetFirstProperty("STATUS")?.Value.Trim(), "CANCELLED",
        StringComparison.OrdinalIgnoreCase);
}

/// <summary>Occurrences found in a time window, and what could not be expanded.</summary>
public sealed class IcsOccurrenceExpansionResult {
    internal IcsOccurrenceExpansionResult(IReadOnlyList<IcsOccurrence> occurrences,
        IReadOnlyList<EmailDiagnostic> diagnostics, long candidatesInspected, bool truncated) {
        Occurrences = occurrences;
        Diagnostics = diagnostics;
        CandidatesInspected = candidatesInspected;
        WasTruncated = truncated;
    }

    /// <summary>Occurrences that overlap the window, ordered by start.</summary>
    public IReadOnlyList<IcsOccurrence> Occurrences { get; }
    /// <summary>Components, rules and values that could not be expanded or needed interpretation.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
    /// <summary>Number of recurrence periods, calendar dates and candidate times inspected.</summary>
    public long CandidatesInspected { get; }
    /// <summary>Whether a configured limit left out occurrences. A diagnostic names the limit.</summary>
    public bool WasTruncated { get; }
}
