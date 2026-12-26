namespace OfficeIMO.Email;

/// <summary>Typed appointment and meeting fields projected from Outlook named properties.</summary>
public sealed class OutlookAppointment {
    /// <summary>Appointment reminder.</summary>
    public OutlookReminder Reminder { get; } = new OutlookReminder();
    /// <summary>
    /// The iCalendar UID of the meeting, which its request, updates, cancellation and responses share. It is stored in the two native
    /// identifiers. Setting it names the whole meeting and not one occurrence. Null when the item has no identifier yet.
    /// </summary>
    public string? Uid {
        get => OutlookMeetingIdentity.GetUid(this);
        set {
            string? uid = value?.Trim();
            GlobalObjectId = string.IsNullOrEmpty(uid) ? null : OutlookMeetingIdentity.Create(uid!);
            CleanGlobalObjectId = (byte[]?)GlobalObjectId?.Clone();
        }
    }
    /// <summary>Native PidLidGlobalObjectId used to correlate a meeting and its lifecycle messages.</summary>
    public byte[]? GlobalObjectId { get; set; }
    /// <summary>
    /// Native PidLidCleanGlobalObjectId used to correlate recurrence exceptions with their master meeting.
    /// </summary>
    public byte[]? CleanGlobalObjectId { get; set; }
    /// <summary>Appointment start.</summary>
    public DateTimeOffset? Start { get; set; }
    /// <summary>Appointment end.</summary>
    public DateTimeOffset? End { get; set; }
    /// <summary>Appointment location.</summary>
    public string? Location { get; set; }
    /// <summary>Whether the appointment covers complete days.</summary>
    public bool? IsAllDay { get; set; }
    /// <summary>Busy-status numeric value.</summary>
    public int? BusyStatus { get; set; }
    /// <summary>Meeting-status flags.</summary>
    public int? MeetingStatus { get; set; }
    /// <summary>
    /// The organizer, when a calendar service or another person sent the message for them. Null means the sender is the organizer.
    /// </summary>
    public EmailAddress? Organizer { get; set; }
    /// <summary>Response-status numeric value.</summary>
    public int? ResponseStatus { get; set; }
    /// <summary>Appointment update sequence.</summary>
    public int? Sequence { get; set; }
    /// <summary>Appointment duration in minutes.</summary>
    public int? DurationMinutes { get; set; }
    /// <summary>Display list containing every attendee.</summary>
    public string? AllAttendees { get; set; }
    /// <summary>Display list containing required attendees.</summary>
    public string? RequiredAttendees { get; set; }
    /// <summary>Display list containing optional attendees.</summary>
    public string? OptionalAttendees { get; set; }
    /// <summary>Whether attendees are prevented from proposing another time.</summary>
    public bool? NotAllowPropose { get; set; }
    /// <summary>Outlook recurrence type: none, daily, weekly, monthly, or yearly.</summary>
    public int? RecurrenceType { get; set; }
    /// <summary>Human-readable recurrence pattern.</summary>
    public string? RecurrencePattern { get; set; }
    /// <summary>Opaque recurrence-state payload retained for lossless processing.</summary>
    public byte[]? RecurrenceState { get; set; }
    /// <summary>
    /// Typed recurrence. When present, MSG writing encodes this value instead of <see cref="RecurrenceState"/>.
    /// </summary>
    public OutlookRecurrence? Recurrence { get; set; }
    /// <summary>Whether the appointment belongs to a recurring series.</summary>
    public bool? IsRecurring { get; set; }
    /// <summary>Calendar-assistant client-intent flags.</summary>
    public int? ClientIntentFlags { get; set; }
    /// <summary>Whether an appointment reminder is enabled.</summary>
    public bool? ReminderIsSet { get => Reminder.IsSet; set => Reminder.IsSet = value; }
    /// <summary>Reminder lead time in minutes.</summary>
    public int? ReminderDeltaMinutes { get => Reminder.DeltaMinutes; set => Reminder.DeltaMinutes = value; }
    /// <summary>Reminder reference time.</summary>
    public DateTimeOffset? ReminderTime { get => Reminder.Time; set => Reminder.Time = value; }
    /// <summary>Reminder signal time.</summary>
    public DateTimeOffset? ReminderSignalTime { get => Reminder.SignalTime; set => Reminder.SignalTime = value; }
    /// <summary>Legacy appointment time-zone description.</summary>
    public string? TimeZoneDescription { get; set; }
    /// <summary>Legacy appointment time-zone structure.</summary>
    public byte[]? TimeZoneStructure { get; set; }
    /// <summary>Typed legacy PidLidTimeZoneStruct value.</summary>
    public OutlookTimeZoneStructure? LegacyTimeZone { get; set; }
    /// <summary>Start time-zone definition retained in native form.</summary>
    public byte[]? StartTimeZoneDefinition { get; set; }
    /// <summary>Typed start-display time-zone definition.</summary>
    public OutlookTimeZoneDefinition? StartTimeZone { get; set; }
    /// <summary>End time-zone definition retained in native form.</summary>
    public byte[]? EndTimeZoneDefinition { get; set; }
    /// <summary>Typed end-display time-zone definition.</summary>
    public OutlookTimeZoneDefinition? EndTimeZone { get; set; }
    /// <summary>Recurring-series time-zone definition retained in native form.</summary>
    public byte[]? RecurrenceTimeZoneDefinition { get; set; }
    /// <summary>Typed recurring-series time-zone definition.</summary>
    public OutlookTimeZoneDefinition? RecurrenceTimeZone { get; set; }

    internal OutlookAppointment Clone() {
        var copy = new OutlookAppointment {
            GlobalObjectId = (byte[]?)GlobalObjectId?.Clone(),
            CleanGlobalObjectId = (byte[]?)CleanGlobalObjectId?.Clone(),
            Start = Start,
            End = End,
            Location = Location,
            IsAllDay = IsAllDay,
            BusyStatus = BusyStatus,
            MeetingStatus = MeetingStatus,
            Organizer = EmailDocument.CopyAddress(Organizer),
            ResponseStatus = ResponseStatus,
            Sequence = Sequence,
            DurationMinutes = DurationMinutes,
            AllAttendees = AllAttendees,
            RequiredAttendees = RequiredAttendees,
            OptionalAttendees = OptionalAttendees,
            NotAllowPropose = NotAllowPropose,
            RecurrenceType = RecurrenceType,
            RecurrencePattern = RecurrencePattern,
            RecurrenceState = (byte[]?)RecurrenceState?.Clone(),
            Recurrence = Recurrence?.Clone(),
            IsRecurring = IsRecurring,
            ClientIntentFlags = ClientIntentFlags,
            TimeZoneDescription = TimeZoneDescription,
            TimeZoneStructure = (byte[]?)TimeZoneStructure?.Clone(),
            LegacyTimeZone = LegacyTimeZone?.Clone(),
            StartTimeZoneDefinition = (byte[]?)StartTimeZoneDefinition?.Clone(),
            StartTimeZone = StartTimeZone?.Clone(),
            EndTimeZoneDefinition = (byte[]?)EndTimeZoneDefinition?.Clone(),
            EndTimeZone = EndTimeZone?.Clone(),
            RecurrenceTimeZoneDefinition = (byte[]?)RecurrenceTimeZoneDefinition?.Clone(),
            RecurrenceTimeZone = RecurrenceTimeZone?.Clone()
        };
        Reminder.CopyTo(copy.Reminder);
        return copy;
    }

    /// <summary>Compares the legacy and definition-based time-zone properties without host-zone assumptions.</summary>
    public OutlookTimeZoneConsistencyReport CheckTimeZoneConsistency(int? localYear = null) {
        int year = localYear ?? Recurrence?.Start.Year ?? Start?.Year ?? 1;
        return OutlookTimeZoneConsistency.Compare(LegacyTimeZone, RecurrenceTimeZone ?? StartTimeZone, year);
    }
}
