namespace OfficeIMO.Email;

/// <summary>What messages about a meeting that are made in code take from the calendar side.</summary>
internal static partial class IcsCalendarCodec {
    internal const int ReceivedMeeting = MeetingFlag | ReceivedFlag;
    internal const int CancelledMeeting = MeetingFlag | ReceivedFlag | CancelledFlag;

    internal static EmailAddress? GetOrganizer(EmailDocument document) => GetOrganizer(document, GetMethod(document));

    internal static bool HasResponseRequest(EmailDocument document) => document.Mapi.GetNullableValue(ResponseRequested).HasValue;

    internal static void SetResponseRequest(EmailDocument document, bool value) => document.Mapi.Set(ResponseRequested, value);

    internal static void CopyOccurrence(EmailDocument source, EmailDocument target) {
        if (source.Mapi.GetNullableValue(ExceptionReplaceTime) is DateTimeOffset replaced) target.Mapi.Set(ExceptionReplaceTime, replaced);
        if (source.Mapi.GetNullableValue(StartRecurrenceTime) is int time) target.Mapi.Set(StartRecurrenceTime, time);
    }

    /// <summary>Copies the people a meeting is sent to. What they answered is about the version they have.</summary>
    internal static void CopyAttendees(EmailDocument source, EmailDocument target) {
        if (source.Mapi.GetNullableValue(ResponseRequested) is bool asksForReply) SetResponseRequest(target, asksForReply);
        foreach (EmailRecipient recipient in source.Recipients) {
            int flags = recipient.Mapi.GetNullableValue(RecipientFlags) ?? 0;
            if ((flags & DeletedRecipient) != 0) continue;
            EmailRecipient copy = EmailDocument.CopyRecipient(recipient);
            // Somebody who had answered did not have to answer any more.
            if (copy.Mapi.Remove(RecipientTrackStatus) > 0) copy.Mapi.Remove(ResponseRequested);
            copy.Mapi.Remove(RecipientTrackStatusTime);
            target.RecipientList.Add(copy);
        }
    }

    /// <summary>
    /// Tells whether the text of a message is the description of its meeting. A mail often says when the meeting takes place, which
    /// is wrong in an update. <paramref name="description"/> is what the calendar in the mail says instead.
    /// </summary>
    internal static bool HasOwnDescription(EmailDocument document, out string? description) {
        description = null;
        if (FindSemanticAttachment(document) is not { } attachment || EmailAttachmentContent.ReadOrNull(attachment, long.MaxValue) is not { } content) return true;
        attachment.ContentTypeParameters.TryGetValue("charset", out string? charset);
        string text = MimeTextCodec.DecodeText(content, charset, new List<EmailDiagnostic>(), "calendar").TrimStart('\uFEFF');
        try {
            if (CalendarItem.Find(IcsDocument.Parse(text)) is not { } item) return true;
            description = UnescapeOrNull(GetValue(item.Properties, "DESCRIPTION"));
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
            return true;
        }
        return description != null && string.Equals(CollapseWhitespace(description), CollapseWhitespace(document.Body.Text ?? string.Empty), StringComparison.Ordinal);
    }

    internal static bool IsCalendarFile(EmailAttachment attachment) =>
        string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase) ||
        string.Equals(attachment.ContentType, "application/ics", StringComparison.OrdinalIgnoreCase) ||
        attachment.FileName?.EndsWith(".ics", StringComparison.OrdinalIgnoreCase) == true;

    /// <summary>
    /// Says in words what a meeting message made in code is about, for people whose mail program shows no calendar. Returns null for
    /// anything else, also when it was read without a text.
    /// </summary>
    internal static string? CreateMeetingText(EmailDocument document) {
        string method = GetMethod(document);
        if (document.OutlookItemKind != OutlookItemKind.Appointment || document.Appointment is not { } appointment || method == "PUBLISH" ||
            IsStoredItem(document) || FindSemanticAttachment(document) != null) return null;
        string attendee = GetPersonName(document.From) ?? "An attendee";
        string messageClass = GetMessageClass(document);
        var lines = new List<string> {
            method switch {
                "CANCEL" => "This meeting has been canceled.",
                "COUNTER" => attendee + " proposes another time for this meeting.",
                "REPLY" => attendee + (messageClass.EndsWith(".Neg", StringComparison.OrdinalIgnoreCase) ? " has declined this meeting."
                    : messageClass.EndsWith(".Tent", StringComparison.OrdinalIgnoreCase) ? " has tentatively accepted this meeting."
                    : " has accepted this meeting."),
                _ => appointment.Sequence > 0 ? "This meeting has been updated." : "You are invited to a meeting."
            },
            string.Empty
        };
        Add("Subject", GetSummary(document));
        Add("When", FormatMeetingTime(appointment, method == "COUNTER" ? document.MeetingCommunication : null));
        Add("Repeats", FormatRepetition(appointment.Recurrence));
        Add("Where", appointment.Location);
        Add("Organizer", GetPersonName(GetOrganizer(document, method)));
        return string.Join("\r\n", lines) + "\r\n";

        void Add(string name, string? value) {
            if (!string.IsNullOrWhiteSpace(value)) lines.Add(string.Concat(name, ": ", CollapseWhitespace(value!)));
        }
    }

    private static string? GetPersonName(EmailAddress? address) => !string.IsNullOrWhiteSpace(address?.DisplayName) ? address!.DisplayName : address?.Address;

    private static string? FormatMeetingTime(OutlookAppointment appointment, OutlookMeetingCommunication? proposal) {
        DateTimeOffset? start = proposal?.ProposedStart ?? appointment.Start;
        DateTimeOffset? end = proposal == null ? appointment.End : proposal.ProposedEnd;
        int? minutes = proposal == null ? appointment.DurationMinutes : proposal.ProposedDurationMinutes;
        bool isAllDay = appointment.IsAllDay == true;
        if (proposal == null && HasUsableTypedRecurrence(appointment.Recurrence)) {
            OutlookRecurrence recurrence = appointment.Recurrence!;
            ResolveSeriesTimeZone(appointment, recurrence, out string? zone);
            DateTime first = GetFirstOccurrence(recurrence);
            return isAllDay ? FormatDays(first.Date, first.Add(recurrence.Duration).Date) : FormatTimes(first, first.Add(recurrence.Duration), zone);
        }
        if (!start.HasValue) return null;
        if (isAllDay && OutlookAllDayDates.Find(start, end, appointment) is { } dates) return FormatDays(dates.First, dates.After);
        end ??= start.Value.AddMinutes(minutes ?? 0);
        IcsTemporalValue startValue = ToEventTime(start.Value, appointment.StartTimeZone);
        IcsTemporalValue endValue = ToEventTime(end.Value, appointment.StartTimeZone);
        if (startValue.Kind == IcsTemporalValueKind.ZonedDateTime && endValue.Kind == startValue.Kind)
            return FormatTimes(startValue.Value, endValue.Value, startValue.TimeZoneId);
        TimeSpan offset = start.Value.Offset;
        return FormatTimes(start.Value.DateTime, end.Value.ToOffset(offset).DateTime, offset == TimeSpan.Zero ? "UTC" : "UTC" + FormatOffset(offset));

        static string FormatOffset(TimeSpan value) => (value < TimeSpan.Zero ? "-" : "+") + value.ToString("hh\\:mm", CultureInfo.InvariantCulture);
        static string FormatDay(DateTime value) => value.ToString("dddd, d MMMM yyyy", CultureInfo.InvariantCulture);
        static string FormatClock(DateTime value) => value.ToString("HH:mm", CultureInfo.InvariantCulture);
        static string FormatDays(DateTime first, DateTime after) {
            DateTime last = after > first ? after.AddDays(-1) : first;
            return FormatDay(first) + (last > first ? " - " + FormatDay(last) : string.Empty) + " (all day)";
        }
        static string FormatTimes(DateTime first, DateTime last, string? zone) => string.Concat(FormatDay(first), " ", FormatClock(first),
            last == first ? string.Empty : last.Date == first.Date ? " - " + FormatClock(last) : string.Concat(" - ", FormatDay(last), " ", FormatClock(last)),
            zone == null ? string.Empty : string.Concat(" (", zone, ")"));
    }

    private static string? FormatRepetition(OutlookRecurrence? recurrence) {
        if (!HasUsableTypedRecurrence(recurrence)) return null;
        string unit = recurrence!.Frequency switch {
            OutlookRecurrenceFrequency.Daily => "day",
            OutlookRecurrenceFrequency.Weekly => "week",
            OutlookRecurrenceFrequency.Monthly => "month",
            _ => "year"
        };
        string text = recurrence.Interval == 1 ? "every " + unit : string.Concat("every ", recurrence.Interval.ToString(CultureInfo.InvariantCulture), " ", unit, "s");
        if (recurrence.RangeKind == OutlookRecurrenceRangeKind.OccurrenceCount && recurrence.OccurrenceCount.HasValue)
            return string.Concat(text, ", ", recurrence.OccurrenceCount.Value.ToString(CultureInfo.InvariantCulture), " times");
        return recurrence.RangeKind == OutlookRecurrenceRangeKind.EndDate && recurrence.EndDate.HasValue
            ? string.Concat(text, ", until ", recurrence.EndDate.Value.ToString("d MMMM yyyy", CultureInfo.InvariantCulture))
            : text;
    }
}
