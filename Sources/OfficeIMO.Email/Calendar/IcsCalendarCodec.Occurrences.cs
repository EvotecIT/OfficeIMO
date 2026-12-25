namespace OfficeIMO.Email;

/// <summary>What Outlook stores for a changed occurrence outside of the pattern of its series.</summary>
internal static partial class IcsCalendarCodec {
    /// <summary>Tells whether the calendar says everything about a changed occurrence that Outlook does.</summary>
    private static bool WritesOccurrence(EmailDocument document, OutlookTimeZoneDefinition? timeZone, OutlookRecurrenceException exception) {
        if (exception.HasAttachments == true || exception.AppointmentColor.HasValue) return false;
        // The type repeats that the series is a meeting. Only an occurrence that was cancelled alone says something else.
        if ((exception.MeetingType & CancelledFlag) > 0 && GetMethod(document) != "CANCEL" && !((document.Appointment!.MeetingStatus & CancelledFlag) > 0)) return false;
        return !exception.HasExceptionalBody || TryGetDescription(document, timeZone, exception, out _);
    }

    /// <summary>Gets the text that a changed occurrence has of its own. Outlook keeps it in an embedded item.</summary>
    private static bool TryGetDescription(EmailDocument document, OutlookTimeZoneDefinition? timeZone, OutlookRecurrenceException exception, out string? description) {
        description = exception.Description;
        if (description != null || !exception.HasExceptionalBody) return description != null;
        EmailDocument? item = document.Attachments.Select(attachment => attachment.EmbeddedDocument).FirstOrDefault(embedded =>
            embedded?.Mapi.GetNullableValue(ExceptionReplaceTime) is DateTimeOffset replaced && IsAt(replaced));
        if (item == null) return false;
        description = GetPlainText(item.Body);
        return true;

        bool IsAt(DateTimeOffset replaced) {
            DateTime local = ToEventTime(replaced, timeZone).Value;
            return document.Appointment!.IsAllDay == true ? local.Date == exception.OriginalStart.Date : local == exception.OriginalStart;
        }
    }

    /// <summary>
    /// Prepares the changed occurrences for a message that is sent without their embedded items. They keep their own text in an
    /// update, unless a new one replaces the text of the meeting.
    /// </summary>
    internal static void SeparateOccurrences(EmailDocument source, OutlookAppointment meeting, bool keepText) {
        if (!HasUsableTypedRecurrence(meeting.Recurrence) || !HasUsableTypedRecurrence(source.Appointment!.Recurrence)) return;
        OutlookTimeZoneDefinition? timeZone = ResolveSeriesTimeZone(source.Appointment, source.Appointment.Recurrence!, out _);
        foreach (OutlookRecurrenceException exception in meeting.Recurrence!.Exceptions) {
            string? description = null;
            bool hasOwn = keepText && TryGetDescription(source, timeZone, exception, out description);
            exception.Description = hasOwn ? description ?? string.Empty : null;
            if (exception.HasExceptionalBody) exception.HasExceptionalBody = false;
            // Its attachments are in the embedded item too, and its color is for the calendar of one person.
            if (exception.HasAttachments.HasValue) exception.HasAttachments = null;
            if (exception.AppointmentColor.HasValue) exception.AppointmentColor = null;
        }
    }
}
