using System.Text.RegularExpressions;

namespace OfficeIMO.Email;

/// <summary>What Outlook stores for a changed occurrence outside of the pattern of its series.</summary>
internal static partial class IcsCalendarCodec {
    private const string DescriptionOfOccurrence = "DESCRIPTION" + OfChangedOccurrence;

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

    /// <summary>Gets the text of a changed occurrence in a calendar when it is not the one of its series. An empty one says that it has none.</summary>
    private static string? GetOwnDescription(IReadOnlyList<IcsProperty> occurrence, IReadOnlyList<IcsProperty> series) {
        string? text = Read(occurrence);
        return text == null || CalendarComparison.NormalizeText(text) == CalendarComparison.NormalizeText(Read(series) ?? string.Empty) ? null : text;

        static string? Read(IReadOnlyList<IcsProperty> properties) {
            string? text = GetProperty(properties, "DESCRIPTION") is IcsProperty description ? Unescape(description.Value) : null;
            if (!string.IsNullOrWhiteSpace(text) || GetHtmlDescription(properties) is not { } html) return text;
            try {
                return GetPlainText(html);
            } catch (RegexMatchTimeoutException) {
                return text;
            }
        }
    }

    /// <summary>Tells whether both name the same occurrence. The changed occurrences of an all-day series can still have a time.</summary>
    private static bool IsOccurrence(OutlookRecurrenceException exception, IcsTemporalValue original) =>
        original.Kind == IcsTemporalValueKind.Date ? exception.OriginalStart.Date == original.Value.Date : exception.OriginalStart == original.Value;

    /// <summary>Finds the changed occurrences whose text a message about the series cannot have in Outlook's format.</summary>
    internal static IReadOnlyList<OutlookRecurrenceException> FindSeparateDescriptions(EmailDocument document) =>
        document.MimeSemanticProjectionLosses?.Contains(DescriptionOfOccurrence) == true || !HasUsableTypedRecurrence(document.Appointment?.Recurrence)
            ? Array.Empty<OutlookRecurrenceException>()
            : document.Appointment!.Recurrence!.Exceptions.Where(exception => exception.Description != null).ToArray();

    /// <summary>
    /// Prepares the changed occurrences for a message that is sent without their embedded items. They keep their own text in an
    /// update, unless a new one replaces the text of the meeting.
    /// </summary>
    /// <returns>Whether an occurrence had a text that the message does not have.</returns>
    internal static bool SeparateOccurrences(EmailDocument source, OutlookAppointment meeting, bool keepText) {
        if (!HasUsableTypedRecurrence(meeting.Recurrence) || !HasUsableTypedRecurrence(source.Appointment!.Recurrence)) return false;
        OutlookTimeZoneDefinition? timeZone = ResolveSeriesTimeZone(source.Appointment, source.Appointment.Recurrence!, out _);
        bool isLost = false;
        foreach (OutlookRecurrenceException exception in meeting.Recurrence!.Exceptions) {
            bool isKnown = TryGetDescription(source, timeZone, exception, out string? description);
            // Outlook can store the text of the series again.
            bool isRepeated = isKnown && exception.Description == null &&
                CollapseWhitespace(description ?? string.Empty) == CollapseWhitespace(GetPlainText(source.Body) ?? string.Empty);
            isLost |= isKnown ? !isRepeated && !keepText : exception.HasExceptionalBody;
            exception.Description = isKnown && !isRepeated && keepText ? description ?? string.Empty : null;
            if (exception.HasExceptionalBody) exception.HasExceptionalBody = false;
            // Its attachments are in the embedded item too, and its color is for the calendar of one person.
            if (exception.HasAttachments.HasValue) exception.HasAttachments = null;
            if (exception.AppointmentColor.HasValue) exception.AppointmentColor = null;
        }
        return isLost;
    }

    /// <summary>Tells whether the draft of an update has the text of every changed occurrence that the calendar describes on its own.</summary>
    private static bool KeepsOccurrenceDescriptions(CalendarItem? item, EmailDocument draft) {
        if (item == null || draft.Appointment?.Recurrence is not { } recurrence) return false;
        int described = item.Overrides.Where(component => !IsCancelled(component) && GetOwnDescription(ToProperties(component), item.Properties) != null)
            .Select(component => component.GetFirstProperty("RECURRENCE-ID")?.Value).Distinct().Count();
        return recurrence.Exceptions.Count(exception => exception.Description != null) >= described;
    }
}
