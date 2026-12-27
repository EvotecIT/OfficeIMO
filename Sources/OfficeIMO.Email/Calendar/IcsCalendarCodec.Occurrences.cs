using System.Text.RegularExpressions;

namespace OfficeIMO.Email;

/// <summary>What Outlook stores for a changed occurrence outside of the pattern of its series.</summary>
internal static partial class IcsCalendarCodec {
    private const string DescriptionOfOccurrence = "DESCRIPTION" + OfChangedOccurrence;

    /// <summary>Tells whether the calendar says everything about a changed occurrence that Outlook does.</summary>
    private static bool WritesOccurrence(EmailDocument document, OccurrenceDescriptions descriptions, OutlookRecurrenceException exception) {
        // The type repeats that the series is a meeting. Only an occurrence that was cancelled alone says something else. It does
        // not take place, so its details do not matter.
        if (IsCanceledAlone(document, exception)) return true;
        if (exception.HasAttachments == true || exception.AppointmentColor.HasValue) return false;
        return !exception.HasExceptionalBody || descriptions.TryGet(exception, out _);
    }

    /// <summary>Tells whether an occurrence was cancelled while its series still takes place.</summary>
    private static bool IsCanceledAlone(EmailDocument document, OutlookRecurrenceException exception) => (exception.MeetingType & CancelledFlag) > 0 &&
        GetMethod(document) != "CANCEL" && !((document.Appointment!.MeetingStatus & CancelledFlag) > 0);

    /// <summary>Gets the texts that changed occurrences have of their own. Outlook keeps each in an embedded item.</summary>
    private sealed class OccurrenceDescriptions {
        private readonly EmailDocument _document;
        private readonly OutlookTimeZoneDefinition? _timeZone;
        private Dictionary<DateTime, EmailDocument>? _items;

        internal OccurrenceDescriptions(EmailDocument document, OutlookTimeZoneDefinition? timeZone) {
            _document = document;
            _timeZone = timeZone;
        }

        private bool IsAllDay => _document.Appointment!.IsAllDay == true;

        internal bool TryGet(OutlookRecurrenceException exception, out string? description) {
            description = exception.Description;
            if (description != null || !exception.HasExceptionalBody) return description != null;
            if (!(_items ??= FindItems()).TryGetValue(IsAllDay ? exception.OriginalStart.Date : exception.OriginalStart, out EmailDocument? item)) return false;
            description = GetPlainText(item.Body);
            return true;
        }

        private Dictionary<DateTime, EmailDocument> FindItems() {
            var items = new Dictionary<DateTime, EmailDocument>();
            foreach (EmailAttachment attachment in _document.Attachments) {
                if (attachment.EmbeddedDocument is not { } item || item.Mapi.GetNullableValue(ExceptionReplaceTime) is not DateTimeOffset replaced) continue;
                DateTime local = ToEventTime(replaced, _timeZone).Value;
                if (IsAllDay) local = local.Date;
                if (!items.ContainsKey(local)) items.Add(local, item);
            }
            return items;
        }
    }

    /// <summary>Gets the text of a changed occurrence in a calendar when it is not the one of its series. An empty one says that it has none.</summary>
    private static string? GetOwnDescription(IReadOnlyList<IcsProperty> occurrence, CalendarItem series) {
        string? text = ReadDescription(occurrence);
        return text == null || CalendarComparison.NormalizeText(text) == series.Description ? null : text;
    }

    private static string? ReadDescription(IReadOnlyList<IcsProperty> properties) {
        string? text = GetProperty(properties, "DESCRIPTION") is IcsProperty description ? ContentLineText.Unescape(description.Value) : null;
        if (!string.IsNullOrWhiteSpace(text) || GetHtmlDescription(properties) is not { } html) return text;
        try {
            return GetPlainText(html);
        } catch (RegexMatchTimeoutException) {
            return text;
        }
    }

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
        var descriptions = new OccurrenceDescriptions(source, timeZone);
        string? series = null;
        bool isLost = false;
        foreach (OutlookRecurrenceException exception in meeting.Recurrence!.Exceptions) {
            bool isKnown = descriptions.TryGet(exception, out string? description);
            // Outlook can store the text of the series again.
            bool isRepeated = isKnown && exception.Description == null &&
                CollapseWhitespace(description ?? string.Empty) == (series ??= CollapseWhitespace(GetPlainText(source.Body) ?? string.Empty));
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
        int described = FindEffectiveOverrides(item, new IcsCalendarZones(item.Calendar))
            .Count(component => !IsCanceled(component) && GetOwnDescription(ToProperties(component), item) != null);
        return recurrence.Exceptions.Count(exception => exception.Description != null) >= described;
    }
}
