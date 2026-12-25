using System.Net;
using OfficeIMO.Email.Store;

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

    /// <summary>Reads the calendar a message about a meeting came with. A message made in code or read from Outlook's format has none.</summary>
    internal static CalendarItem? ReadMeeting(EmailDocument document) =>
        FindSemanticAttachment(document) is { } attachment && ReadCalendar(attachment) is { } calendar ? CalendarItem.Find(calendar) : null;

    private static IcsDocument? ReadCalendar(EmailAttachment attachment) {
        if (EmailAttachmentContent.ReadOrNull(attachment, long.MaxValue) is not { } content) return null;
        attachment.ContentTypeParameters.TryGetValue("charset", out string? charset);
        try {
            return IcsDocument.Parse(MimeTextCodec.DecodeText(content, charset, new List<EmailDiagnostic>(), "calendar").TrimStart('\uFEFF'));
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
            return null;
        }
    }

    /// <summary>
    /// Takes the description from the calendar when the text of its message says something else. A mail often says when the meeting
    /// takes place, which is wrong in an update. Returns false when the message has the description itself.
    /// </summary>
    internal static bool TryUseCalendarDescription(EmailDocument message, CalendarItem? item, EmailBody target) {
        if (item == null) return false;
        string? description = UnescapeOrNull(GetValue(item.Properties, "DESCRIPTION"));
        if (description != null && string.Equals(CollapseWhitespace(description), CollapseWhitespace(message.Body.Text ?? string.Empty), StringComparison.Ordinal)) return false;
        target.Html = GetHtmlDescription(item.Properties);
        target.Text = description ?? (target.Html == null ? null : EmailStoreSearchText.HtmlToText(target.Html, int.MaxValue));
        return true;
    }

    /// <summary>
    /// Adds the links a calendar has outside of its description, like the one to join an online meeting. An appointment has no other
    /// place for them.
    /// </summary>
    /// <returns>The names of the properties that are links only, so the text has all of them.</returns>
    internal static HashSet<string> KeepCalendarLinks(CalendarItem item, EmailDocument target) {
        var kept = new HashSet<string>(StringComparer.Ordinal);
        var others = new HashSet<string>(StringComparer.Ordinal);
        foreach (IcsProperty property in item.Properties) {
            string[] links = CalendarComparison.FindLinks(property).ToArray();
            (links.Length > 0 ? kept : others).Add(property.Name);
            foreach (string link in links) {
                if (!CalendarComparison.IsLinkIn(target.Body.Text + "\n" + target.Appointment!.Location, link))
                    target.Body.Text = string.IsNullOrWhiteSpace(target.Body.Text) ? link : target.Body.Text!.TrimEnd() + "\r\n\r\n" + link;
                if (target.Body.Html is not { } html || CalendarComparison.IsLinkIn(WebUtility.HtmlDecode(html) + "\n" + target.Appointment!.Location, link)) continue;
                string encoded = WebUtility.HtmlEncode(link);
                int end = html.LastIndexOf("</body", StringComparison.OrdinalIgnoreCase);
                target.Body.Html = html.Insert(end < 0 ? html.Length : end, string.Concat("<p><a href=\"", encoded, "\">", encoded, "</a></p>"));
            }
        }
        kept.ExceptWith(others);
        return kept;
    }

    /// <summary>Tells whether an attachment is the calendar of this meeting, or a copy of it, and not a calendar of something else.</summary>
    internal static bool IsCalendarOfMeeting(EmailDocument message, EmailAttachment attachment) {
        if (ReferenceEquals(attachment, FindSemanticAttachment(message))) return true;
        if (!string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase) &&
            !string.Equals(attachment.ContentType, "application/ics", StringComparison.OrdinalIgnoreCase) &&
            attachment.FileName?.EndsWith(".ics", StringComparison.OrdinalIgnoreCase) != true) return false;
        ContentLineComponent[] items = ReadCalendar(attachment)?.Calendars.SelectMany(calendar => calendar.Components)
            .Where(component => component.Name.ToUpperInvariant() is "VEVENT" or "VTODO").ToArray() ?? Array.Empty<ContentLineComponent>();
        string uid = Normalize(GetUid(message))!;
        return items.Length > 0 && items.All(component => Normalize(component.GetFirstProperty("UID")?.Value) == uid);

        // An identifier made by Outlook can be written in more than one way.
        static string? Normalize(string? value) => string.IsNullOrWhiteSpace(value) ? null : OutlookMeetingIdentity.GetUid(OutlookMeetingIdentity.Create(value!.Trim()));
    }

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
