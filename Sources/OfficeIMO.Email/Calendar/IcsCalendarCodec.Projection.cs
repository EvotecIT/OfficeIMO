namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    /// <summary>Records about the calendar entry itself. Outlook writes its own.</summary>
    private static readonly HashSet<string> BookkeepingProperties = new HashSet<string>(StringComparer.Ordinal) {
        "CREATED", "DTSTAMP", "LAST-MODIFIED",
        "X-APPLE-CREATOR-IDENTITY", "X-APPLE-CREATOR-TEAM-IDENTITY", "X-APPLE-TRAVEL-ADVISORY-BEHAVIOR",
        "X-LIC-ERROR", "X-MICROSOFT-CDO-APPT-SEQUENCE", "X-MICROSOFT-CDO-INSTTYPE", "X-MICROSOFT-CDO-OWNERAPPTID",
        "X-MICROSOFT-SCHEDULINGSERVICEUPDATEURL", "X-MICROSOFT-SKYPETEAMSPROPERTIES",
        "X-MS-OLK-ALLOWEXTERNCHECK", "X-MS-OLK-APPTLASTSEQUENCE", "X-MS-OLK-APPTSEQTIME", "X-MS-OLK-AUTOFILLLOCATION",
        "X-MS-OLK-AUTOSTARTCHECK", "X-MS-OLK-CONFCHECK", "X-MS-OLK-CONFTYPE", "X-MS-OLK-FORCEINSPECTOROPEN"
    };

    private static readonly string[] BookkeepingPrefixes = { "X-MOZ-", "X-ZIMBRA-" };

    /// <summary>Records something the Outlook model has no place for, so saving to an Outlook format can name it.</summary>
    private static void Lose(EmailDocument document, string name) {
        document.MimeSemanticProjectionIsIncomplete = true;
        List<string> losses = document.MimeSemanticProjectionLosses ??= new List<string>();
        if (!losses.Contains(name)) losses.Add(name);
    }

    /// <summary>
    /// Names what makes the times of the item differ from those of its calendar. It is only used when comparing them shows that
    /// they do.
    /// </summary>
    private static void Explain(EmailDocument document, string cause) {
        List<string>? causes = document.CalendarSource?.Causes;
        if (causes != null && !causes.Contains(cause)) causes.Add(cause);
    }

    private static bool IsBookkeeping(string name) => BookkeepingProperties.Contains(name) || HasBookkeepingPrefix(name);

    private static bool HasBookkeepingPrefix(string name) {
        foreach (string prefix in BookkeepingPrefixes) {
            if (name.StartsWith(prefix, StringComparison.Ordinal)) return true;
        }
        return false;
    }

    /// <summary>
    /// Exchange and Apple repeat some properties in their own form, or write one to say that they have nothing to add.
    /// </summary>
    private static bool IsRepeatedElsewhere(IcsProperty property, IReadOnlyList<IcsProperty> properties, CalendarItem item) {
        string value = property.Value.Trim();
        switch (property.Name) {
            case "COMMENT":
                return string.IsNullOrWhiteSpace(ContentLineText.Unescape(value));
            case "X-APPLE-STRUCTURED-LOCATION":
                // The place in LOCATION once more, for a map.
                return !string.IsNullOrWhiteSpace(GetValue(properties, "LOCATION"));
            case "X-APPLE-EWS-BUSYSTATUS":
                return ParseBusyStatus(value) == (ReadBusyStatus(properties) ?? BusyBusyStatus);
            case "X-MICROSOFT-DONOTFORWARDMEETING":
                return ParseBoolean(value) == false;
            case "X-MICROSOFT-CDO-ALLDAYEVENT":
                return ParseBoolean(value) != true || IsAllDay(item);
            case "X-MICROSOFT-LOCATIONS":
                string place = ContentLineText.Unescape(GetValue(properties, "LOCATION")).Trim();
                return value == "[]" || place.Length > 0 && ContentLineText.Unescape(value).IndexOf(place, StringComparison.Ordinal) >= 0;
            case "X-MS-OLK-SENDER":
                // Outlook also writes it when the organizer sent the meeting.
                return StripMailTo(value) is { } sender && string.Equals(sender, StripMailTo(GetValue(properties, "ORGANIZER")), StringComparison.OrdinalIgnoreCase);
            case "X-MICROSOFT-REQUESTEDATTENDANCEMODE":
                return value == "DEFAULT";
            default:
                return false;
        }
    }

    /// <summary>Tells whether the event is made of whole days, as dates or as Outlook writes them, from midnight to midnight.</summary>
    private static bool IsAllDay(CalendarItem item) => IsAllDay(item.Component, item.Properties);

    private static bool IsAllDay(ContentLineComponent component, IReadOnlyList<IcsProperty> properties) {
        IcsTemporalValue? start = component.GetTemporalValue("DTSTART");
        if (start?.Kind == IcsTemporalValueKind.Date) return true;
        IcsTemporalValue? end = component.GetTemporalValue("DTEND");
        return ParseBoolean(GetValue(properties, "X-MICROSOFT-CDO-ALLDAYEVENT")) == true &&
            start.HasValue && start.Value.Value.TimeOfDay == TimeSpan.Zero &&
            end.HasValue && end.Value.Value.TimeOfDay == TimeSpan.Zero && end.Value.Value > start.Value.Value;
    }

    /// <summary>Scheduling servers and calendar programs add parameters about delivery, and a language tag for the text.</summary>
    private static bool IsBookkeepingParameter(string name, string value) =>
        value.Length == 0 || name == "LANGUAGE" || name == "X-LIC-ERROR" || name == "X-NUM-GUESTS" && value == "0" ||
        name.StartsWith("SCHEDULE-", StringComparison.Ordinal) || name.StartsWith("X-CALENDARSERVER-", StringComparison.Ordinal) ||
        HasBookkeepingPrefix(name);

    private static bool IsCalendarDateProperty(string name) => name is "DTSTART" or "DTEND" or "DUE" or "COMPLETED" or "EXDATE" or
        "RECURRENCE-ID" or "X-OFFICEIMO-COMMON-START" or "X-OFFICEIMO-COMMON-END" or "X-OFFICEIMO-TODO-ORDINAL-DATE" or
        "X-OFFICEIMO-REMINDER-TIME" or "X-OFFICEIMO-REMINDER-SIGNAL-TIME";

    private static bool IsDateOnly(IcsProperty property) {
        if (property.Parameters.TryGetValue("VALUE", out string? valueType) &&
            valueType.Equals("DATE", StringComparison.OrdinalIgnoreCase)) return true;
        string value = property.Value.Trim();
        return value.Length == 8 && value.All(character => character >= '0' && character <= '9');
    }

    private static bool IsUnprojectableCalendarAddress(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return true;
        string address = value!.Trim();
        if (!address.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) return true;
        string mailbox = address.Substring(7);
        return mailbox.Length == 0 || mailbox.IndexOf('?') >= 0 || mailbox.IndexOf('#') >= 0;
    }

    private static bool IsStoreProjectableMethod(string method) =>
        method is "" or "PUBLISH" or "REQUEST" or "REPLY" or "CANCEL" or "COUNTER";

    private static bool IsStoreProjectableTaskMethod(string method) => method is "" or "PUBLISH" or "REQUEST";

    private static bool IsCanceled(ContentLineComponent component) =>
        string.Equals(component.GetFirstProperty("STATUS")?.Value.Trim(), "CANCELLED", StringComparison.OrdinalIgnoreCase);

    /// <summary>The event or task a message is about, with the changed occurrences of its series.</summary>
    internal sealed class CalendarItem {
        private string? _description;

        private CalendarItem(IcsDocument calendar, ContentLineComponent root, ContentLineComponent component, IReadOnlyList<ContentLineComponent> overrides) {
            Calendar = calendar;
            Root = root;
            Component = component;
            Overrides = overrides;
            Properties = ToProperties(component);
        }

        internal IcsDocument Calendar { get; }
        internal ContentLineComponent Root { get; }
        internal ContentLineComponent Component { get; }
        internal IReadOnlyList<ContentLineComponent> Overrides { get; }
        internal IReadOnlyList<IcsProperty> Properties { get; }
        /// <summary>The text of the meeting, to compare the one of a changed occurrence with.</summary>
        internal string Description => _description ??= CalendarComparison.NormalizeText(ReadDescription(Properties) ?? string.Empty);
        internal bool IsEvent => string.Equals(Component.Name, "VEVENT", StringComparison.OrdinalIgnoreCase);

        /// <summary>The first event or task decides. Its series can follow a changed occurrence in the file.</summary>
        internal static CalendarItem? Find(IcsDocument calendar) {
            (ContentLineComponent Root, ContentLineComponent Component)[] items = calendar.Calendars.SelectMany(root => root.Components
                .Where(component => string.Equals(component.Name, "VEVENT", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(component.Name, "VTODO", StringComparison.OrdinalIgnoreCase))
                .Select(component => (root, component))).ToArray();
            if (items.Length == 0) return null;
            string? uid = items[0].Component.GetFirstProperty("UID")?.Value;
            (ContentLineComponent Root, ContentLineComponent Component)[] related = string.IsNullOrWhiteSpace(uid)
                ? new[] { items[0] }
                : items.Where(item => string.Equals(item.Component.Name, items[0].Component.Name, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(item.Component.GetFirstProperty("UID")?.Value, uid, StringComparison.Ordinal)).ToArray();
            int series = Array.FindIndex(related, item => item.Component.GetFirstProperty("RECURRENCE-ID") == null);
            if (series < 0) return new CalendarItem(calendar, items[0].Root, items[0].Component, Array.Empty<ContentLineComponent>());
            return new CalendarItem(calendar, related[series].Root, related[series].Component, related.Select(item => item.Component)
                .Where(component => component.GetFirstProperty("RECURRENCE-ID") != null).ToArray());
        }
    }
}
