namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static readonly HashSet<string> ProjectedEventProperties = new HashSet<string>(StringComparer.Ordinal) {
        "ATTENDEE", "CATEGORIES", "CLASS", "DESCRIPTION", "DTEND", "DTSTART", "DURATION", "EXDATE", "LOCATION", "ORGANIZER",
        "PRIORITY", "RECURRENCE-ID", "RRULE", "SEQUENCE", "STATUS", "SUMMARY", "TRANSP", "UID"
    };

    private static readonly HashSet<string> ProjectedTaskProperties = new HashSet<string>(StringComparer.Ordinal) {
        "ATTENDEE", "CATEGORIES", "CLASS", "COMPLETED", "CONTACT", "DESCRIPTION", "DTSTART", "DUE", "DURATION", "EXDATE", "ORGANIZER",
        "PERCENT-COMPLETE", "PRIORITY", "RRULE", "STATUS", "SUMMARY", "UID"
    };

    /// <summary>Records about the calendar entry itself. Outlook writes its own.</summary>
    private static readonly HashSet<string> BookkeepingProperties = new HashSet<string>(StringComparer.Ordinal) {
        "CREATED", "DTSTAMP", "LAST-MODIFIED",
        "X-LIC-ERROR", "X-MICROSOFT-CDO-APPT-SEQUENCE", "X-MICROSOFT-CDO-INSTTYPE", "X-MICROSOFT-CDO-OWNERAPPTID",
        "X-MICROSOFT-SCHEDULINGSERVICEUPDATEURL", "X-MICROSOFT-SKYPETEAMSPROPERTIES",
        "X-MS-OLK-ALLOWEXTERNCHECK", "X-MS-OLK-APPTLASTSEQUENCE", "X-MS-OLK-APPTSEQTIME", "X-MS-OLK-AUTOFILLLOCATION",
        "X-MS-OLK-AUTOSTARTCHECK", "X-MS-OLK-CONFCHECK", "X-MS-OLK-CONFTYPE", "X-MS-OLK-FORCEINSPECTOROPEN"
    };

    private static readonly string[] BookkeepingPrefixes = { "X-MOZ-", "X-ZIMBRA-" };

    private static readonly HashSet<string> RepeatableProjectedCalendarProperties = new HashSet<string>(StringComparer.Ordinal) {
        "ATTENDEE", "CATEGORIES", "CONTACT", "EXDATE", "RRULE", "X-OFFICEIMO-COMPANY"
    };

    private static readonly HashSet<string> ProjectedCalendarExtensions = new HashSet<string>(StringComparer.Ordinal) {
        "X-MICROSOFT-CDO-ATTENDEE-CRITICAL-CHANGE", "X-MICROSOFT-CDO-BUSYSTATUS", "X-MICROSOFT-CDO-IMPORTANCE",
        "X-MICROSOFT-CDO-INTENDEDSTATUS", "X-MICROSOFT-CDO-OWNER-CRITICAL-CHANGE", "X-MICROSOFT-CDO-REPLYTIME",
        "X-MICROSOFT-DISALLOW-COUNTER", "X-MICROSOFT-ISRESPONSEREQUESTED",
        "X-OFFICEIMO-ACCEPTANCE-STATE", "X-OFFICEIMO-ACTUAL-EFFORT", "X-OFFICEIMO-ASSIGNER",
        "X-OFFICEIMO-BILLING-INFORMATION", "X-OFFICEIMO-CLIENT-INTENT", "X-OFFICEIMO-COMMON-END",
        "X-OFFICEIMO-COMMON-START", "X-OFFICEIMO-COMPANY", "X-OFFICEIMO-ESTIMATED-EFFORT",
        "X-OFFICEIMO-MEETING-STATUS", "X-OFFICEIMO-MEETING-TYPE", "X-OFFICEIMO-MILEAGE", "X-OFFICEIMO-ORDINAL",
        "X-OFFICEIMO-OWNERSHIP", "X-OFFICEIMO-REMINDER-SET", "X-OFFICEIMO-REMINDER-SIGNAL-TIME",
        "X-OFFICEIMO-REMINDER-TIME", "X-OFFICEIMO-REPLY-NAME", "X-OFFICEIMO-RESPONSE-STATUS",
        "X-OFFICEIMO-SEND-STATUS-ON-COMPLETE", "X-OFFICEIMO-SEND-UPDATES", "X-OFFICEIMO-SILENT-RESPONSE", "X-OFFICEIMO-TASK-MODE",
        "X-OFFICEIMO-TASK-OWNER", "X-OFFICEIMO-TASK-STATE", "X-OFFICEIMO-TASK-VERSION",
        "X-OFFICEIMO-TEAM-TASK", "X-OFFICEIMO-TIMEZONE-DESCRIPTION",
        "X-OFFICEIMO-TODO-ORDINAL-DATE", "X-OFFICEIMO-TODO-SUBORDINAL"
    };

    /// <summary>Records something the Outlook model has no place for, so saving to an Outlook format can name it.</summary>
    private static void Lose(EmailDocument document, string name) {
        document.MimeSemanticProjectionIsIncomplete = true;
        List<string> losses = document.MimeSemanticProjectionLosses ??= new List<string>();
        if (!losses.Contains(name)) losses.Add(name);
    }

    private static void ReportLosses(IcsDocument calendar, CalendarItem item, string method, EmailDocument document) {
        if (calendar.Calendars.Count != 1) Lose(document, "another VCALENDAR");
        ContentLineProperty[] versions = item.Root.GetProperties("VERSION").ToArray();
        if (versions.Length != 1 || versions[0].Value.Trim() != "2.0") Lose(document, "VERSION");
        string? scale = item.Root.GetFirstProperty("CALSCALE")?.Value.Trim();
        if (scale != null && !scale.Equals("GREGORIAN", StringComparison.OrdinalIgnoreCase)) Lose(document, "CALSCALE");
        if (item.IsEvent ? !IsStoreProjectableMethod(method) : !IsStoreProjectableTaskMethod(method)) Lose(document, "METHOD:" + method);
        foreach (ContentLineComponent component in calendar.Calendars.SelectMany(root => root.Components)) {
            string name = component.Name.ToUpperInvariant();
            if (ReferenceEquals(component, item.Component) || name == "VTIMEZONE" || item.Overrides.Contains(component)) continue;
            Lose(document, name == item.Component.Name.ToUpperInvariant() ? "another " + name : name);
        }

        IReadOnlyList<IcsProperty> properties = item.Properties;
        foreach (IcsProperty property in properties) ReportPropertyLosses(property, item, document);
        foreach (IGrouping<string, IcsProperty> group in properties.Where(property => IsProjected(property.Name, item.IsEvent) &&
                     !RepeatableProjectedCalendarProperties.Contains(property.Name)).GroupBy(property => property.Name)) {
            if (group.Skip(1).Any()) Lose(document, "another " + group.Key);
        }
        if (HasDuplicateAttendeeAddresses(properties)) Lose(document, "another ATTENDEE with the same address");
        if (IsResponse(method)) ReportResponseLosses(properties, document);
        else ReportRecipientLosses(properties, method, document);
        foreach (ContentLineComponent component in item.Component.Components) {
            if (!string.Equals(component.Name, "VALARM", StringComparison.OrdinalIgnoreCase)) Lose(document, component.Name.ToUpperInvariant());
        }

        if (item.IsEvent) {
            if (GetProperty(properties, "DTSTART") == null) Lose(document, "an event without DTSTART");
        } else {
            // A task keeps no scheduling state, so the attendees decide which method it is written with.
            bool hasRecipients = HasCalendarRecipients(document) || properties.Any(property => property.Name == "ATTENDEE");
            if (hasRecipients != (method == "REQUEST")) Lose(document, "METHOD");
        }
        ReportOccurrenceLosses(item, document);
    }

    /// <summary>An Outlook response is the answer of its sender, and always one of three.</summary>
    private static void ReportResponseLosses(IReadOnlyList<IcsProperty> properties, EmailDocument document) {
        IcsProperty[] attendees = properties.Where(property => property.Name == "ATTENDEE").ToArray();
        if (attendees.Length == 0) Lose(document, "a response without ATTENDEE");
        else if (attendees.Length > 1) Lose(document, "another ATTENDEE");
        else if (!attendees[0].Parameters.TryGetValue("PARTSTAT", out string? status) || !ParseParticipation(status).HasValue)
            Lose(document, "a response without an answer in PARTSTAT");
        if (GetProperty(properties, "ORGANIZER")?.Parameters.ContainsKey("SENT-BY") == true) Lose(document, "ORGANIZER;SENT-BY");
    }

    /// <summary>Outlook takes the recipients of a meeting as its attendees, so others cannot stay apart from them.</summary>
    private static void ReportRecipientLosses(IReadOnlyList<IcsProperty> properties, string method, EmailDocument document) {
        EmailAddress[] attendees = properties.Where(property => property.Name == "ATTENDEE").Select(ToAddress)
            .Where(address => address != null).Select(address => address!).ToArray();
        if (attendees.Length == 0 && method != "REQUEST" && method != "CANCEL") return;
        EmailAddress? organizer = ToAddress(GetProperty(properties, "ORGANIZER"));
        foreach (EmailRecipient recipient in document.Recipients) {
            bool isAttendee = attendees.Any(attendee => IsSameMailbox(attendee, recipient.Address));
            if (recipient.Kind == EmailRecipientKind.Bcc) {
                if (isAttendee) Lose(document, "an ATTENDEE who is a Bcc recipient");
            } else if (IsCalendarRecipient(recipient) && !isAttendee) {
                if (IsSameMailbox(organizer, recipient.Address)) recipient.Mapi.Set(RecipientFlags, SendableRecipient | OrganizerRecipient);
                else Lose(document, "a recipient who is not an ATTENDEE");
            }
        }
    }

    private static bool IsProjected(string name, bool isEvent) =>
        (isEvent ? ProjectedEventProperties : ProjectedTaskProperties).Contains(name) || ProjectedCalendarExtensions.Contains(name);

    private static bool IsBookkeeping(string name) => BookkeepingProperties.Contains(name) ||
        BookkeepingPrefixes.Any(prefix => name.StartsWith(prefix, StringComparison.Ordinal));

    private static void ReportPropertyLosses(IcsProperty property, CalendarItem item, EmailDocument document) {
        string name = property.Name;
        if (IsBookkeeping(name)) return;
        if (name == "X-ALT-DESC" && item.Properties.Any(other => other.Name == "DESCRIPTION")) return; // The same text as HTML.
        if (name == "SEQUENCE" && !item.IsEvent && property.Value.Trim() == "0") return;
        if (IsRepeatedElsewhere(property, item)) return;
        if (!IsProjected(name, item.IsEvent)) {
            if (!IsRepeatedInText(property, item)) Lose(document, name);
            return;
        }
        switch (name) {
            case "ATTENDEE":
                ReportAttendeeLosses(property, item, document);
                return;
            case "ORGANIZER":
                if (IsUnprojectableCalendarAddress(property.Value)) Lose(document, name);
                ReportParameterLosses(property, document, item.IsEvent ? new[] { "CN", "SENT-BY" } : new[] { "CN" });
                return;
            case "CLASS":
                if (!ParseCalendarSensitivity(property.Value).HasValue) Lose(document, name);
                break;
            case "STATUS":
                if (item.IsEvent ? property.Value.Trim().ToUpperInvariant() is not ("CONFIRMED" or "TENTATIVE" or "CANCELLED")
                        : !ParseTaskStatus(property.Value.Trim()).HasValue) Lose(document, name);
                break;
            case "PRIORITY":
                // Outlook has three levels, written as 1, 5 and 9. 0 says that there is none.
                if (property.Value.Trim() is not ("0" or "1" or "5" or "9") || property.Value.Trim() != "0" &&
                    ParseImportance(item.Properties) != ParseImportance(new[] { property })) Lose(document, name);
                break;
            case "TRANSP":
                int? transparency = ParseTransparency(property.Value.Trim());
                int? busyStatus = ReadBusyStatus(item.Properties);
                if (!transparency.HasValue || busyStatus != WorkingElsewhereBusyStatus && transparency == 0 != (busyStatus == 0)) Lose(document, name);
                break;
            case "COMPLETED":
                if (IsDateOnly(property)) Lose(document, name + ";VALUE=DATE");
                break;
        }
        ReportParameterLosses(property, document, IsCalendarDateProperty(name) ? new[] { "TZID", "VALUE", "RANGE" } : new[] { "VALUE" });
    }

    /// <summary>
    /// Services add the link to an online meeting as a property of its own and also in the text people read, or leave it empty.
    /// </summary>
    private static bool IsRepeatedInText(IcsProperty property, CalendarItem item) {
        string value = property.Value.Trim();
        if (property.Name != "URL" && !property.Name.StartsWith("X-", StringComparison.Ordinal)) return false;
        return value.Length == 0 || value.IndexOf("://", StringComparison.Ordinal) > 0 &&
            (Unescape(GetValue(item.Properties, "DESCRIPTION")).IndexOf(value, StringComparison.Ordinal) >= 0 ||
             Unescape(GetValue(item.Properties, "LOCATION")).IndexOf(value, StringComparison.Ordinal) >= 0);
    }

    /// <summary>
    /// Exchange repeats some properties in its own form, or writes one to say that it has nothing to add. A counter-proposal
    /// also carries the times it wants to change.
    /// </summary>
    private static bool IsRepeatedElsewhere(IcsProperty property, CalendarItem item) {
        string value = property.Value.Trim();
        switch (property.Name) {
            case "COMMENT":
                return string.IsNullOrWhiteSpace(Unescape(value));
            case "X-MICROSOFT-CDO-ALLDAYEVENT":
                return ParseBoolean(value) != true || IsAllDay(item);
            case "X-MICROSOFT-LOCATIONS":
                string place = Unescape(GetValue(item.Properties, "LOCATION")).Trim();
                return value == "[]" || place.Length > 0 && Unescape(value).IndexOf(place, StringComparison.Ordinal) >= 0;
            case "X-MICROSOFT-REQUESTEDATTENDANCEMODE":
                return value == "DEFAULT";
            case "X-MS-OLK-ORIGINALSTART":
            case "X-MS-OLK-ORIGINALEND":
                return string.Equals(item.Root.GetFirstProperty("METHOD")?.Value.Trim(), "COUNTER", StringComparison.OrdinalIgnoreCase);
            default:
                return false;
        }
    }

    /// <summary>Tells whether the event is made of whole days, as dates or as Outlook writes them, from midnight to midnight.</summary>
    private static bool IsAllDay(CalendarItem item) {
        IcsTemporalValue? start = item.Component.GetTemporalValue("DTSTART");
        if (start?.Kind == IcsTemporalValueKind.Date) return true;
        IcsTemporalValue? end = item.Component.GetTemporalValue("DTEND");
        return ParseBoolean(GetValue(item.Properties, "X-MICROSOFT-CDO-ALLDAYEVENT")) == true &&
            start.HasValue && start.Value.Value.TimeOfDay == TimeSpan.Zero &&
            end.HasValue && end.Value.Value.TimeOfDay == TimeSpan.Zero && end.Value.Value > start.Value.Value;
    }

    private static void ReportParameterLosses(IcsProperty property, EmailDocument document, string[] projected) {
        foreach (KeyValuePair<string, string> pair in property.Parameters) {
            string parameter = pair.Key.ToUpperInvariant();
            if (projected.Contains(parameter) || IsBookkeepingParameter(parameter, pair.Value.Trim())) continue;
            Lose(document, property.Name + ";" + parameter);
        }
    }

    /// <summary>Scheduling servers and calendar programs add parameters about delivery, and a language tag for the text.</summary>
    private static bool IsBookkeepingParameter(string name, string value) =>
        value.Length == 0 || name == "LANGUAGE" || name == "X-LIC-ERROR" || name == "X-NUM-GUESTS" && value == "0" ||
        name.StartsWith("SCHEDULE-", StringComparison.Ordinal) || name.StartsWith("X-CALENDARSERVER-", StringComparison.Ordinal) ||
        BookkeepingPrefixes.Any(prefix => name.StartsWith(prefix, StringComparison.Ordinal));

    private static bool IsCalendarDateProperty(string name) => name is "DTSTART" or "DTEND" or "DUE" or "COMPLETED" or "EXDATE" or
        "RECURRENCE-ID" or "X-OFFICEIMO-COMMON-START" or "X-OFFICEIMO-COMMON-END" or "X-OFFICEIMO-TODO-ORDINAL-DATE" or
        "X-OFFICEIMO-REMINDER-TIME" or "X-OFFICEIMO-REMINDER-SIGNAL-TIME";

    private static void ReportAttendeeLosses(IcsProperty attendee, CalendarItem item, EmailDocument document) {
        if (IsUnprojectableCalendarAddress(attendee.Value)) Lose(document, "ATTENDEE");
        ReportParameterLosses(attendee, document, new[] { "CN", "CUTYPE", "ROLE", "PARTSTAT", "RSVP", "EMAIL", "X-MS-OLK-RESPTIME" });
        attendee.Parameters.TryGetValue("CUTYPE", out string? type);
        type = type?.ToUpperInvariant();
        if (type is not (null or "INDIVIDUAL" or "UNKNOWN" or "ROOM" or "RESOURCE")) Lose(document, "ATTENDEE;CUTYPE=" + type);
        if (attendee.Parameters.TryGetValue("PARTSTAT", out string? status) && !status.Equals("NEEDS-ACTION", StringComparison.OrdinalIgnoreCase) &&
            !ParseParticipation(status).HasValue) Lose(document, "ATTENDEE;PARTSTAT=" + status.ToUpperInvariant());
        if (attendee.Parameters.TryGetValue("EMAIL", out string? email) &&
            !string.Equals(email, StripMailTo(attendee.Value), StringComparison.OrdinalIgnoreCase)) Lose(document, "ATTENDEE;EMAIL");
        // A room is there and does not take part, whether its role says so or is left out. The organizer is the chair anyway.
        bool isPlace = type is "ROOM" or "RESOURCE";
        if (!attendee.Parameters.TryGetValue("ROLE", out string? role) || role.Equals("REQ-PARTICIPANT", StringComparison.OrdinalIgnoreCase) ||
            role.Equals(isPlace ? "NON-PARTICIPANT" : "OPT-PARTICIPANT", StringComparison.OrdinalIgnoreCase)) return;
        string? organizer = GetProperty(item.Properties, "ORGANIZER")?.Value;
        if (role.Equals("CHAIR", StringComparison.OrdinalIgnoreCase) &&
            string.Equals(StripMailTo(organizer), StripMailTo(attendee.Value), StringComparison.OrdinalIgnoreCase)) return;
        Lose(document, "ATTENDEE;ROLE=" + role.ToUpperInvariant());
    }

    private const string OfChangedOccurrence = " of a changed occurrence";

    /// <summary>An Outlook series keeps the times, subject, location, busy status and reminder of a changed occurrence.</summary>
    private static void ReportOccurrenceLosses(CalendarItem item, EmailDocument document) {
        if (item.Overrides.Count == 0) return;
        if (!item.IsEvent) {
            Lose(document, "RECURRENCE-ID");
            return;
        }
        var series = new HashSet<string>(item.Properties.Select(Describe), StringComparer.Ordinal);
        string[] attendees = item.Properties.Where(property => property.Name == "ATTENDEE").Select(GetMailbox).ToArray();
        foreach (List<IcsProperty> properties in item.Overrides.Where(component => !IsCancelled(component)).Select(ToProperties)) {
            // An occurrence that lists attendees lists all of them. One without any has those of the series.
            string[] own = properties.Where(property => property.Name == "ATTENDEE").Select(GetMailbox).ToArray();
            if (own.Length > 0 && attendees.Except(own, StringComparer.Ordinal).Any()) Lose(document, "ATTENDEE" + OfChangedOccurrence);
            foreach (IcsProperty property in properties) ReportOccurrenceLoss(property);
        }

        void ReportOccurrenceLoss(IcsProperty property) {
            if (property.Name is "UID" or "SEQUENCE" or "DTSTART" or "DTEND" or "DURATION" or "RECURRENCE-ID" or "SUMMARY" or
                "LOCATION" or "TRANSP" or "X-MICROSOFT-CDO-BUSYSTATUS" or "X-MICROSOFT-CDO-INTENDEDSTATUS" ||
                IsBookkeeping(property.Name) || property.Name.StartsWith("X-OFFICEIMO-", StringComparison.Ordinal) ||
                property.Name == "STATUS" && property.Value.Trim().ToUpperInvariant() is "CONFIRMED" or "TENTATIVE" ||
                series.Contains(Describe(property))) return;
            Lose(document, property.Name + OfChangedOccurrence);
        }

        static string GetMailbox(IcsProperty property) => (StripMailTo(property.Value) ?? property.Value.Trim()).ToUpperInvariant();

        static string Describe(IcsProperty property) => property.Name + ":" + (property.Name switch {
            "ATTENDEE" => GetMailbox(property) + string.Concat(property.Parameters.Where(pair => !IsDefaultOfAttendee(pair.Key.ToUpperInvariant(), pair.Value.Trim()))
                .Select(pair => ";" + pair.Key.ToUpperInvariant() + "=" + pair.Value.Trim().ToUpperInvariant()).OrderBy(value => value, StringComparer.Ordinal)),
            "ORGANIZER" => GetMailbox(property),
            _ => property.Value.Trim()
        });

        static bool IsDefaultOfAttendee(string name, string value) => IsBookkeepingParameter(name, value) || name is "EMAIL" or "X-MS-OLK-RESPTIME" ||
            (name + "=" + value).ToUpperInvariant() is "ROLE=REQ-PARTICIPANT" or "PARTSTAT=NEEDS-ACTION" or "CUTYPE=INDIVIDUAL" or "RSVP=FALSE";
    }

    private static bool IsDateOnly(IcsProperty property) {
        if (property.Parameters.TryGetValue("VALUE", out string? valueType) &&
            valueType.Equals("DATE", StringComparison.OrdinalIgnoreCase)) return true;
        string value = property.Value.Trim();
        return value.Length == 8 && value.All(character => character >= '0' && character <= '9');
    }

    private static bool HasDuplicateAttendeeAddresses(IEnumerable<IcsProperty> properties) {
        var addresses = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (IcsProperty attendee in properties.Where(property => property.Name == "ATTENDEE")) {
            string? address = StripMailTo(attendee.Value);
            if (!string.IsNullOrWhiteSpace(address) && !addresses.Add(address!)) return true;
        }
        return false;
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

    private static bool IsCancelled(ContentLineComponent component) =>
        string.Equals(component.GetFirstProperty("STATUS")?.Value.Trim(), "CANCELLED", StringComparison.OrdinalIgnoreCase);

    /// <summary>The event or task a message is about, with the changed occurrences of its series.</summary>
    private sealed class CalendarItem {
        private CalendarItem(ContentLineComponent root, ContentLineComponent component, IReadOnlyList<ContentLineComponent> overrides) {
            Root = root;
            Component = component;
            Overrides = overrides;
            Properties = ToProperties(component);
        }

        internal ContentLineComponent Root { get; }
        internal ContentLineComponent Component { get; }
        internal IReadOnlyList<ContentLineComponent> Overrides { get; }
        internal IReadOnlyList<IcsProperty> Properties { get; }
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
            if (series < 0) return new CalendarItem(items[0].Root, items[0].Component, Array.Empty<ContentLineComponent>());
            return new CalendarItem(related[series].Root, related[series].Component, related.Select(item => item.Component)
                .Where(component => component.GetFirstProperty("RECURRENCE-ID") != null).ToArray());
        }
    }
}
