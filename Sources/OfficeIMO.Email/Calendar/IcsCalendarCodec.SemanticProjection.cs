namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    // PidLidAppointmentStateFlags, MS-OXOCAL 2.2.1.10.
    private const int MeetingFlag = 1;
    private const int ReceivedFlag = 2;
    private const int CancelledFlag = 4;
    private const int TentativeBusyStatus = 1;
    private const int BusyBusyStatus = 2;
    private const int WorkingElsewhereBusyStatus = 4;

    /// <summary>Reads a calendar as the appointment or task of the document. The text comes from a message unless limits are given.</summary>
    internal static bool TryProject(string text, EmailDocument document, IList<EmailDiagnostic> diagnostics,
        string location, string? mimeMethod = null, ContentLineLoadOptions? limits = null) {
        IcsDocument calendar;
        try {
            calendar = IcsDocument.Parse(text.TrimStart('\uFEFF'), limits);
        } catch (Exception exception) when (exception is InvalidDataException or OfficeLimitExceededException) {
            diagnostics.Add(exception is OfficeLimitExceededException limit
                ? EmailLimit.PartNotRead("EMAIL_ICALENDAR_LIMIT_EXCEEDED", limit, "calendar", "appointment or task", location)
                : new EmailDiagnostic("EMAIL_ICALENDAR_PARSE_INVALID", exception.Message, OfficeDiagnosticSeverity.Warning, location));
            document.MimeSemanticProjectionIsIncomplete = true;
            return false;
        }
        CalendarItem? item = CalendarItem.Find(calendar);
        if (item == null) {
            document.MimeSemanticProjectionIsIncomplete = true;
            return false;
        }
        int projectionDiagnosticStart = diagnostics.Count;
        string? calendarMethod = GetValue(ToProperties(item.Root), "METHOD");
        string method = (string.IsNullOrWhiteSpace(calendarMethod) ? mimeMethod : calendarMethod)?.Trim().ToUpperInvariant() ?? string.Empty;
        if (!string.IsNullOrWhiteSpace(calendarMethod) && !string.IsNullOrWhiteSpace(mimeMethod) &&
            !string.Equals(calendarMethod!.Trim(), mimeMethod!.Trim(), StringComparison.OrdinalIgnoreCase)) Lose(document, "METHOD");
        ReportLosses(calendar, item, method, document);
        var zones = new IcsCalendarZones(calendar);
        if (item.IsEvent) ProjectEvent(item, document, zones, diagnostics, location, method);
        else ProjectTask(item, document, zones, diagnostics, location);
        ProjectRecurrence(item, document, zones, diagnostics, location);
        foreach (EmailDiagnostic diagnostic in diagnostics.Skip(projectionDiagnosticStart)) {
            if (diagnostic.Code == "EMAIL_ICALENDAR_TIMEZONE_UNRESOLVED") Lose(document, "TZID");
            else if (diagnostic.Code == "EMAIL_ICALENDAR_FLOATING_TIME") Lose(document, "a time without a time zone");
            else if (diagnostic.Code == "EMAIL_ICALENDAR_DATE_INVALID") Lose(document, "an invalid date");
        }
        return true;
    }

    private static void ProjectEvent(CalendarItem item, EmailDocument document, IcsCalendarZones zones,
        IList<EmailDiagnostic> diagnostics, string location, string method) {
        IReadOnlyList<IcsProperty> properties = item.Properties;
        bool isResponse = method == "REPLY" || method == "COUNTER";
        OutlookAppointment appointment = document.Appointment ??= new OutlookAppointment();
        document.OutlookItemKind = OutlookItemKind.Appointment;
        document.MessageClass = MessageClassForMethod(method, properties);
        ApplyCommon(properties, document);
        ApplyMeetingIdentity(item, document, zones);

        appointment.Start = ParseDate(GetProperty(properties, "DTSTART"), diagnostics, location, out _, zones);
        bool allDay = IsAllDay(item);
        appointment.End = ParseDate(GetProperty(properties, "DTEND"), diagnostics, location, out _, zones);
        appointment.IsAllDay = allDay;
        appointment.Location = Unescape(GetValue(properties, "LOCATION"));
        appointment.Sequence = ParseInt(GetValue(properties, "SEQUENCE"));
        appointment.IsRecurring = GetProperty(properties, "RRULE") != null;
        appointment.RecurrencePattern = GetValue(properties, "RRULE");
        string? durationText = GetValue(properties, "DURATION");
        TimeSpan? duration = IcsDurationCodec.Parse(durationText);
        bool incompleteDuration = false;
        if (!appointment.End.HasValue && appointment.Start.HasValue && duration.HasValue) {
            try {
                appointment.End = AddDuration(appointment.Start.Value, durationText!, duration.Value,
                    zones.FindClock(item.Component.GetTemporalValue("DTSTART")?.TimeZoneId));
            } catch (ArgumentOutOfRangeException) {
                IcsDurationCodec.ReportOutOfRange(diagnostics, location);
                incompleteDuration = true;
            }
        } else if (!appointment.End.HasValue && appointment.Start.HasValue && allDay &&
            appointment.Start.Value.Date < DateTime.MaxValue.Date) {
            // RFC 5545 section 3.6.1: an event that starts on a date and has no end lasts one day.
            appointment.End = appointment.Start.Value.AddDays(1);
        }
        TimeSpan? effectiveDuration = appointment.Start.HasValue && appointment.End.HasValue
            ? appointment.End.Value - appointment.Start.Value
            : duration;
        appointment.DurationMinutes = effectiveDuration.HasValue
            ? IcsDurationCodec.ToWholeMinutes(effectiveDuration.Value, diagnostics, location, ref incompleteDuration)
            : null;
        if (incompleteDuration) Lose(document, "DURATION");
        ApplyTimeZones(item, document, zones, diagnostics, location);

        string? status = GetValue(properties, "STATUS")?.Trim();
        bool isTentative = string.Equals(status, "TENTATIVE", StringComparison.OrdinalIgnoreCase);
        appointment.BusyStatus = ReadBusyStatus(properties);
        if (isTentative && appointment.BusyStatus != TentativeBusyStatus) Lose(document, "STATUS");
        appointment.NotAllowPropose = ParseBoolean(GetValue(properties, "X-MICROSOFT-DISALLOW-COUNTER"));
        appointment.MeetingStatus = ParseInt(GetValue(properties, "X-OFFICEIMO-MEETING-STATUS")) ??
            GetMeetingStatus(method, status, properties.Any(property => property.Name == "ATTENDEE"));
        appointment.ResponseStatus = ParseInt(GetValue(properties, "X-OFFICEIMO-RESPONSE-STATUS"));
        appointment.ClientIntentFlags = ParseInt(GetValue(properties, "X-OFFICEIMO-CLIENT-INTENT"));
        appointment.TimeZoneDescription = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-TIMEZONE-DESCRIPTION"));
        ApplyReminder(item, appointment.Reminder, appointment.Start, appointment.End, document, diagnostics, location);
        ProjectMeetingCommunication(properties, document, zones, diagnostics, location, method);

        if (isResponse) {
            ApplyResponder(properties, document);
            return;
        }
        if (GetProperty(properties, "ORGANIZER") == null && document.From != null && (appointment.MeetingStatus & MeetingFlag) != 0)
            Lose(document, "a meeting without ORGANIZER");
        string[] required = GetAttendees(properties, optional: false).ToArray();
        string[] optional = GetAttendees(properties, optional: true).ToArray();
        appointment.RequiredAttendees = required.Length == 0 ? null : string.Join("; ", required);
        appointment.OptionalAttendees = optional.Length == 0 ? null : string.Join("; ", optional);
        appointment.AllAttendees = required.Concat(optional).Any()
            ? string.Join("; ", required.Concat(optional))
            : null;
        ApplyOrganizer(properties, document, appointment);
        AddAttendeeRecipients(properties, document, method);
    }

    /// <summary>Days and weeks keep the clock time when the UTC offset changes, and hours are added after them as exact time.</summary>
    private static DateTimeOffset AddDuration(DateTimeOffset start, string text, TimeSpan duration, IcsClock? clock) {
        DateTimeOffset exact = start.Add(duration);
        if (clock == null || !IcsSpan.TryRead(text, out IcsSpan span)) return exact;
        long end = span.GetEnd(clock, start.DateTime, start.UtcTicks);
        return ToDateTimeOffset(clock.ToLocal(end), end);
    }

    /// <summary>
    /// Outlook reads an all-day item as midnight in its time zone. The date has no zone, so the item names UTC, where its
    /// stored times are midnight.
    /// </summary>
    private static void ApplyTimeZones(CalendarItem item, EmailDocument document, IcsCalendarZones zones,
        IList<EmailDiagnostic> diagnostics, string location) {
        OutlookAppointment appointment = document.Appointment!;
        IcsTemporalValue? start = item.Component.GetTemporalValue("DTSTART");
        if (!start.HasValue || !appointment.Start.HasValue) return;
        bool isSeries = appointment.IsRecurring == true;
        if (start.Value.Kind == IcsTemporalValueKind.Date || isSeries && start.Value.Kind == IcsTemporalValueKind.UtcDateTime) {
            appointment.StartTimeZone = OutlookTimeZoneRules.CreateUtc();
            appointment.EndTimeZone = OutlookTimeZoneRules.CreateUtc();
            if (isSeries) appointment.RecurrenceTimeZone = OutlookTimeZoneRules.CreateUtc();
            return;
        }
        long first = appointment.Start.Value.UtcTicks;
        long last = Math.Max(first, appointment.End?.UtcTicks ?? first);
        appointment.StartTimeZone = Create(start.Value.TimeZoneId, isSeries ? null : last);
        IcsTemporalValue? end = item.Component.GetTemporalValue("DTEND");
        appointment.EndTimeZone = end.HasValue && !string.Equals(end.Value.TimeZoneId, start.Value.TimeZoneId, StringComparison.OrdinalIgnoreCase)
            ? Create(end.Value.TimeZoneId, last)
            : Create(start.Value.TimeZoneId, isSeries ? null : last);
        if (isSeries) appointment.RecurrenceTimeZone = Create(start.Value.TimeZoneId, null);

        OutlookTimeZoneDefinition? Create(string? id, long? latest) {
            IcsClock? clock = zones.FindClock(id);
            if (clock == null) return null;
            foreach (ContentLineComponent component in item.Overrides) {
                IcsTemporalValue? changed = component.GetTemporalValue("DTSTART");
                if (changed.HasValue) first = Math.Min(first, clock.Resolve(changed.Value.Value).UtcTicks);
            }
            OutlookTimeZoneDefinition? definition = OutlookTimeZoneRules.TryCreate(clock, id!, first, latest);
            if (definition != null) return definition;
            Lose(document, "VTIMEZONE");
            if (diagnostics.All(diagnostic => diagnostic.Code != "EMAIL_ICALENDAR_TIMEZONE_PROJECTION_UNSUPPORTED")) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_TIMEZONE_PROJECTION_UNSUPPORTED",
                    "The time zone changes its offset in a way that Outlook's yearly rules cannot express; the times are kept in UTC.",
                    OfficeDiagnosticSeverity.Warning, location + "/VTIMEZONE", OfficeConversionLossKind.Approximation));
            }
            return null;
        }
    }

    private static int? GetMeetingStatus(string method, string? status, bool hasAttendees) {
        int cancelled = string.Equals(status, "CANCELLED", StringComparison.OrdinalIgnoreCase) || method == "CANCEL" ? CancelledFlag : 0;
        if (method == "REQUEST" || method == "CANCEL") return MeetingFlag | ReceivedFlag | cancelled;
        if (method == "REPLY" || method == "COUNTER") return null;
        return hasAttendees ? MeetingFlag | cancelled : cancelled;
    }

    /// <summary>All messages about one meeting share the identifier made from its UID (MS-OXCICAL 2.1.3.1.1.20.26).</summary>
    private static void ApplyMeetingIdentity(CalendarItem item, EmailDocument document, IcsCalendarZones zones) {
        string? uid = GetUid(item.Properties);
        if (uid == null) return;
        OutlookAppointment appointment = document.Appointment!;
        DateTime? occurrence = null;
        IcsTemporalValue? recurrenceId = item.Component.GetTemporalValue("RECURRENCE-ID");
        if (recurrenceId.HasValue) {
            IcsTemporalValue id = recurrenceId.Value;
            string? series = item.Component.GetTemporalValue("DTSTART")?.TimeZoneId;
            long? utc = id.Kind == IcsTemporalValueKind.Date ? id.Value.Ticks : zones.FindClock(id)?.Resolve(id.Value).UtcTicks;
            // The identifier holds the date in the time zone of the series.
            occurrence = id.Kind == IcsTemporalValueKind.UtcDateTime && utc.HasValue && zones.FindClock(series) is IcsClock clock
                ? clock.ToLocal(utc.Value).Date
                : id.Value.Date;
            if (utc.HasValue) document.Mapi.Set(ExceptionReplaceTime, new DateTimeOffset(utc.Value, TimeSpan.Zero));
        }
        appointment.CleanGlobalObjectId = OutlookMeetingIdentity.Create(uid);
        appointment.GlobalObjectId = OutlookMeetingIdentity.Create(uid, occurrence);
    }

    private static void ProjectMeetingCommunication(IReadOnlyList<IcsProperty> properties, EmailDocument document,
        IcsCalendarZones zones, IList<EmailDiagnostic> diagnostics, string location, string method) {
        OutlookMeetingCommunicationKind kind = GetCommunicationKind(method, document.MessageClass);
        if (kind == OutlookMeetingCommunicationKind.None) return;
        bool isResponse = method == "REPLY" || method == "COUNTER";
        DateTimeOffset? timestamp = ReadDate("DTSTAMP");
        OutlookMeetingCommunication communication = document.MeetingCommunication ??= new OutlookMeetingCommunication();
        communication.Kind = kind;
        communication.RequestTypeValue = ParseInt(GetValue(properties, "X-OFFICEIMO-MEETING-TYPE"));
        communication.IntendedBusyStatus = ParseBusyStatus(GetValue(properties, "X-MICROSOFT-CDO-INTENDEDSTATUS")) ??
            (string.Equals(GetValue(properties, "STATUS")?.Trim(), "TENTATIVE", StringComparison.OrdinalIgnoreCase) ? TentativeBusyStatus : (int?)null);
        communication.OwnerCriticalChange = ReadDate("X-MICROSOFT-CDO-OWNER-CRITICAL-CHANGE") ?? (isResponse ? null : timestamp);
        communication.AttendeeCriticalChange = ReadDate("X-MICROSOFT-CDO-ATTENDEE-CRITICAL-CHANGE") ?? (isResponse ? timestamp : null);
        communication.IsSilent = ParseBoolean(GetValue(properties, "X-OFFICEIMO-SILENT-RESPONSE"));
        communication.ReplyAt = ReadDate("X-MICROSOFT-CDO-REPLYTIME");
        communication.ReplyName = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-REPLY-NAME"));
        if (method != "COUNTER") return;
        // The event of a counter-proposal has the proposed times; the scheduled ones are extensions when they are known.
        OutlookAppointment appointment = document.Appointment!;
        communication.IsCounterProposal = true;
        communication.ProposedStart = appointment.Start;
        communication.ProposedEnd = appointment.End;
        communication.ProposedDurationMinutes = appointment.DurationMinutes;
        appointment.Start = ReadDate("X-MS-OLK-ORIGINALSTART") ?? appointment.Start;
        appointment.End = ReadDate("X-MS-OLK-ORIGINALEND") ?? appointment.End;
        if (appointment.Start.HasValue && appointment.End.HasValue)
            appointment.DurationMinutes = (int)Math.Min(int.MaxValue, (appointment.End.Value - appointment.Start.Value).TotalMinutes);

        DateTimeOffset? ReadDate(string name) => ParseDate(GetProperty(properties, name), diagnostics, location, out _, zones);
    }

    private static OutlookMeetingCommunicationKind GetCommunicationKind(string method, string? messageClass) {
        if (method == "REQUEST") return OutlookMeetingCommunicationKind.RequestOrUpdate;
        if (method == "CANCEL") return OutlookMeetingCommunicationKind.Cancellation;
        if (method != "REPLY" && method != "COUNTER") return OutlookMeetingCommunicationKind.None;
        return messageClass == TentativeResponseClass ? OutlookMeetingCommunicationKind.ResponseTentative
            : messageClass == DeclinedResponseClass ? OutlookMeetingCommunicationKind.ResponseDeclined
            : OutlookMeetingCommunicationKind.ResponseAccepted;
    }

    /// <summary>In a response the one attendee is the sender and the organizer is the addressee (RFC 5546 section 3.2.3).</summary>
    private static void ApplyResponder(IReadOnlyList<IcsProperty> properties, EmailDocument document) {
        IcsProperty? attendee = GetProperty(properties, "ATTENDEE");
        EmailAddress? responder = ToAddress(attendee);
        if (responder != null) {
            if (document.From == null) document.From = responder;
            else if (!IsSameMailbox(document.From, responder)) Lose(document, "ATTENDEE");
            else if (!TryShareName(document.From, responder)) Lose(document, "ATTENDEE;CN");
        }
        EmailAddress? organizer = ToAddress(GetProperty(properties, "ORGANIZER"));
        if (organizer == null) return;
        EmailRecipient? addressee = document.Recipients.FirstOrDefault(recipient => IsSameMailbox(recipient.Address, organizer));
        if (addressee == null && document.Recipients.Any(recipient => recipient.Kind == EmailRecipientKind.To)) Lose(document, "ORGANIZER");
        else if (addressee == null) document.RecipientList.Add(new EmailRecipient(EmailRecipientKind.To, organizer));
        else {
            if (!TryShareName(addressee.Address, organizer)) Lose(document, "ORGANIZER;CN");
            if (addressee != document.Recipients.FirstOrDefault(recipient => recipient.Kind == EmailRecipientKind.To))
                document.Mapi.Set(OrganizerAlias, organizer.Address!);
        }
    }

    /// <summary>Tells whether one name serves both, taking the other one when a name is missing or only repeats the address.</summary>
    private static bool TryShareName(EmailAddress address, EmailAddress other) {
        if (!HasName(other) || string.Equals(address.DisplayName, other.DisplayName, StringComparison.Ordinal)) return true;
        if (HasName(address)) return false;
        address.DisplayName = other.DisplayName;
        return true;

        static bool HasName(EmailAddress value) => !string.IsNullOrWhiteSpace(value.DisplayName) &&
            !string.Equals(value.DisplayName, value.Address, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>A calendar service often sends the invitation, so the organizer can differ from the sender of the message.</summary>
    private static void ApplyOrganizer(IReadOnlyList<IcsProperty> properties, EmailDocument document, OutlookAppointment appointment) {
        IcsProperty? property = GetProperty(properties, "ORGANIZER");
        EmailAddress? organizer = ToAddress(property);
        if (organizer == null) return;
        if (document.From == null) document.From = organizer;
        else if (!IsSameMailbox(document.From, organizer) || !TryShareName(document.From, organizer)) appointment.Organizer = organizer;
        // Without attendees Outlook has no meeting that could have an organizer, only the address of one.
        if (((appointment.MeetingStatus ?? 0) & MeetingFlag) == 0) document.Mapi.Set(OrganizerAlias, organizer.Address!);

        // Naming the author as Sender too tells a delegate from anybody else who passed the meeting on.
        bool isFromOther = HasSeparateOrganizer(document);
        if (!property!.Parameters.TryGetValue("SENT-BY", out string? value)) {
            if (isFromOther && IsSameMailbox(document.Sender, document.From)) document.Sender = null;
            return;
        }
        EmailAddress? sentBy = StripMailTo(value) is string address ? new EmailAddress(address) : null;
        if (sentBy == null || isFromOther && !IsSameMailbox(document.From, sentBy)) Lose(document, "ORGANIZER;SENT-BY");
        else if (document.Sender == null) document.Sender = isFromOther ? document.From : sentBy;
        else if (!IsSameMailbox(document.Sender, sentBy)) Lose(document, "ORGANIZER;SENT-BY");
    }

    private static EmailAddress? ToAddress(IcsProperty? property) {
        string? address = StripMailTo(property?.Value);
        if (string.IsNullOrWhiteSpace(address)) return null;
        property!.Parameters.TryGetValue("CN", out string? name);
        return new EmailAddress(address!, name);
    }

    private static bool IsSameMailbox(EmailAddress? left, EmailAddress? right) => left != null && right != null &&
        string.Equals(EmailSmtpAddress.Normalize(left) ?? left.Address, EmailSmtpAddress.Normalize(right) ?? right.Address,
            StringComparison.OrdinalIgnoreCase);

    private static void ProjectTask(CalendarItem item, EmailDocument document, IcsCalendarZones zones,
        IList<EmailDiagnostic> diagnostics, string location) {
        IReadOnlyList<IcsProperty> properties = item.Properties;
        OutlookTask task = document.Task ??= new OutlookTask();
        document.OutlookItemKind = OutlookItemKind.Task;
        document.MessageClass = "IPM.Task";
        ApplyCommon(properties, document);
        string? uid = GetUid(properties);
        if (uid != null) {
            if (document.MessageId == null) document.MessageId = uid;
            else if (!string.Equals(document.MessageId.Trim().Trim('<', '>'), uid, StringComparison.Ordinal)) Lose(document, "UID");
        }
        task.Start = ParseDate(GetProperty(properties, "DTSTART"), diagnostics, location, out _, zones);
        task.Due = ParseDate(GetProperty(properties, "DUE"), diagnostics, location, out _, zones);
        task.CompletedAt = ParseDate(GetProperty(properties, "COMPLETED"), diagnostics, location, out _, zones);
        if (OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(GetValue(properties, "PERCENT-COMPLETE"), NumberStyles.Float, CultureInfo.InvariantCulture, out double percent)) task.PercentComplete = percent / 100d;
        string? status = GetValue(properties, "STATUS");
        task.IsComplete = string.Equals(status, "COMPLETED", StringComparison.OrdinalIgnoreCase);
        task.Status = ParseTaskStatus(status);
        EmailAddress? organizer = ToAddress(GetProperty(properties, "ORGANIZER"));
        task.Owner = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-TASK-OWNER")) ?? organizer?.Address;
        if (organizer != null) {
            if (document.From == null) document.From = organizer;
            else if (!IsSameMailbox(document.From, organizer)) Lose(document, "ORGANIZER");
            else if (string.IsNullOrWhiteSpace(document.From.DisplayName)) document.From.DisplayName = organizer.DisplayName;
            else if (!string.IsNullOrWhiteSpace(organizer.DisplayName) &&
                !string.Equals(document.From.DisplayName, organizer.DisplayName, StringComparison.Ordinal)) Lose(document, "ORGANIZER;CN");
        }
        task.IsRecurring = GetProperty(properties, "RRULE") != null;
        TimeSpan? standardDuration = IcsDurationCodec.Parse(GetValue(properties, "DURATION"));
        task.EstimatedEffort = IcsDurationCodec.Parse(GetValue(properties, "X-OFFICEIMO-ESTIMATED-EFFORT"));
        task.ActualEffort = IcsDurationCodec.Parse(GetValue(properties, "X-OFFICEIMO-ACTUAL-EFFORT"));
        bool incompleteEffort = false;
        if (task.EstimatedEffort.HasValue) IcsDurationCodec.ToWholeMinutes(task.EstimatedEffort.Value,
            diagnostics, location, ref incompleteEffort);
        if (task.ActualEffort.HasValue) IcsDurationCodec.ToWholeMinutes(task.ActualEffort.Value,
            diagnostics, location, ref incompleteEffort);
        if (!task.Due.HasValue && standardDuration.HasValue) {
            if (task.Start.HasValue) {
                try {
                    task.Due = task.Start.Value.Add(standardDuration.Value);
                } catch (ArgumentOutOfRangeException) {
                    IcsDurationCodec.ReportOutOfRange(diagnostics, location);
                    incompleteEffort = true;
                }
            } else {
                diagnostics.Add(new EmailDiagnostic("EMAIL_ICALENDAR_TASK_DURATION_START_REQUIRED",
                    "A VTODO duration cannot be projected to a due date without DTSTART.",
                    OfficeDiagnosticSeverity.Warning, location));
                incompleteEffort = true;
            }
        }
        if (incompleteEffort) Lose(document, "DURATION");
        task.SendUpdates = ParseBoolean(GetValue(properties, "X-OFFICEIMO-SEND-UPDATES"));
        task.SendStatusOnComplete = ParseBoolean(GetValue(properties, "X-OFFICEIMO-SEND-STATUS-ON-COMPLETE"));
        task.Ownership = ParseInt(GetValue(properties, "X-OFFICEIMO-OWNERSHIP"));
        task.AcceptanceState = ParseInt(GetValue(properties, "X-OFFICEIMO-ACCEPTANCE-STATE"));
        task.Version = ParseInt(GetValue(properties, "X-OFFICEIMO-TASK-VERSION"));
        task.State = ParseInt(GetValue(properties, "X-OFFICEIMO-TASK-STATE"));
        task.Assigner = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-ASSIGNER"));
        task.IsTeamTask = ParseBoolean(GetValue(properties, "X-OFFICEIMO-TEAM-TASK"));
        task.Ordinal = ParseInt(GetValue(properties, "X-OFFICEIMO-ORDINAL"));
        task.CommonStart = ParseDate(GetProperty(properties, "X-OFFICEIMO-COMMON-START"), diagnostics, location, out _);
        task.CommonEnd = ParseDate(GetProperty(properties, "X-OFFICEIMO-COMMON-END"), diagnostics, location, out _);
        task.Mode = ParseInt(GetValue(properties, "X-OFFICEIMO-TASK-MODE"));
        task.ToDoOrdinalDate = ParseDate(GetProperty(properties, "X-OFFICEIMO-TODO-ORDINAL-DATE"),
            diagnostics, location, out _);
        task.ToDoSubOrdinal = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-TODO-SUBORDINAL"));
        task.BillingInformation = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-BILLING-INFORMATION"));
        task.Mileage = UnescapeOrNull(GetValue(properties, "X-OFFICEIMO-MILEAGE"));
        foreach (IcsProperty property in properties.Where(property => property.Name == "CONTACT")) {
            task.Contacts.Add(Unescape(property.Value));
        }
        foreach (IcsProperty property in properties.Where(property => property.Name == "X-OFFICEIMO-COMPANY")) {
            task.Companies.Add(Unescape(property.Value));
        }
        ReportTaskDateLosses(properties, task, document);
        AddAttendeeRecipients(properties, document, GetValue(ToProperties(item.Root), "METHOD")?.Trim().ToUpperInvariant() ?? string.Empty);
        ApplyReminder(item, task.Reminder, task.Start, task.Due, document, diagnostics, location);
    }

    /// <summary>Outlook keeps the dates of a task as midnight UTC, so a time at midnight looks like a date.</summary>
    private static void ReportTaskDateLosses(IReadOnlyList<IcsProperty> properties, OutlookTask task, EmailDocument document) {
        bool isDate = HasOnlyDates(task) && !properties.Any(property => property.Name == "RRULE");
        foreach (IcsProperty property in properties.Where(property => property.Name is "DTSTART" or "DUE")) {
            if (IsDateOnly(property) == isDate) continue;
            if (isDate) document.CalendarAdjustments |= CalendarAdjustments.TaskTime;
            else Lose(document, property.Name + ";VALUE=DATE");
        }
    }

    private static bool HasOnlyDates(OutlookTask task) => IsMidnight(task.Start) && IsMidnight(task.Due);

    private static bool IsMidnight(DateTimeOffset? value) => !value.HasValue || value.Value.UtcDateTime.TimeOfDay == TimeSpan.Zero;

    private static void ApplyCommon(IReadOnlyList<IcsProperty> properties, EmailDocument document) {
        ApplySummary(UnescapeOrNull(GetValue(properties, "SUMMARY")), document);
        string? description = UnescapeOrNull(GetValue(properties, "DESCRIPTION"));
        document.MimeSemanticSourceHasTextBody |= description != null;
        string? text = document.Body.Text;
        if (description != null) {
            if (document.Body.Text == null) document.Body.Text = description;
            else if (!ContainsText(document.Body.Text, description)) Lose(document, "DESCRIPTION");
        }
        if (!string.IsNullOrWhiteSpace(text) && (description == null || ContainsText(text!, description) &&
            CollapseWhitespace(text!) != CollapseWhitespace(description))) document.CalendarAdjustments |= CalendarAdjustments.Description;
        int? calendarSensitivity = ParseCalendarSensitivity(GetValue(properties, "CLASS"));
        if (calendarSensitivity.HasValue) document.MessageMetadata.Sensitivity = calendarSensitivity;
        EmailMessageImportance? importance = ParseImportance(properties);
        if (importance.HasValue) {
            if (document.MessageMetadata.Importance is null or EmailMessageImportance.Normal) document.MessageMetadata.Importance = importance;
            else if (importance != EmailMessageImportance.Normal && importance != document.MessageMetadata.Importance) Lose(document, "PRIORITY");
        }
        if (document.Date == null || !IsMeetingMessage(document)) {
            // A meeting message is as old as its mail. Any other item is as old as its calendar entry says.
            document.MessageMetadata.CreatedDate ??= ReadTimestamp("CREATED");
            document.MessageMetadata.ModifiedDate ??= ReadTimestamp("LAST-MODIFIED") ?? ReadTimestamp("DTSTAMP");
        }
        HashSet<string>? categories = null;
        foreach (IcsProperty property in properties.Where(property => property.Name == "CATEGORIES")) {
            categories ??= new HashSet<string>(document.MessageMetadata.Categories, StringComparer.OrdinalIgnoreCase);
            foreach (string category in SplitEscapedValues(property.Value, ',')) {
                if (!string.IsNullOrWhiteSpace(category) && !categories.Contains(category)) {
                    document.MessageMetadata.Categories.Add(category);
                    // The collection keeps the name trimmed.
                    categories.Add(category.Trim());
                }
            }
        }

        DateTimeOffset? ReadTimestamp(string name) => ParseUtc(GetValue(properties, name));
    }

    private static DateTimeOffset? ParseUtc(string? text) => DateTimeOffset.TryParseExact(text?.Trim(), "yyyyMMdd'T'HHmmss'Z'",
        CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out DateTimeOffset value) ? value : null;

    /// <summary>
    /// The message's own subject wins, for example "Accepted: Planning" over the event's "Planning". Outlook keeps the part
    /// without the prefix as well, so nothing is lost while the subject has that form.
    /// </summary>
    private static void ApplySummary(string? summary, EmailDocument document) {
        if (summary == null && !string.IsNullOrWhiteSpace(document.Subject)) document.CalendarAdjustments |= CalendarAdjustments.Summary;
        if (summary == null || string.Equals(document.Subject, summary, StringComparison.Ordinal)) return;
        if (string.IsNullOrWhiteSpace(document.Subject)) {
            document.Subject = summary;
            return;
        }
        string? previous = document.MessageMetadata.NormalizedSubject;
        document.MessageMetadata.NormalizedSubject = summary;
        if (string.Equals(GetSummary(document), summary, StringComparison.Ordinal)) return;
        document.MessageMetadata.NormalizedSubject = previous;
        Lose(document, "SUMMARY");
    }

    /// <summary>Gets the subject of the meeting from the subject of a message about it.</summary>
    private static string? GetSummary(EmailDocument document) {
        string? subject = document.Subject;
        string? normalized = document.MessageMetadata.NormalizedSubject;
        if (subject == null || string.IsNullOrWhiteSpace(normalized) || !IsMeetingMessage(document)) return subject;
        return subject.EndsWith(": " + normalized, StringComparison.Ordinal) ||
            // Google writes "Invitation: Planning @ Mon 7 Dec 2026 (ann@example.com)".
            subject.IndexOf(": " + normalized + " @ ", StringComparison.Ordinal) >= 0 ? normalized : subject;
    }

    private static bool ContainsText(string text, string part) =>
        CollapseWhitespace(text).IndexOf(CollapseWhitespace(part), StringComparison.Ordinal) >= 0;

    private static string CollapseWhitespace(string text) =>
        string.Join(" ", text.Split((char[]?)null, StringSplitOptions.RemoveEmptyEntries));

    private static string? GetUid(IReadOnlyList<IcsProperty> properties) => UnescapeOrNull(GetValue(properties, "UID"))?.Trim();
}
