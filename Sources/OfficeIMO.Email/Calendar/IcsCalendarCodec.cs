namespace OfficeIMO.Email;

internal static partial class IcsCalendarCodec {
    private static readonly DateTimeOffset DeterministicEpoch =
        new DateTimeOffset(1970, 1, 1, 0, 0, 0, TimeSpan.Zero);

    internal static EmailAttachment? FindSemanticAttachment(EmailDocument document) {
        if (document.OutlookItemKind != OutlookItemKind.Appointment &&
            document.OutlookItemKind != OutlookItemKind.Task) return null;
        return document.Attachments.FirstOrDefault(attachment => attachment.IsProjectedSemanticContent &&
            string.Equals(attachment.ContentType, "text/calendar", StringComparison.OrdinalIgnoreCase));
    }

    internal static bool ShouldWriteAsAttachment(EmailAttachment attachment) => !attachment.IsMimeBodyPart;

    internal static EmailAttachment CreateRegeneratedAttachment(EmailDocument document, EmailAttachment source, long maxOutputBytes) {
        byte[] content = Create(document, maxOutputBytes);
        var attachment = new EmailAttachment {
            FileName = source.FileName,
            ContentType = "text/calendar",
            ContentId = source.ContentId,
            ContentLocation = source.ContentLocation,
            IsInline = source.IsInline,
            IsHidden = source.IsHidden,
            RenderingPosition = source.RenderingPosition,
            CreatedDate = source.CreatedDate,
            ModifiedDate = source.ModifiedDate,
            Content = content,
            Length = content.LongLength,
            IsProjectedSemanticContent = true,
            IsMimeAttachment = source.IsMimeAttachment,
            IsMimeBodyPart = false
        };
        foreach (KeyValuePair<string, string> parameter in source.ContentTypeParameters) {
            attachment.ContentTypeParameters[parameter.Key] = parameter.Value;
        }
        attachment.ContentTypeParameters["charset"] = "utf-8";
        attachment.ContentTypeParameters["method"] = GetMethod(document);
        return attachment;
    }

    internal static byte[] Create(EmailDocument document, long maxOutputBytes = long.MaxValue, CancellationToken cancellationToken = default) =>
        Create(document, repeatsSeriesText: true, maxOutputBytes, cancellationToken);

    /// <summary>
    /// Writes the calendar. A calendar for other programs repeats the text of the series in each changed occurrence, which one
    /// that is only read here can leave out.
    /// </summary>
    private static byte[] Create(EmailDocument document, bool repeatsSeriesText, long maxOutputBytes = long.MaxValue, CancellationToken cancellationToken = default) {
        var output = new EmailContentLineOutput(maxOutputBytes, cancellationToken);
        AppendLine(output, "BEGIN:VCALENDAR");
        AppendLine(output, "PRODID:-//Evotec//OfficeIMO.Email//EN");
        AppendLine(output, "VERSION:2.0");
        AppendLine(output, string.Concat("METHOD:", GetMethod(document)));
        if (document.OutlookItemKind == OutlookItemKind.Task) WriteTask(output, document);
        else WriteEvent(output, document, repeatsSeriesText);
        AppendLine(output, "END:VCALENDAR");
        return Encoding.UTF8.GetBytes(output.ToString());
    }

    internal static bool HasOpaqueAppointmentState(EmailDocument document) {
        OutlookAppointment appointment = document.Appointment!;
        if (appointment.Recurrence != null && !HasUsableTypedRecurrence(appointment.Recurrence)) return true;
        if (appointment.RecurrenceState != null && appointment.Recurrence == null) return true;
        // The start and end of a single timed appointment can be written in UTC, which is exact without its time zone.
        // Outlook writes the recurrence type 0 to such appointments.
        if (appointment.Recurrence == null && appointment.IsAllDay != true) {
            return appointment.IsRecurring == true || appointment.RecurrenceType is not (null or 0) ||
                !string.IsNullOrWhiteSpace(appointment.RecurrencePattern);
        }
        if (appointment.TimeZoneStructure != null && appointment.LegacyTimeZone?.StateDecoded != true) return true;
        if (appointment.StartTimeZoneDefinition != null && appointment.StartTimeZone?.StateDecoded != true) return true;
        if (appointment.EndTimeZoneDefinition != null && appointment.EndTimeZone?.StateDecoded != true) return true;
        if (appointment.RecurrenceTimeZoneDefinition != null &&
            appointment.RecurrenceTimeZone?.StateDecoded != true) return true;
        if (appointment.Recurrence == null && OutlookAllDayDates.Find(appointment.Start, appointment.End, appointment) is { IsCertain: false }) return true;
        if (appointment.Recurrence != null) {
            bool dateOnly = appointment.IsAllDay == true;
            OutlookTimeZoneDefinition? timeZone = ResolveSeriesTimeZone(appointment, appointment.Recurrence, out string? timeZoneId);
            var descriptions = new OccurrenceDescriptions(document, timeZone);
            return timeZone == null && timeZoneId != null && !dateOnly ||
                ExportRecurrence(appointment.Recurrence, timeZone, timeZoneId, dateOnly,
                    exception => WritesOccurrence(document, descriptions, exception)).Report.HasLoss;
        }
        return appointment.IsRecurring == true || appointment.RecurrenceType is not (null or 0) ||
            !string.IsNullOrWhiteSpace(appointment.RecurrencePattern);
    }

    private static OutlookRecurrenceIcsExportResult ExportRecurrence(OutlookRecurrence recurrence,
        OutlookTimeZoneDefinition? timeZone, string? timeZoneId, bool dateOnly, Func<OutlookRecurrenceException, bool>? writesExtension = null) =>
        OutlookRecurrenceIcsConverter.Export(recurrence, new OutlookRecurrenceIcsExportOptions {
            TimeZone = timeZone, TimeZoneId = timeZoneId, DateOnly = dateOnly, WritesExtension = writesExtension
        });

    internal static bool HasOpaqueTaskState(OutlookTask task) {
        if (task.Recurrence != null && !HasUsableTypedRecurrence(task.Recurrence)) return true;
        if (task.RecurrenceState != null && task.Recurrence == null) return true;
        if (task.Recurrence != null) {
            OutlookRecurrenceIcsExportResult result = OutlookRecurrenceIcsConverter.Export(task.Recurrence);
            return result.Report.HasLoss;
        }
        return task.IsRecurring == true || task.RecurrenceState != null;
    }

    internal static bool HasUsableTypedRecurrence(OutlookRecurrence? recurrence) => recurrence != null &&
        (recurrence.StateDecoded || recurrence.RawState == null);

    private static void WriteEvent(EmailContentLineOutput output, EmailDocument document, bool repeatsSeriesText) {
        OutlookAppointment appointment = document.Appointment ?? new OutlookAppointment();
        string method = GetMethod(document);
        OutlookMeetingCommunication? proposal = method == "COUNTER" ? document.MeetingCommunication : null;
        DateTimeOffset? start = proposal?.ProposedStart ?? appointment.Start;
        DateTimeOffset? end = proposal == null ? appointment.End : proposal.ProposedEnd;
        int? minutes = proposal == null ? appointment.DurationMinutes : proposal.ProposedDurationMinutes;
        bool isAllDay = appointment.IsAllDay == true;
        OutlookRecurrence? recurrence = proposal == null && HasUsableTypedRecurrence(appointment.Recurrence) ? appointment.Recurrence : null;
        OutlookRecurrenceIcsExportResult? series = null;
        IcsTemporalValue? startValue = null;
        IcsTemporalValue? endValue = null;
        string? length = null;
        IReadOnlyList<IcsRecurrenceOverride> exceptions = Array.Empty<IcsRecurrenceOverride>();
        IReadOnlyList<IcsTemporalValue> excludedDates = Array.Empty<IcsTemporalValue>();
        if (recurrence != null) {
            OutlookTimeZoneDefinition? timeZone = ResolveSeriesTimeZone(appointment, recurrence, out string? timeZoneId);
            series = ExportRecurrence(recurrence, timeZone, timeZoneId, isAllDay);
            TimeSpan duration = isAllDay && recurrence.Duration < TimeSpan.FromDays(1) ? TimeSpan.FromDays(1) : recurrence.Duration;
            DateTime first = GetFirstOccurrence(recurrence);
            startValue = OutlookRecurrenceIcsConverter.ToTemporal(first, timeZoneId, isAllDay);
            // Outlook ends every occurrence at the same clock time. Whole days say so, while DTEND would make each exactly as long.
            SeriesEnds ends = isAllDay ? SeriesEnds.None : SeriesEnds.Find(recurrence, timeZone, startValue.Value);
            // RFC 5546 section 3.2.2: a request cannot say that an occurrence is cancelled, so it leaves it out. A calendar can.
            var canceled = new HashSet<DateTime>(method == "PUBLISH" ? Array.Empty<DateTime>() : recurrence.Exceptions
                .Where(exception => IsCanceledAlone(document, exception)).Select(exception => GetOccurrenceKey(appointment, exception.OriginalStart)));
            ILookup<bool, IcsRecurrenceOverride> changes = series.Exceptions.ToLookup(exception => canceled.Contains(GetOccurrenceKey(appointment, exception.OriginalStart.Value)));
            excludedDates = series.ExcludedDates.Concat(changes[true].Select(exception => exception.OriginalStart)).OrderBy(value => value.Value).ToArray();
            exceptions = changes[false].Concat(ends.Occurrences).OrderBy(exception => exception.OriginalStart.Value).ToArray();
            if (startValue.Value.Kind == IcsTemporalValueKind.ZonedDateTime && duration > TimeSpan.Zero && duration.Ticks % TimeSpan.TicksPerDay == 0)
                length = IcsDurationCodec.Format(duration);
            else if (ends.StartsWithOther) length = FormatExact(duration);
            else endValue = OutlookRecurrenceIcsConverter.ToTemporal(first.Add(duration), timeZoneId, isAllDay);
            WriteTimeZones(output, new[] { startValue }.Concat(exceptions.Select(exception => (IcsTemporalValue?)exception.Start)), timeZone);
        } else if (isAllDay && OutlookAllDayDates.Find(start, end, appointment) is { } dates) {
            // A date without an end is one day. Only the last day of the calendar has no day after it.
            startValue = IcsTemporalValue.Date(dates.First);
            if (dates.After > dates.First) endValue = IcsTemporalValue.Date(dates.After);
            minutes = null;
        } else if (start.HasValue) {
            startValue = ToEventTimes(start.Value, end, appointment, out endValue);
            WriteTimeZones(output, new[] { startValue, endValue }, appointment.StartTimeZone, appointment.EndTimeZone);
        }

        AppendLine(output, "BEGIN:VEVENT");
        WriteCommon(output, document);
        if (recurrence == null) WriteRecurrenceId(output, document, appointment);
        if (startValue.HasValue) AppendTemporal(output, "DTSTART", startValue.Value);
        if (endValue.HasValue) AppendTemporal(output, "DTEND", endValue.Value);
        else if (length != null) AppendLine(output, string.Concat("DURATION:", length));
        else if (startValue.HasValue && minutes.HasValue) AppendLine(output,
            string.Concat("DURATION:", IcsDurationCodec.Format(TimeSpan.FromMinutes(minutes.Value))));
        if (series?.Rule != null) {
            AppendLine(output, string.Concat("RRULE:", series.Rule.ToString()));
            foreach (IcsTemporalValue excluded in excludedDates)
                AppendTemporal(output, "EXDATE", excluded);
        }
        AppendText(output, "LOCATION", GetMeetingLocation(document));
        WriteOnlineMeetingLink(output, document);
        if (appointment.Sequence.HasValue) AppendLine(output, string.Concat("SEQUENCE:",
            appointment.Sequence.Value.ToString(CultureInfo.InvariantCulture)));
        if (appointment.BusyStatus.HasValue) {
            string busy = FormatBusyStatus(appointment.BusyStatus.Value);
            AppendLine(output, string.Concat("X-MICROSOFT-CDO-BUSYSTATUS:", busy));
            AppendLine(output, appointment.BusyStatus.Value == 0 ? "TRANSP:TRANSPARENT" : "TRANSP:OPAQUE");
        }
        if (appointment.NotAllowPropose.HasValue) AppendLine(output,
            string.Concat("X-MICROSOFT-DISALLOW-COUNTER:", appointment.NotAllowPropose.Value ? "TRUE" : "FALSE"));
        WriteMeetingState(output, document, method);
        AppendInteger(output, "X-OFFICEIMO-MEETING-STATUS", appointment.MeetingStatus);
        AppendInteger(output, "X-OFFICEIMO-RESPONSE-STATUS", appointment.ResponseStatus);
        AppendInteger(output, "X-OFFICEIMO-CLIENT-INTENT", appointment.ClientIntentFlags);
        AppendText(output, "X-OFFICEIMO-TIMEZONE-DESCRIPTION", appointment.TimeZoneDescription);
        WriteReminderMetadata(output, appointment.ReminderTime, appointment.ReminderSignalTime);
        WriteOrganizerAndAttendees(output, document);
        WriteAlarm(output, appointment.ReminderIsSet, appointment.ReminderDeltaMinutes,
            appointment.ReminderSignalTime ?? appointment.ReminderTime, GetSummary(document), HasSound(appointment.Reminder));
        AppendLine(output, "END:VEVENT");
        WriteExceptionEvents(output, document, appointment, exceptions, recurrence == null ? null : ResolveSeriesTimeZone(appointment, recurrence, out _), repeatsSeriesText);
    }

    /// <summary>DTSTART is an occurrence even when the rule skips its date, so it has to be the first one of the rule.</summary>
    private static DateTime GetFirstOccurrence(OutlookRecurrence recurrence) {
        try {
            return OutlookRecurrenceExpander.FindFirstOccurrence(recurrence) ?? recurrence.Start;
        } catch (Exception exception) when (exception is InvalidOperationException or ArgumentException or NotSupportedException) {
            return recurrence.Start; // The pattern is incomplete, which its conversion reports.
        }
    }

    /// <summary>Writes the rules of the time zones the values name, each once.</summary>
    private static void WriteTimeZones(EmailContentLineOutput output, IEnumerable<IcsTemporalValue?> values,
        params OutlookTimeZoneDefinition?[] timeZones) {
        foreach (IGrouping<string, IcsTemporalValue> group in values.Where(value => value?.Kind == IcsTemporalValueKind.ZonedDateTime)
                     .Select(value => value!.Value).GroupBy(value => value.TimeZoneId!, StringComparer.OrdinalIgnoreCase)) {
            OutlookTimeZoneDefinition? definition = timeZones.FirstOrDefault(timeZone =>
                string.Equals(AsUsable(timeZone)?.KeyName, group.Key, StringComparison.OrdinalIgnoreCase));
            if (definition != null) WriteTimeZone(output, definition, group.Min(value => value.Value.Year));
        }
    }

    private static void WriteTask(EmailContentLineOutput output, EmailDocument document) {
        OutlookTask task = document.Task ?? new OutlookTask();
        OutlookRecurrence? recurrence = HasUsableTypedRecurrence(task.Recurrence) ? task.Recurrence : null;
        OutlookRecurrenceIcsExportResult? recurrenceExport = recurrence == null ? null :
            ExportRecurrence(recurrence, null, recurrence.TimeZoneId, IsWholeDays(recurrence));
        AppendLine(output, "BEGIN:VTODO");
        WriteCommon(output, document);
        if (recurrence != null) {
            DateTime first = GetFirstOccurrence(recurrence);
            bool isDate = IsWholeDays(recurrence);
            AppendTemporal(output, "DTSTART", OutlookRecurrenceIcsConverter.ToTemporal(first, recurrence.TimeZoneId, isDate));
            if (task.Due.HasValue || recurrence.Duration > TimeSpan.Zero)
                AppendTemporal(output, "DUE", OutlookRecurrenceIcsConverter.ToTemporal(first.Add(recurrence.Duration), recurrence.TimeZoneId, isDate));
        } else {
            bool isDate = HasOnlyDates(task);
            if (task.Start.HasValue) AppendTemporal(output, "DTSTART", ToTaskTime(task.Start.Value, isDate));
            if (task.Due.HasValue) AppendTemporal(output, "DUE", ToTaskTime(task.Due.Value, isDate));
        }
        if (recurrenceExport?.Rule != null) {
            AppendLine(output, string.Concat("RRULE:", recurrenceExport.Rule.ToString()));
            foreach (IcsTemporalValue excluded in recurrenceExport.ExcludedDates)
                AppendTemporal(output, "EXDATE", excluded);
        }
        if (task.CompletedAt.HasValue) AppendLine(output, string.Concat("COMPLETED:", FormatUtc(task.CompletedAt.Value)));
        if (task.PercentComplete.HasValue) AppendLine(output, string.Concat("PERCENT-COMPLETE:",
            Math.Max(0, Math.Min(100, (int)Math.Round(task.PercentComplete.Value * 100d))).ToString(CultureInfo.InvariantCulture)));
        if (task.IsComplete == true || task.Status == 2) AppendLine(output, "STATUS:COMPLETED");
        else if (task.Status == 4) AppendLine(output, "STATUS:CANCELLED");
        else if (task.Status == 1) AppendLine(output, "STATUS:IN-PROCESS");
        else AppendLine(output, "STATUS:NEEDS-ACTION");
        if (task.EstimatedEffort.HasValue) AppendLine(output,
            string.Concat("X-OFFICEIMO-ESTIMATED-EFFORT:", IcsDurationCodec.Format(task.EstimatedEffort.Value)));
        if (!string.IsNullOrWhiteSpace(task.Owner)) {
            if (task.Owner!.IndexOf('@') >= 0) {
                EmailAddress organizer = document.From != null && string.Equals(document.From.Address, task.Owner,
                    StringComparison.OrdinalIgnoreCase) ? document.From : new EmailAddress(task.Owner);
                WriteOrganizer(output, organizer);
            }
            else AppendText(output, "X-OFFICEIMO-TASK-OWNER", task.Owner);
        }
        if (task.ActualEffort.HasValue) AppendLine(output,
            string.Concat("X-OFFICEIMO-ACTUAL-EFFORT:", IcsDurationCodec.Format(task.ActualEffort.Value)));
        AppendBoolean(output, "X-OFFICEIMO-SEND-UPDATES", task.SendUpdates);
        AppendBoolean(output, "X-OFFICEIMO-SEND-STATUS-ON-COMPLETE", task.SendStatusOnComplete);
        AppendInteger(output, "X-OFFICEIMO-OWNERSHIP", task.Ownership);
        AppendInteger(output, "X-OFFICEIMO-ACCEPTANCE-STATE", task.AcceptanceState);
        AppendInteger(output, "X-OFFICEIMO-TASK-VERSION", task.Version);
        AppendInteger(output, "X-OFFICEIMO-TASK-STATE", task.State);
        AppendText(output, "X-OFFICEIMO-ASSIGNER", task.Assigner);
        AppendBoolean(output, "X-OFFICEIMO-TEAM-TASK", task.IsTeamTask);
        AppendInteger(output, "X-OFFICEIMO-ORDINAL", task.Ordinal);
        AppendDateTime(output, "X-OFFICEIMO-COMMON-START", task.CommonStart);
        AppendDateTime(output, "X-OFFICEIMO-COMMON-END", task.CommonEnd);
        AppendInteger(output, "X-OFFICEIMO-TASK-MODE", task.Mode);
        AppendDateTime(output, "X-OFFICEIMO-TODO-ORDINAL-DATE", task.ToDoOrdinalDate);
        AppendText(output, "X-OFFICEIMO-TODO-SUBORDINAL", task.ToDoSubOrdinal);
        AppendText(output, "X-OFFICEIMO-BILLING-INFORMATION", task.BillingInformation);
        AppendText(output, "X-OFFICEIMO-MILEAGE", task.Mileage);
        foreach (string contact in task.Contacts) AppendText(output, "CONTACT", contact);
        foreach (string company in task.Companies) AppendText(output, "X-OFFICEIMO-COMPANY", company);
        WriteReminderMetadata(output, task.ReminderTime, task.ReminderSignalTime);
        WriteAttendees(output, document);
        WriteAlarm(output, task.ReminderIsSet, task.ReminderDeltaMinutes,
            task.ReminderSignalTime ?? task.ReminderTime, document.Subject, HasSound(task.Reminder));
        AppendLine(output, "END:VTODO");
    }

    /// <summary>Outlook repeats a task on dates. Only a task made from a calendar can have times too.</summary>
    private static bool IsWholeDays(OutlookRecurrence recurrence) => recurrence.Start.TimeOfDay == TimeSpan.Zero &&
        recurrence.Duration.Ticks % TimeSpan.TicksPerDay == 0 && (recurrence.TimeZoneId == null || OutlookTimeZoneRules.IsUtcName(recurrence.TimeZoneId));

    /// <summary>
    /// Outlook stores the pattern of a task without a time and the first start and due time next to it, as instants. Together
    /// they are a series in UTC.
    /// </summary>
    internal static void RestoreTaskTimes(OutlookTask task) {
        if (task.Recurrence is not { StateDecoded: true } recurrence || task.RecurrenceState == null || !task.Start.HasValue) return;
        DateTime start = task.Start.Value.UtcDateTime;
        TimeSpan duration = task.Due - task.Start ?? TimeSpan.Zero;
        if (recurrence.Start.Date != start.Date || duration < TimeSpan.Zero) return;
        recurrence.Start = start;
        recurrence.Duration = duration;
        recurrence.TimeZoneId = OutlookTimeZoneRules.UtcKeyName;
        recurrence.AcceptDecodedState(task.RecurrenceState);
    }

    private static IcsTemporalValue ToTaskTime(DateTimeOffset value, bool isDate) =>
        isDate ? IcsTemporalValue.Date(value.UtcDateTime.Date) : IcsTemporalValue.Utc(value.UtcDateTime);

    private static void WriteExceptionEvents(EmailContentLineOutput output, EmailDocument document,
        OutlookAppointment appointment, IReadOnlyList<IcsRecurrenceOverride> exceptions, OutlookTimeZoneDefinition? timeZone, bool repeatsSeriesText) {
        if (exceptions.Count == 0) return;
        string uid = GetUid(document);
        string? location = GetMeetingLocation(document);
        var descriptions = new OccurrenceDescriptions(document, timeZone);
        // The changed occurrences of an all-day series can still have a time.
        ILookup<DateTime, OutlookRecurrenceException> changes = appointment.Recurrence!.Exceptions.ToLookup(value => GetOccurrenceKey(appointment, value.OriginalStart));
        foreach (IcsRecurrenceOverride exception in exceptions) {
            AppendLine(output, "BEGIN:VEVENT");
            AppendText(output, "UID", uid);
            AppendLine(output, string.Concat("DTSTAMP:", FormatUtc(GetTimestamp(document))));
            AppendTemporal(output, "RECURRENCE-ID", exception.OriginalStart);
            AppendTemporal(output, "DTSTART", exception.Start);
            AppendTemporal(output, "DTEND", exception.End);
            if (exception.Subject is { Length: 0 }) AppendLine(output, "SUMMARY:"); // This occurrence has no subject.
            else AppendText(output, "SUMMARY", exception.Subject ?? GetSummary(document));
            OutlookRecurrenceException? changed = changes[GetOccurrenceKey(appointment, exception.OriginalStart.Value)].FirstOrDefault();
            bool isCanceled = changed != null && IsCanceledAlone(document, changed);
            if (changed == null || !descriptions.TryGet(changed, out string? description)) {
                if (repeatsSeriesText) AppendText(output, "DESCRIPTION", document.Body.Text);
            } else if (string.IsNullOrWhiteSpace(description)) AppendLine(output, "DESCRIPTION:"); // This occurrence has no text.
            else AppendText(output, "DESCRIPTION", description);
            WriteClassification(output, document);
            if (exception.Location is { Length: 0 }) AppendLine(output, "LOCATION:"); // This occurrence has no place.
            else AppendText(output, "LOCATION", exception.Location ?? location);
            if (appointment.Sequence.HasValue) AppendLine(output, string.Concat("SEQUENCE:",
                appointment.Sequence.Value.ToString(CultureInfo.InvariantCulture)));
            int? busy = exception.BusyStatus ?? appointment.BusyStatus;
            if (busy.HasValue) {
                AppendLine(output, string.Concat("X-MICROSOFT-CDO-BUSYSTATUS:", FormatBusyStatus(busy.Value)));
                AppendLine(output, busy.Value == 0 ? "TRANSP:TRANSPARENT" : "TRANSP:OPAQUE");
            }
            if (isCanceled) AppendLine(output, "STATUS:CANCELLED");
            WriteOrganizerAndAttendees(output, document);
            if (!isCanceled) WriteAlarm(output, exception.ReminderIsSet ?? appointment.ReminderIsSet,
                exception.ReminderDeltaMinutes ?? appointment.ReminderDeltaMinutes,
                absoluteTime: null, exception.Subject ?? GetSummary(document), HasSound(appointment.Reminder));
            AppendLine(output, "END:VEVENT");
        }
    }

    private static DateTime GetOccurrenceKey(OutlookAppointment appointment, DateTime original) => appointment.IsAllDay == true ? original.Date : original;

    private static void AppendTemporal(EmailContentLineOutput output, string propertyName, IcsTemporalValue value) {
        string name = propertyName;
        string formatted;
        if (value.Kind == IcsTemporalValueKind.Date) {
            name += ";VALUE=DATE";
            formatted = value.Value.ToString("yyyyMMdd", CultureInfo.InvariantCulture);
        } else if (value.Kind == IcsTemporalValueKind.UtcDateTime) {
            formatted = value.Value.ToUniversalTime().ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture);
        } else {
            if (value.Kind == IcsTemporalValueKind.ZonedDateTime)
                name += string.Concat(";TZID=\"", EscapeParameter(value.TimeZoneId!), "\"");
            formatted = value.Value.ToString("yyyyMMdd'T'HHmmss", CultureInfo.InvariantCulture);
        }
        AppendLine(output, string.Concat(name, ":", formatted));
    }

    private static void WriteCommon(EmailContentLineOutput output, EmailDocument document) {
        AppendText(output, "UID", GetUid(document));
        AppendLine(output, string.Concat("DTSTAMP:", FormatUtc(GetTimestamp(document))));
        AppendText(output, "SUMMARY", GetSummary(document));
        AppendText(output, "DESCRIPTION", document.Body.Text);
        WriteClassification(output, document);
    }

    private static void WriteClassification(EmailContentLineOutput output, EmailDocument document) {
        WriteCalendarSensitivity(output, document.MessageMetadata.Sensitivity);
        if (document.MessageMetadata.Importance == EmailMessageImportance.High) AppendLine(output, "PRIORITY:1");
        else if (document.MessageMetadata.Importance == EmailMessageImportance.Low) AppendLine(output, "PRIORITY:9");
        if (document.MessageMetadata.Categories.Count > 0) AppendLine(output, string.Concat("CATEGORIES:",
            string.Join(",", document.MessageMetadata.Categories.Where(category =>
                !string.IsNullOrWhiteSpace(category)).Select(EscapeText))));
    }

    private static void WriteCalendarSensitivity(EmailContentLineOutput output, int? sensitivity) {
        if (sensitivity == 0) AppendLine(output, "CLASS:PUBLIC");
        else if (sensitivity == 3) AppendLine(output, "CLASS:CONFIDENTIAL");
        else if (sensitivity == 1 || sensitivity == 2) AppendLine(output, "CLASS:PRIVATE");
    }

    private static IcsProperty? GetProperty(IEnumerable<IcsProperty> properties, string name) =>
        properties.FirstOrDefault(property => property.Name == name);

    private static string? GetValue(IEnumerable<IcsProperty> properties, string name) => GetProperty(properties, name)?.Value;

    private static string? StripMailTo(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        string result = value!.Trim();
        if (IsUnprojectableCalendarAddress(result)) return null;
        if (!result.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase)) return result;
        string address = result.Substring(7);
        try {
            return Uri.UnescapeDataString(address);
        } catch (UriFormatException) {
            return address;
        }
    }

    private static int? ParseInt(string? value) => int.TryParse(value, NumberStyles.Integer,
        CultureInfo.InvariantCulture, out int result) ? result : (int?)null;

    private static bool? ParseBoolean(string? value) => string.Equals(value, "TRUE", StringComparison.OrdinalIgnoreCase)
        ? true : string.Equals(value, "FALSE", StringComparison.OrdinalIgnoreCase) ? false : (bool?)null;

    private static int? ParseBusyStatus(string? value) {
        if (string.IsNullOrWhiteSpace(value)) return null;
        if (value!.Equals("FREE", StringComparison.OrdinalIgnoreCase)) return 0;
        if (value.Equals("TENTATIVE", StringComparison.OrdinalIgnoreCase)) return 1;
        if (value.Equals("BUSY", StringComparison.OrdinalIgnoreCase)) return 2;
        if (value.Equals("OOF", StringComparison.OrdinalIgnoreCase)) return 3;
        if (value.Equals("WORKINGELSEWHERE", StringComparison.OrdinalIgnoreCase)) return 4;
        return null;
    }

    private static int? ParseTransparency(string? value) =>
        string.Equals(value, "TRANSPARENT", StringComparison.OrdinalIgnoreCase) ? 0 :
        string.Equals(value, "OPAQUE", StringComparison.OrdinalIgnoreCase) ? 2 : (int?)null;

    private static int? ParseCalendarSensitivity(string? value) =>
        string.Equals(value, "PUBLIC", StringComparison.OrdinalIgnoreCase) ? 0 :
        string.Equals(value, "PRIVATE", StringComparison.OrdinalIgnoreCase) ? 2 :
        string.Equals(value, "CONFIDENTIAL", StringComparison.OrdinalIgnoreCase) ? 3 : (int?)null;

    private static EmailMessageImportance? ParseImportance(IReadOnlyList<IcsProperty> properties) {
        int? importance = ParseInt(GetValue(properties, "X-MICROSOFT-CDO-IMPORTANCE"));
        if (importance is >= 0 and <= 2) return (EmailMessageImportance)importance.Value;
        // RFC 5545 section 3.8.1.9: 1 to 4 is high, 5 is normal, 6 to 9 is low and 0 says nothing.
        return ParseInt(GetValue(properties, "PRIORITY")) switch {
            >= 1 and <= 4 => EmailMessageImportance.High,
            5 => EmailMessageImportance.Normal,
            >= 6 and <= 9 => EmailMessageImportance.Low,
            _ => null
        };
    }

    private static int? ParseTaskStatus(string? value) {
        if (string.Equals(value, "NOT-STARTED", StringComparison.OrdinalIgnoreCase) ||
            string.Equals(value, "NEEDS-ACTION", StringComparison.OrdinalIgnoreCase)) return 0;
        if (string.Equals(value, "IN-PROCESS", StringComparison.OrdinalIgnoreCase)) return 1;
        if (string.Equals(value, "COMPLETED", StringComparison.OrdinalIgnoreCase)) return 2;
        if (string.Equals(value, "CANCELLED", StringComparison.OrdinalIgnoreCase)) return 4;
        return null;
    }

    private static string FormatBusyStatus(int value) => value == 0 ? "FREE" : value == 1 ? "TENTATIVE" :
        value == 3 ? "OOF" : value == 4 ? "WORKINGELSEWHERE" : "BUSY";

    private static string FormatUtc(DateTimeOffset value) =>
        value.UtcDateTime.ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture);

    private static void AppendInteger(EmailContentLineOutput output, string name, int? value) {
        if (value.HasValue) AppendLine(output,
            string.Concat(name, ":", value.Value.ToString(CultureInfo.InvariantCulture)));
    }

    private static void AppendBoolean(EmailContentLineOutput output, string name, bool? value) {
        if (value.HasValue) AppendLine(output, string.Concat(name, ":", value.Value ? "TRUE" : "FALSE"));
    }

    private static void AppendDateTime(EmailContentLineOutput output, string name, DateTimeOffset? value) {
        if (value.HasValue) AppendLine(output, string.Concat(name, ":", FormatUtc(value.Value)));
    }

    private static string CreateDeterministicUid(EmailDocument document, DateTimeOffset? date) {
        string input = string.Concat(document.Subject, "|", (date ?? DeterministicEpoch).UtcTicks.ToString(CultureInfo.InvariantCulture));
        ulong hash = 14695981039346656037UL;
        foreach (byte value in Encoding.UTF8.GetBytes(input)) {
            hash ^= value;
            hash *= 1099511628211UL;
        }
        return string.Concat(hash.ToString("x16", CultureInfo.InvariantCulture), "@officeimo.local");
    }

    private static void AppendText(EmailContentLineOutput output, string name, string? value) {
        if (!string.IsNullOrWhiteSpace(value)) AppendLine(output, string.Concat(name, ":", EscapeText(value!)));
    }

    private static void AppendLine(EmailContentLineOutput output, string line) {
        const int maximumOctets = 75;
        var current = new StringBuilder();
        int octets = 0;
        for (int index = 0; index < line.Length;) {
            int length = char.IsHighSurrogate(line[index]) && index + 1 < line.Length &&
                char.IsLowSurrogate(line[index + 1]) ? 2 : 1;
            string character = line.Substring(index, length);
            int bytes = Encoding.UTF8.GetByteCount(character);
            if (current.Length > 0 && octets + bytes > maximumOctets) {
                output.Append(current).Append("\r\n ");
                current.Clear();
                octets = 1;
            }
            current.Append(character);
            octets += bytes;
            index += length;
        }
        output.Append(current).Append("\r\n");
    }

    internal static string EscapeText(string value) => value.Replace("\\", "\\\\").Replace(";", "\\;")
        .Replace(",", "\\,").Replace("\r\n", "\\n").Replace("\r", "\\n").Replace("\n", "\\n");

    private static IEnumerable<string> SplitEscapedValues(string value, char separator) {
        var current = new StringBuilder();
        bool escaped = false;
        foreach (char character in value) {
            if (escaped) {
                current.Append('\\').Append(character);
                escaped = false;
            } else if (character == '\\') {
                escaped = true;
            } else if (character == separator) {
                yield return Unescape(current.ToString());
                current.Clear();
            } else {
                current.Append(character);
            }
        }
        if (escaped) current.Append('\\');
        yield return Unescape(current.ToString());
    }

    internal static string Unescape(string? value) {
        if (string.IsNullOrEmpty(value)) return string.Empty;
        var result = new StringBuilder(value!.Length);
        for (int index = 0; index < value.Length; index++) {
            char character = value[index];
            if (character != '\\' || index + 1 >= value.Length) {
                result.Append(character);
                continue;
            }
            char escaped = value[++index];
            if (escaped == 'n' || escaped == 'N') result.Append('\n');
            else if (escaped == ',' || escaped == ';' || escaped == '\\') result.Append(escaped);
            else result.Append('\\').Append(escaped);
        }
        return result.ToString();
    }

    private static string? UnescapeOrNull(string? value) => string.IsNullOrWhiteSpace(value)
        ? null
        : Unescape(value);

    private static string EscapeParameter(string value) => value.Replace("^", "^^")
        .Replace("\r\n", "^n").Replace("\r", "^n").Replace("\n", "^n").Replace("\"", "^'");

    internal static string EscapeUriValue(string value) => value.Replace("\r", string.Empty).Replace("\n", string.Empty)
        .Replace("%", "%25").Replace(";", "%3B").Replace(",", "%2C");

    internal sealed class IcsProperty {
        internal IcsProperty(string name, string value) { Name = name; Value = value; }
        internal string Name { get; }
        internal string Value { get; }
        internal IDictionary<string, string> Parameters { get; } =
            new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
    }
}
