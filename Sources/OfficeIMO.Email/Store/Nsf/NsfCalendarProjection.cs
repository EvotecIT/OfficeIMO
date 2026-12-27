using static OfficeIMO.Email.Store.CalendarComponentText;

namespace OfficeIMO.Email.Store;

/// <summary>One stored note of a calendar entry. A repeating entry has a note for each group of occurrences that are the same.</summary>
internal sealed class NsfCalendarNote {
    internal NsfCalendarNote(NsfNote note, NsfFields fields) {
        Note = note;
        Fields = fields;
    }
    internal NsfNote Note { get; }
    internal NsfFields Fields { get; }
    internal string? Text { get; set; }
    internal string? Html { get; set; }
}

/// <summary>What a calendar entry is read as.</summary>
internal enum NsfCalendarMethod { None, Request, Cancel, Reply, Counter }

/// <summary>Turns the fields of a calendar entry, task or meeting notice into the calendar that the shared projection reads.</summary>
/// <remarks>
/// Notes stores the dates of a repeating entry, not a rule that has them. The occurrences here are always these dates. They
/// become a rule with excluded dates, and everything that differs from it a changed occurrence.
/// </remarks>
internal sealed class NsfCalendarProjection {
    private const int CancelledIcon = 81;
    // Notes itself allows a few hundred.
    internal const int MaximumOccurrences = 10_000;

    /// <summary>Values that a parent can have alone without a loss, by property or by property and value, with the reason.</summary>
    internal static readonly IReadOnlyDictionary<string, string> IrrelevantParentValues = new Dictionary<string, string>(StringComparer.Ordinal) {
        ["CREATED"] = "Each note has its own.",
        ["DTSTAMP"] = "Each note has its own.",
        ["SEQUENCE"] = "Counts the changes of its note.",
        ["X-MICROSOFT-CDO-BUSYSTATUS:BUSY"] = "An entry without a stored state has this one."
    };

    private static readonly TimeSpan MaximumShift = TimeSpan.FromDays(366);

    private readonly IReadOnlyList<NsfCalendarNote> _notes;
    private readonly NsfFields _fields;
    private readonly bool _isTask;
    private readonly NsfCalendarMethod _method;
    private readonly long _maximumLength;
    private readonly Action<string, string, bool> _report;
    private readonly CancellationToken _cancellationToken;
    private NsfTimeZone? _zone;
    private bool _isDate;
    private bool _startsAtMidnight;

    /// <param name="notes">Notes of the entry. The first one has the values that most occurrences share.</param>
    /// <param name="isTask">True for a task.</param>
    /// <param name="method">Kind of a meeting notice, or none for an entry of the calendar.</param>
    /// <param name="maximumLength">Most characters of the text in the calendar.</param>
    /// <param name="report">Receives a code, a text and whether something is lost.</param>
    /// <param name="cancellationToken">Cancels the operation.</param>
    internal NsfCalendarProjection(IReadOnlyList<NsfCalendarNote> notes, bool isTask, NsfCalendarMethod method, long maximumLength,
        Action<string, string, bool> report, CancellationToken cancellationToken) {
        _notes = notes;
        _fields = notes[0].Fields;
        _isTask = isTask;
        _method = method;
        _maximumLength = maximumLength;
        _report = report;
        _cancellationToken = cancellationToken;
    }

    /// <summary>Organizer of a meeting, also when only the Notes name is known.</summary>
    internal EmailAddress? Organizer { get; private set; }

    /// <summary>Everyone who is asked to take part, with the rooms and resources.</summary>
    internal IReadOnlyList<EmailRecipient> Attendees { get; private set; } = Array.Empty<EmailRecipient>();

    /// <summary>The kind of notice that a letter in <c>NoticeType</c> stands for, or null when it has no calendar equivalent.</summary>
    internal static NsfCalendarMethod? GetMethod(string? noticeType) => noticeType switch {
        "I" or "U" => NsfCalendarMethod.Request,
        "C" => NsfCalendarMethod.Cancel,
        "A" or "P" or "R" => NsfCalendarMethod.Reply,
        "T" => NsfCalendarMethod.Counter,
        _ => null
    };

    /// <summary>True when the start in the calendar is a due date, because the task has no start.</summary>
    internal bool HasAssumedStart { get; private set; }

    private bool HasOnlyEnds => _isTask && _fields.Times("StartDateTime").Count + _fields.Times("StartDate").Count == 0;

    /// <summary>Writes the calendar, or returns null when the entry has no date.</summary>
    internal string? Create() {
        Organizer = ReadOrganizer(_fields);
        Attendees = ReadAttendees(_fields);
        string? description = ReadZone(_fields);
        _zone = NsfTimeZone.Read(description);
        if (_zone == null && description != null) {
            _report("EMAIL_STORE_NSF_TIME_ZONE_UNREADABLE", "The time zone of a calendar entry cannot be read. Its times are kept in UTC.", true);
        }
        if (_notes.Skip(1).Any(note => ReadZone(note.Fields) is { } other && other != description)) {
            _report("EMAIL_STORE_NSF_OCCURRENCE_TIME_ZONE",
                "Some occurrences of a repeating entry have another time zone. They keep their point in time, and are shown in the time zone of the entry.", true);
        }
        List<Occurrence> occurrences = _notes.SelectMany(ReadOccurrences).Take(MaximumOccurrences + 1).ToList();
        if (occurrences.Count > MaximumOccurrences) throw NsfSource.Invalid("A calendar entry has too many occurrences.");
        if (occurrences.Count > 0 && _notes.Count > 1 && occurrences.Select(occurrence => occurrence.Note).Distinct().Count() < _notes.Count) {
            _report("EMAIL_STORE_NSF_CALENDAR_DATES_INCOMPLETE", "An occurrence of a repeating calendar entry has no date that can be read. It was left out.", true);
        }
        if (occurrences.Count == 0) return _isTask ? Write(new[] { new Occurrence(_notes[0], null, null, null) }) : null;
        _isDate = _isTask ? occurrences.All(HasDates) : IsAllDay(occurrences);
        if (_isDate && !occurrences.All(occurrence => occurrence.Start!.Value.HasOnlyDay(_zone?.Clock) && occurrence.End?.HasOnlyDay(_zone?.Clock) != false)) {
            _report("EMAIL_STORE_NSF_TIME_LEFT_OUT",
                "A task or all-day entry has a time of day. Notes has only days for these, so the time was left out.", true);
        }
        if (_notes.Any(note => note.Fields.Integer("$Alarm") == 1 && note.Fields.Times("$AlarmTime").Count > 1)) {
            _report("EMAIL_STORE_NSF_ALARM_TIMES", "A reminder has several times. Only the first one was kept.", true);
        }
        return Write(occurrences);
    }

    /// <summary>Names the values that only the parent of a repeating entry has. Its dates are not in the calendar, so they do not count.</summary>
    /// <remarks>Everything that is written for an entry is compared, so that nothing new can be forgotten here.</remarks>
    internal IReadOnlyCollection<string> FindParentValues(NsfCalendarNote parent) {
        List<KeyValuePair<string, string>> left = GetValues(parent).Where(value =>
            !IrrelevantParentValues.ContainsKey(value.Key) && !IrrelevantParentValues.ContainsKey(value.Value)).ToList();
        foreach (NsfCalendarNote note in _notes) {
            if (left.Count == 0) break;
            _cancellationToken.ThrowIfCancellationRequested();
            var known = new HashSet<string>(GetValues(note).Select(value => value.Value), StringComparer.Ordinal);
            left.RemoveAll(value => known.Contains(value.Value));
        }
        return new SortedSet<string>(left.Select(value => value.Key), StringComparer.Ordinal);
    }

    /// <summary>Gets everything that describes a note but its dates, by the name of the calendar property.</summary>
    private IEnumerable<KeyValuePair<string, string>> GetValues(NsfCalendarNote note) {
        ContentLineComponent component = AddComponent(IcsDocument.Create().Calendars[0], note);
        foreach (ContentLineProperty property in component.EnumerateAll().SelectMany(part => part.Properties)) {
            // A reminder at a point in time belongs to the date of its note.
            bool isPointInTime = property.Name == "TRIGGER" && property.Parameters.Any(parameter => parameter.Values.Contains("DATE-TIME"));
            yield return new KeyValuePair<string, string>(property.Name, isPointInTime ? "TRIGGER;DATE-TIME" : ToText(property));
        }
        // A calendar file has no people without an internet address.
        if (ReadOrganizer(note.Fields) is { } organizer) yield return new KeyValuePair<string, string>("ORGANIZER", "ORGANIZER\n" + Identify(organizer));
        foreach (EmailRecipient attendee in ReadAttendees(note.Fields)) yield return new KeyValuePair<string, string>("ATTENDEE", IdentifyAttendee(attendee));
        if (ReadZone(note.Fields) is { } zone) yield return new KeyValuePair<string, string>("TZID", zone);
    }

    private static string ToText(ContentLineProperty property) =>
        string.Join(";", property.Parameters.SelectMany(parameter => parameter.Values).Prepend(property.Name)) + ":" + property.Value;

    // The Notes name counts too, because the calendar file has only people with an internet address.
    private static string Identify(EmailAddress? person) => (person?.RawValue + "\n" + EmailSmtpAddress.NormalizeValue(person?.Address)).ToUpperInvariant();

    private static string IdentifyAttendee(EmailRecipient attendee) => attendee.Kind + "\n" + Identify(attendee.Address);

    private IEnumerable<Occurrence> ReadOccurrences(NsfCalendarNote note) {
        NsfFields fields = note.Fields;
        List<NsfTime> starts = FirstTimes(fields, _method == NsfCalendarMethod.None ? null : "RescheduleStartDateTimes", "StartDateTime", "StartDate");
        List<NsfTime> ends = _isTask ? FirstTimes(fields, "DueDateTime", "DueDate")
            : FirstTimes(fields, _method == NsfCalendarMethod.None ? null : "RescheduleEndDateTimes", "EndDateTime", "EndDate");
        List<NsfTime> originals = FirstTimes(fields, _method == NsfCalendarMethod.None ? null : "RescheduleInstanceDates", "RepeatInstanceDates");
        if (_method == NsfCalendarMethod.Counter && fields.Times("NewStartDateTime") is { Count: > 0 } proposed) {
            starts = proposed;
            ends = fields.Times("NewEndDateTime");
        }
        // An invitation to a repeating meeting can have the times of the first occurrence and the dates of all.
        TimeSpan? length = ends.Count == 1 && starts.Count == 1 ? ends[0].Utc - starts[0].Utc : null;
        List<NsfTime> dates = originals.Count > 0 ? originals : fields.Times("RepeatDates");
        if (_method is NsfCalendarMethod.Request or NsfCalendarMethod.Cancel && dates.Count > 1 && length != null) {
            foreach (NsfTime date in dates) yield return new Occurrence(note, date, date.Add(length.Value), date);
            yield break;
        }
        if (_isTask && starts.Count == 0) starts = ends;
        if (ends.Count != starts.Count && ends.Count > 0 || originals.Count != starts.Count && originals.Count > 0) {
            _report("EMAIL_STORE_NSF_CALENDAR_DATES_INCOMPLETE",
                "The lists of dates of a calendar entry do not match. Its occurrences are kept without the ends or original dates that are missing.", true);
        }
        for (int index = 0; index < starts.Count; index++) {
            yield return new Occurrence(note, starts[index], ends.Count == starts.Count ? ends[index] : null,
                originals.Count == starts.Count ? originals[index] : null);
        }
    }

    private static string? ReadZone(NsfFields fields) => fields.Text("StartTimeZone") ?? fields.Text("EndTimeZone");

    private static List<NsfTime> FirstTimes(NsfFields fields, params string?[] names) {
        foreach (string? name in names) if (name != null && fields.Times(name) is { Count: > 0 } times) return times;
        return new List<NsfTime>();
    }

    private bool HasDates(Occurrence occurrence) => occurrence.Start!.Value.ToDate(_zone?.Clock) != null &&
        (occurrence.End == null || occurrence.End.Value.ToDate(_zone?.Clock) != null);

    /// <summary>
    /// Notes stores an entry without times from 4:00 to 20:00 in the time zone of its author. The holidays of an address book are
    /// stored from 0:00 to 23:59.
    /// </summary>
    private bool IsAllDay(List<Occurrence> occurrences) {
        if (!_notes.All(note => HasDayType(note.Fields))) {
            if (_notes.Any(note => HasDayType(note.Fields))) ReportUncertain();
            return false;
        }
        if (occurrences.All(occurrence => occurrence.Start!.Value.IsMidnight(_zone?.Clock))) {
            _startsAtMidnight = true;
            return true;
        }
        if (occurrences.All(occurrence => occurrence.Start!.Value is var start && (!start.HasTime || start.ToLocal(_zone?.Clock).Hour is >= 3 and <= 5))) return true;
        ReportUncertain();
        return false;

        static bool HasDayType(NsfFields fields) => fields.Text("AppointmentType") is "1" or "2";

        void ReportUncertain() => _report("EMAIL_STORE_NSF_ALL_DAY_UNCERTAIN",
            "The date of an all-day entry is not certain, because its time or time zone is unusual or other occurrences have times. It is kept as an entry with these times.", true);
    }

    private string Write(IReadOnlyList<Occurrence> occurrences) {
        IcsDocument document = IcsDocument.Create();
        ContentLineComponent calendar = document.Calendars[0];
        if (_method != NsfCalendarMethod.None) calendar.AddProperty("METHOD", _method.ToString().ToUpperInvariant());
        if (_zone != null) calendar.Components.Add(_zone.Component);
        if (occurrences.Count == 1) AddSingle(calendar, occurrences[0]);
        else AddSeries(calendar, occurrences);
        try {
            return document.ToIcs(new ContentLineSaveOptions { MaxOutputBytes = (int)Math.Min(int.MaxValue, _maximumLength) });
        } catch (OfficeLimitExceededException exception) when (exception.Owner == OfficeLimitOwners.Email &&
            exception.LimitName == nameof(ContentLineSaveOptions.MaxOutputBytes)) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxMessageBytes), exception.Actual, _maximumLength);
        }
    }

    private void AddSingle(ContentLineComponent calendar, Occurrence occurrence) {
        ContentLineComponent component = AddComponent(calendar, occurrence.Note);
        AddTimes(component, occurrence);
        if (_method != NsfCalendarMethod.None && IsRepeating(occurrence.Note.Fields) && occurrence.Original is { } original)
            AddTime(component, "RECURRENCE-ID", GetValue(original));
        if (_method != NsfCalendarMethod.Counter) return;
        foreach ((string name, string field) in new[] { ("X-MS-OLK-ORIGINALSTART", "StartDateTime"), ("X-MS-OLK-ORIGINALEND", "EndDateTime") })
            if (_fields.Times(field) is { Count: > 0 } times) AddTime(component, name, GetValue(times[0]));
    }

    private void AddSeries(ContentLineComponent calendar, IReadOnlyList<Occurrence> occurrences) {
        // The first note has most occurrences. When all of them were moved by the same time, the others are found that much later as well.
        TimeSpan? shift = null;
        foreach (Occurrence occurrence in occurrences.Where(occurrence => ReferenceEquals(occurrence.Note, _notes[0]))) {
            TimeSpan own = ToLocal(occurrence.Start!.Value) - ToLocal(occurrence.Original ?? occurrence.Start.Value);
            if (shift != null && shift != own || own.Duration() > MaximumShift) {
                shift = TimeSpan.Zero;
                break;
            }
            shift = own;
        }
        var places = new SortedDictionary<DateTime, Occurrence>();
        foreach (Occurrence occurrence in occurrences) {
            DateTime place = (ToLocal(occurrence.Original ?? occurrence.Start!.Value) + (shift ?? TimeSpan.Zero)).Date;
            if (places.ContainsKey(place)) {
                _report("EMAIL_STORE_NSF_OCCURRENCE_LEFT_OUT",
                    "A repeating calendar entry has several versions of the occurrence on " + place.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) + ". One of them was kept.", true);
            } else {
                places.Add(place, occurrence);
            }
        }
        Occurrence first = places.Values.FirstOrDefault(occurrence => ReferenceEquals(occurrence.Note, _notes[0])) ?? places.Values.First();
        if (places.Count == 1) {
            AddSingle(calendar, first);
            return;
        }

        TimeSpan time = _isDate ? TimeSpan.Zero : ToLocal(first.Start!.Value).TimeOfDay;
        DateTime[] dates = places.Keys.Select(date => date + time).ToArray();
        ContentLineComponent master = AddComponent(calendar, _notes[0]);
        var descriptions = new Dictionary<NsfCalendarNote, string>();
        string shared = Describe(_notes[0]);
        long length = shared.Length;
        AddTime(master, "DTSTART", ToValue(dates[0]));
        if (HasOnlyEnds) {
            HasAssumedStart = true;
            _report("EMAIL_STORE_NSF_TASK_START_ASSUMED",
                "A repeating task has due dates and no start. A calendar file has the first due date as its start, because a rule needs one.", true);
        }
        if (Length(first) is { } duration) {
            AddTime(master, _isTask ? "DUE" : "DTEND", _isDate ? ToValue(dates[0] + duration)
                : GetValue((_zone == null ? dates[0] : new DateTime(_zone.Clock.Resolve(dates[0]).UtcTicks)) + duration));
        }
        string? rule = NsfRecurrence.Find(dates, out IReadOnlyList<DateTime> excluded, _cancellationToken);
        if (rule == null) {
            _report("EMAIL_STORE_NSF_REPEAT_WITHOUT_RULE",
                "The dates of a repeating calendar entry follow no rule. A calendar file has all of them, but Outlook formats only the first one.", false);
            foreach (DateTime date in dates.Skip(1)) AddTime(master, "RDATE", ToValue(date));
        } else {
            // A program can leave out times that the clock skips, and then a count would reach further than the stored dates.
            if (!_isDate && _zone != null && dates.Concat(excluded).Any(date => _zone.Clock.Resolve(date).IsSkipped)) {
                var last = new DateTime(_zone.Clock.Resolve(dates[dates.Length - 1]).UtcTicks);
                rule = rule.Substring(0, rule.LastIndexOf("COUNT=", StringComparison.Ordinal)) +
                    "UNTIL=" + last.ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture);
            }
            master.AddProperty("RRULE", rule);
            foreach (DateTime date in excluded) AddTime(master, "EXDATE", ToValue(date));
            if (excluded.Count > dates.Length) {
                _report("EMAIL_STORE_NSF_REPEAT_IRREGULAR",
                    "The dates of a repeating calendar entry follow no regular rule. They were kept exactly, as a rule that excludes the other dates.", false);
            }
        }

        string organizer = Identify(Organizer);
        string[] attendees = Attendees.Select(IdentifyAttendee).ToArray();
        bool hasOtherPeople = _notes.Skip(1).Any(HasOtherPeople);
        foreach (KeyValuePair<DateTime, Occurrence> place in places) {
            _cancellationToken.ThrowIfCancellationRequested();
            Occurrence occurrence = place.Value;
            string description = Describe(occurrence.Note);
            if (description == shared && GetValue(occurrence.Start!.Value).Equals(ToValue(place.Key + time)) && Length(occurrence) == Length(first)) continue;
            if ((length += description.Length) > _maximumLength)
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxMessageBytes), length, _maximumLength);
            ContentLineComponent component = AddComponent(calendar, occurrence.Note);
            AddTime(component, "RECURRENCE-ID", ToValue(place.Key + time));
            AddTimes(component, occurrence);
        }
        if (hasOtherPeople) {
            _report("EMAIL_STORE_NSF_OCCURRENCE_ATTENDEES", "Some occurrences of a repeating meeting have other attendees or another organizer. " +
                "They are kept only in a calendar file, and only with an internet address.", true);
        }

        // An organizer with an internet address is in the calendar file.
        bool HasOtherPeople(NsfCalendarNote note) => ReadOrganizer(note.Fields) is { } other &&
            EmailSmtpAddress.NormalizeValue(other.Address) == null && Identify(other) != organizer ||
            !ReadAttendees(note.Fields).Select(IdentifyAttendee).SequenceEqual(attendees);

        string Describe(NsfCalendarNote note) {
            if (descriptions.TryGetValue(note, out string? known)) return known;
            ContentLineComponent component = AddComponent(IcsDocument.Create().Calendars[0], note);
            return descriptions[note] = string.Join("\n", component.EnumerateAll().SelectMany(part => part.Properties)
                .Where(property => property.Name is not ("SEQUENCE" or "DTSTAMP" or "CREATED")).Select(ToText));
        }
    }

    private TimeSpan? Length(Occurrence occurrence) => occurrence.End is not { } end ? null
        : _isDate ? ToLocalEnd(end) - ToLocal(occurrence.Start!.Value) : end.Utc - occurrence.Start!.Value.Utc;

    /// <summary>Writes everything but the times.</summary>
    private ContentLineComponent AddComponent(ContentLineComponent calendar, NsfCalendarNote note) {
        NsfFields fields = note.Fields;
        ContentLineComponent component = calendar.AddComponent(_isTask ? "VTODO" : "VEVENT");
        // The other notes of a repeating entry have the identity of the entry, and those of a repeating task are tasks of their own.
        // Without a stored identity, all occurrences need the same one, or the changed ones do not belong to the entry.
        string? uid = fields.Text("ApptUNID");
        AddText(component, "UID", uid == null ? _notes[0].Note.UniversalId : _isTask && fields.Times("RepeatInstanceDates") is { Count: > 0 } dates
            ? uid + "-" + dates[0].Utc.ToString("yyyyMMdd", CultureInfo.InvariantCulture) : uid);
        AddText(component, "SUMMARY", (_method == NsfCalendarMethod.None ? fields.Text("Subject") : null) ?? fields.Text("Topic") ?? fields.Text("Subject"));
        AddText(component, "LOCATION", fields.Text("Location") ?? (fields.Text("Room") is { } room ? NsfMessageReader.Abbreviate(room) : null));
        AddText(component, "DESCRIPTION", note.Text);
        if (!string.IsNullOrWhiteSpace(note.Html)) {
            AddText(component, "X-ALT-DESC", note.Html);
            component.GetFirstProperty("X-ALT-DESC")!.SetParameter("FMTTYPE", "text/html");
        }
        DateTimeOffset? created = fields.Time("$Created");
        AddStamp("CREATED", created);
        AddStamp("DTSTAMP", note.Note.ReadModified(out _) ?? created ?? DateTimeOffset.FromUnixTimeSeconds(0));
        string[] categories = fields.Texts("Categories").Where(category => !string.IsNullOrWhiteSpace(category)).ToArray();
        if (categories.Length > 0) component.AddProperty("CATEGORIES", OneLine(string.Join(",", categories.Select(ContentLineText.Escape))));
        string? priority = fields.Text("Importance") switch { "1" => "1", "2" => "5", "3" => "9", _ => null };
        if (priority != null) component.AddProperty("PRIORITY", priority);
        if (fields.Text("OrgConfidential") == "1") component.AddProperty("CLASS", "PRIVATE");
        if (fields.Integer("SequenceNum") is > 0 and var sequence) component.AddProperty("SEQUENCE", Format(sequence));
        if (_isTask) {
            string? status = fields.Integer("DueState") switch { 1 => "IN-PROCESS", 2 => "NEEDS-ACTION", 9 => "COMPLETED", 10 => "CANCELLED", _ => null };
            if (status != null) component.AddProperty("STATUS", status);
        } else {
            component.AddProperty("X-MICROSOFT-CDO-BUSYSTATUS", fields.Text("BookFreeTime") == "1" ? "TENTATIVE"
                : fields.Text("$BusyPriority") == "2" ? "FREE" : "BUSY");
            bool isCancelled = _method == NsfCalendarMethod.Cancel || fields.Integer("_ViewIcon") == CancelledIcon;
            if (isCancelled) component.AddProperty("STATUS", "CANCELLED");
            if (_method == NsfCalendarMethod.None) AddMeetingState(component, fields, isCancelled);
            AddText(component, IcsCalendarCodec.OnlineMeetingLinkProperty, fields.Text("ApptUNIDURL"));
        }
        AddAlarm(component, fields);
        AddPeople(component, fields);
        return component;

        void AddStamp(string name, DateTimeOffset? time) {
            if (time != null) component.AddProperty(name, time.Value.UtcDateTime.ToString("yyyyMMdd'T'HHmmss'Z'", CultureInfo.InvariantCulture));
        }
    }

    /// <summary>Says whether the meeting is the user's own or an accepted invitation, which a calendar file has no property for.</summary>
    private static void AddMeetingState(ContentLineComponent component, NsfFields fields, bool isCancelled) {
        string? notice = fields.Text("NoticeType");
        bool isAccepted = notice is "A" or "P";
        if (!isAccepted && fields.Text("AppointmentType") != "3") return;
        component.AddProperty("X-OFFICEIMO-MEETING-STATUS", Format(1 | (isAccepted ? 2 : 0) | (isCancelled ? 4 : 0)));
        component.AddProperty("X-OFFICEIMO-RESPONSE-STATUS", !isAccepted ? "1" : notice == "P" || fields.Text("BookFreeTime") == "1" ? "2" : "3");
    }

    private void AddAlarm(ContentLineComponent component, NsfFields fields) {
        if (_method != NsfCalendarMethod.None || fields.Integer("$Alarm") != 1 || fields.Integer("$AlarmDisabled") == 1) return;
        ContentLineComponent alarm = component.AddComponent("VALARM");
        alarm.AddProperty("ACTION", "DISPLAY");
        AddText(alarm, "DESCRIPTION", fields.Text("$AlarmDescription") ?? "Reminder");
        if (fields.Times("$AlarmTime") is { Count: > 0 } times) {
            ContentLineProperty trigger = alarm.AddProperty("TRIGGER", string.Empty);
            IcsTemporalValue.Utc(new DateTimeOffset(times[0].Utc, TimeSpan.Zero)).ApplyTo(trigger);
            trigger.SetParameter("VALUE", "DATE-TIME");
            return;
        }
        long minutes = (fields.Integer("$AlarmOffset") ?? 0) * (fields.Text("$AlarmUnit") switch { "H" => 60L, "D" => 1440L, _ => 1L });
        // The offset of an entry without times counts from 4:00, and a calendar counts from the beginning of the day.
        if (_isDate && !_isTask && !_startsAtMidnight) minutes += 240;
        alarm.AddProperty("TRIGGER", (minutes < 0 ? "-PT" : "PT") + Math.Abs(minutes).ToString(CultureInfo.InvariantCulture) + "M");
    }

    private bool HasPeople(NsfFields fields) => _isTask ? fields.Text("TaskType") == "2" || fields.Text("AssignedTo") != null
        : _method != NsfCalendarMethod.None || fields.Text("AppointmentType") == "3";

    private EmailAddress? ReadOrganizer(NsfFields fields) {
        EmailAddress? chair = HasPeople(fields) ? NsfMessageReader.Addresses(fields, "Chair", string.Empty).FirstOrDefault() : null;
        if (chair is not { Address: null }) return chair;
        // The author of the entry is usually the chair, and has an internet address of its own.
        EmailAddress? author = NsfMessageReader.Addresses(fields, "From", "INetFrom").FirstOrDefault();
        return author != null && string.Equals(author.RawValue, chair.RawValue, StringComparison.OrdinalIgnoreCase) ? author : chair;
    }

    private List<EmailRecipient> ReadAttendees(NsfFields fields) {
        var attendees = new List<EmailRecipient>();
        if (!HasPeople(fields) || _method is NsfCalendarMethod.Reply or NsfCalendarMethod.Counter) return attendees;
        Add(EmailRecipientKind.To, _isTask ? "AssignedTo" : "RequiredAttendees", "INetRequiredNames");
        Add(EmailRecipientKind.Cc, _isTask ? "OptionalAssignedTo" : "OptionalAttendees", "INetOptionalNames");
        Add(EmailRecipientKind.Cc, _isTask ? "FYIAssignedTo" : "FYIAttendees", "INetFYINames");
        Add(EmailRecipientKind.Room, "Room", string.Empty);
        Add(EmailRecipientKind.Resource, "RequiredResources", string.Empty);
        return attendees;

        void Add(EmailRecipientKind kind, string name, string internetName) {
            foreach (EmailAddress address in NsfMessageReader.Addresses(fields, name, internetName)) attendees.Add(new EmailRecipient(kind, address));
        }
    }

    /// <summary>A calendar names people by their internet address. The reader adds those of which only the Notes name is known.</summary>
    private void AddPeople(ContentLineComponent component, NsfFields fields) {
        AddPerson(component, "ORGANIZER", ReadOrganizer(fields));
        if (_method is NsfCalendarMethod.Reply or NsfCalendarMethod.Counter) {
            EmailAddress? sender = NsfMessageReader.Addresses(fields, "From", "INetFrom").FirstOrDefault();
            ContentLineProperty property = AddPerson(component, "ATTENDEE", sender) ?? component.AddProperty("ATTENDEE", "invalid:nomail");
            property.SetParameter("PARTSTAT", _method == NsfCalendarMethod.Counter ? "TENTATIVE"
                : fields.Text("NoticeType") switch { "R" => "DECLINED", "P" => "TENTATIVE", _ => "ACCEPTED" });
            return;
        }
        foreach (EmailRecipient attendee in ReadAttendees(fields)) {
            ContentLineProperty? property = AddPerson(component, "ATTENDEE", attendee.Address);
            if (property == null) continue;
            if (attendee.Kind == EmailRecipientKind.Room) property.SetParameter("CUTYPE", "ROOM");
            else if (attendee.Kind == EmailRecipientKind.Resource) property.SetParameter("CUTYPE", "RESOURCE");
            else property.SetParameter("ROLE", attendee.Kind == EmailRecipientKind.Cc ? "OPT-PARTICIPANT" : "REQ-PARTICIPANT");
            if (!_isTask && fields.Text("Broadcast") != "1") property.SetParameter("RSVP", "TRUE");
        }
    }

    private static ContentLineProperty? AddPerson(ContentLineComponent component, string name, EmailAddress? person) {
        if (EmailSmtpAddress.NormalizeValue(person?.Address) is not { } address) return null;
        ContentLineProperty property = component.AddProperty(name, "mailto:" + IcsCalendarCodec.EscapeUriValue(address));
        if (!string.IsNullOrWhiteSpace(person!.DisplayName)) property.SetParameter("CN", OneLine(person.DisplayName!).Replace('"', '\''));
        return property;
    }

    private void AddTimes(ContentLineComponent component, Occurrence occurrence) {
        if (occurrence.Start == null) return;
        if (!HasOnlyEnds) AddTime(component, "DTSTART", GetValue(occurrence.Start.Value));
        if (GetEnd(occurrence) is { } end) AddTime(component, _isTask ? "DUE" : "DTEND", end);
    }

    /// <summary>A reminder has no end, and a day without times ends when the next one begins.</summary>
    private IcsTemporalValue? GetEnd(Occurrence occurrence) {
        if (occurrence.End is not { } end) return null;
        return _isDate ? IcsTemporalValue.Date(ToLocalEnd(end)) : GetValue(end.Utc);
    }

    private DateTime ToLocalEnd(NsfTime end) {
        DateTime local = ToLocal(end);
        return _isDate && !_isTask ? local.AddDays(1) : local;
    }

    private DateTime ToLocal(NsfTime time) => _isDate ? time.ToDay(_zone?.Clock) : _zone == null ? time.Utc : time.ToLocal(_zone.Clock);

    private IcsTemporalValue GetValue(NsfTime time) => _isDate ? IcsTemporalValue.Date(ToLocal(time)) : GetValue(time.Utc);

    /// <summary>Uses the clock of the time zone when it stands for this point in time, and UTC otherwise.</summary>
    private IcsTemporalValue GetValue(DateTime utc) {
        if (_zone != null) {
            DateTime local = _zone.Clock.ToLocal(utc.Ticks);
            if (_zone.Clock.Resolve(local).UtcTicks == utc.Ticks) return IcsTemporalValue.Zoned(local, _zone.Id);
        }
        return IcsTemporalValue.Utc(new DateTimeOffset(utc.Ticks, TimeSpan.Zero));
    }

    private IcsTemporalValue ToValue(DateTime local) => _isDate ? IcsTemporalValue.Date(local)
        : _zone != null ? IcsTemporalValue.Zoned(local, _zone.Id) : IcsTemporalValue.Utc(new DateTimeOffset(local.Ticks, TimeSpan.Zero));

    private static void AddTime(ContentLineComponent component, string name, IcsTemporalValue value) =>
        value.ApplyTo(component.AddProperty(name, string.Empty));

    internal static bool IsRepeating(NsfFields fields) => fields.Text("Repeats") == "1" || fields.Text("OrgRepeat") == "1";

    private static string Format(int value) => value.ToString(CultureInfo.InvariantCulture);

    /// <summary>One stored date with the note that describes it.</summary>
    private sealed class Occurrence {
        internal Occurrence(NsfCalendarNote note, NsfTime? start, NsfTime? end, NsfTime? original) {
            Note = note;
            Start = start;
            End = end;
            Original = original;
        }
        internal NsfCalendarNote Note { get; }
        internal NsfTime? Start { get; }
        internal NsfTime? End { get; }
        /// <summary>Date on which the occurrence was to take place before it was moved.</summary>
        internal NsfTime? Original { get; }
    }
}
