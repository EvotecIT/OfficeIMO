namespace OfficeIMO.Email;

/// <summary>The identity an item created in code gets, the same each time it is written.</summary>
internal sealed class CalendarItemIdentity {
    internal string Uid { get; } = string.Concat(Guid.NewGuid().ToString("D"), "@officeimo.local");
    internal DateTimeOffset CreatedAt { get; } = DateTimeOffset.UtcNow;
}

/// <summary>What a calendar made from an Outlook item says differently from its source, without losing anything.</summary>
[Flags]
internal enum CalendarAdjustments {
    None = 0,
    /// <summary>The subject of the message is the summary.</summary>
    Summary = 1,
    /// <summary>The text of the message is the description, or a part of it.</summary>
    Description = 2,
    /// <summary>A task time at midnight UTC is a date.</summary>
    TaskTime = 4,
    /// <summary>Occurrences during which the clocks change end at the usual clock time, an hour earlier or later.</summary>
    SeriesEnd = 8,
    /// <summary>The reminder of some occurrences comes an hour earlier or later, because the clocks change after it.</summary>
    ReminderTime = 16,
    /// <summary>The coordinates of a place that has a name are left out.</summary>
    Coordinates = 32,
    /// <summary>The calendar has rules for its time zone that Outlook cannot repeat. Those of the system would be others.</summary>
    TimeZone = 64
}

internal static partial class IcsCalendarCodec {
    // PidTagRecipientFlags, MS-OXOCAL 2.2.4.10.1.
    private const int SendableRecipient = 1;
    private const int OrganizerRecipient = 2;
    private const int DeletedRecipient = 0x20;
    private const string AcceptedResponseClass = "IPM.Schedule.Meeting.Resp.Pos";
    private const string TentativeResponseClass = "IPM.Schedule.Meeting.Resp.Tent";
    private const string DeclinedResponseClass = "IPM.Schedule.Meeting.Resp.Neg";

    // MS-OXOCAL 2.2.4.10.1 PidTagRecipientTrackStatus.
    private static readonly MapiPropertyKey<int> RecipientTrackStatus =
        new MapiPropertyKey<int>("PidTagRecipientTrackStatus", 0x5FFF, MapiPropertyType.Integer32);
    private static readonly MapiPropertyKey<int> RecipientFlags =
        new MapiPropertyKey<int>("PidTagRecipientFlags", 0x5FFD, MapiPropertyType.Integer32);
    private static readonly MapiPropertyKey<DateTimeOffset> RecipientTrackStatusTime =
        new MapiPropertyKey<DateTimeOffset>("PidTagRecipientTrackStatusTime", 0x5FFB, MapiPropertyType.Time);
    // On the message for all attendees, and on a recipient who differs from them.
    private static readonly MapiPropertyKey<bool> ResponseRequested =
        new MapiPropertyKey<bool>("PidTagResponseRequested", 0x0063, MapiPropertyType.Boolean);
    private static readonly MapiPropertyKey<string> OrganizerAlias =
        new MapiPropertyKey<string>("PidLidOrganizerAlias", MapiPropertySets.Appointment, 0x8243, MapiPropertyType.Unicode, MapiPropertyType.String8);
    // These tell which occurrence of a series a message is about.
    private static readonly MapiPropertyKey<DateTimeOffset> ExceptionReplaceTime =
        new MapiPropertyKey<DateTimeOffset>("PidLidExceptionReplaceTime", MapiPropertySets.Appointment, 0x8228, MapiPropertyType.Time);
    private static readonly MapiPropertyKey<int> StartRecurrenceTime =
        new MapiPropertyKey<int>("PidLidStartRecurrenceTime", MapiPropertySets.Meeting, 0x000E, MapiPropertyType.Integer32);

    internal static string GetMethod(EmailDocument document) {
        string messageClass = GetMessageClass(document);
        if (messageClass.IndexOf("Canceled", StringComparison.OrdinalIgnoreCase) >= 0) return "CANCEL";
        if (messageClass.IndexOf("Request", StringComparison.OrdinalIgnoreCase) >= 0) return "REQUEST";
        if (messageClass.IndexOf("Resp", StringComparison.OrdinalIgnoreCase) >= 0)
            return document.MeetingCommunication is { IsCounterProposal: true, ProposedStart: not null } ? "COUNTER" : "REPLY";
        // A meeting in a calendar is the owner's own copy, also when it lists attendees, and does not invite them again. A stored
        // appointment that says it is no meeting does not invite anybody either.
        bool isCalendarCopy = document.OutlookItemKind != OutlookItemKind.Task && (IsForwardNotification(document) ||
            document.Appointment?.MeetingStatus is int status && ((status & MeetingFlag) != 0 || IsStoredItem(document)));
        return isCalendarCopy || IsUnassignedTask(document) || !HasCalendarRecipients(document) ? "PUBLISH" : "REQUEST";
    }

    /// <summary>A meeting message made in code can say what it is by its kind alone, like the MSG writer reads it.</summary>
    private static string GetMessageClass(EmailDocument document) => document.MessageClass ??
        (document.MeetingCommunication is { Kind: not OutlookMeetingCommunicationKind.None } ? MsgWriter.ResolveMessageClass(document) : string.Empty);

    private static bool IsResponse(string method) => method == "REPLY" || method == "COUNTER";

    internal static bool IsMeetingMessage(EmailDocument document) =>
        GetMessageClass(document).StartsWith("IPM.Schedule.Meeting", StringComparison.OrdinalIgnoreCase);

    private static bool IsForwardNotification(EmailDocument document) =>
        document.MeetingCommunication?.Kind == OutlookMeetingCommunicationKind.ForwardNotification ||
        document.MessageClass?.StartsWith("IPM.Schedule.Meeting.Notification", StringComparison.OrdinalIgnoreCase) == true;

    /// <summary>Tells whether a task says that it is nobody else's. A mail that only carries such a task also has recipients.</summary>
    private static bool IsUnassignedTask(EmailDocument document) => document.OutlookItemKind == OutlookItemKind.Task && document.Task?.Ownership == 0;

    /// <summary>
    /// Tells whether the recipients take part in a meeting. A mail that only carries a published event also has recipients.
    /// </summary>
    private static bool HasAttendees(EmailDocument document) => HasCalendarRecipients(document) && !IsUnassignedTask(document) &&
        (document.OutlookItemKind == OutlookItemKind.Task || GetMethod(document) != "PUBLISH" ||
         !(document.Appointment?.MeetingStatus is int status) || (status & MeetingFlag) != 0);

    /// <summary>Outlook writes this when it does not know the sender.</summary>
    private static bool IsPlaceholder(EmailAddress address) => string.Equals(address.AddressType, "UNKNOWN", StringComparison.OrdinalIgnoreCase) &&
        string.Equals(address.Address, "Unknown", StringComparison.OrdinalIgnoreCase);

    /// <summary>Tells whether a valid meeting needs an organizer address that the item doesn't have.</summary>
    internal static bool HasUnportableOrganizer(EmailDocument document) {
        string method = GetMethod(document);
        // The author of an appointment without attendees is not its organizer. One that it names is.
        EmailAddress? organizer = !HasAttendees(document) && method == "PUBLISH" && document.Appointment?.MeetingStatus.HasValue == true
            ? document.Appointment.Organizer
            : GetOrganizer(document, method);
        // A calendar names people by their address, so one who only has a name is left out.
        return !string.IsNullOrWhiteSpace(organizer?.Address ?? organizer?.DisplayName) && !IsPlaceholder(organizer!) && EmailSmtpAddress.Normalize(organizer) == null ||
            IsResponse(method) && !string.IsNullOrWhiteSpace(document.From?.Address) && EmailSmtpAddress.Normalize(document.From) == null;
    }

    /// <summary>Tells whether the message has meeting state that iCalendar cannot express.</summary>
    internal static bool HasUnportableMeetingState(EmailDocument document) => IsForwardNotification(document) ||
        document.MeetingCommunication is OutlookMeetingCommunication communication && GetMethod(document) != "COUNTER" &&
        (communication.IsCounterProposal == true || communication.ProposedStart.HasValue || communication.ProposedEnd.HasValue ||
         communication.ProposedDurationMinutes.HasValue);

    private static EmailAddress? GetOrganizer(EmailDocument document, string method) {
        if (document.Appointment?.Organizer is EmailAddress organizer) return organizer;
        EmailAddress? alias = document.Mapi.GetValueOrDefault(OrganizerAlias) is string address && !string.IsNullOrWhiteSpace(address)
            ? new EmailAddress(address)
            : null;
        if (IsResponse(method)) {
            EmailAddress[] recipients = document.Recipients.Where(recipient => recipient.Kind != EmailRecipientKind.ReplyTo)
                .OrderBy(recipient => recipient.Kind == EmailRecipientKind.To ? 0 : 1).Select(recipient => recipient.Address).ToArray();
            return recipients.FirstOrDefault(recipient => IsSameMailbox(recipient, alias)) ??
                document.Recipients.FirstOrDefault(recipient => recipient.Kind == EmailRecipientKind.To)?.Address;
        }
        if (alias != null) return IsSameMailbox(document.From, alias) ? document.From : alias;
        // MS-OXCICAL 2.1.3.1.1.20.16: an appointment that is not a meeting has no organizer.
        return method == "PUBLISH" && document.Appointment?.MeetingStatus is int status && (status & MeetingFlag) == 0 ? null : document.From;
    }

    internal static bool HasSeparateOrganizer(EmailDocument document) => document.From != null &&
        document.Appointment?.Organizer is EmailAddress organizer && !IsSameMailbox(document.From, organizer);

    /// <summary>
    /// Keeps the sender of a mail apart from the organizer of its meeting. Outlook shows the sender "on behalf of" the
    /// organizer and names the original sender only in the retained headers.
    /// </summary>
    internal static void SeparateSenderFromOrganizer(EmailDocument document, EmailAddress? headerFrom) {
        if (document.Appointment == null || document.From == null || headerFrom == null || IsResponse(GetMethod(document)) ||
            EmailSmtpAddress.Normalize(headerFrom) == null || string.IsNullOrWhiteSpace(document.From.Address)) return;
        // An Exchange server names its own people by a directory name. The header says who that is, unless a relay wrote it.
        if ((EmailSmtpAddress.Normalize(document.From) == null || EmailSmtpAddress.HasNativeType(document.From)) && (IsPlaceholder(document.From) || !IsRelayed(document, headerFrom))) return;
        if (IsSameMailbox(document.From, headerFrom) && TryShareName(document.From, headerFrom)) return;
        document.Appointment.Organizer = document.From;
        document.From = headerFrom;
        // MAPI always has a sender. Without the header, it only repeats the author.
        if (IsSameMailbox(document.Sender, headerFrom) &&
            !document.Headers.Any(header => string.Equals(header.Name, "Sender", StringComparison.OrdinalIgnoreCase))) document.Sender = null;
    }

    /// <summary>
    /// Tells whether somebody outside the server sent the meeting of one of its people. Otherwise both names are its own, or they
    /// are of one person.
    /// </summary>
    private static bool IsRelayed(EmailDocument document, EmailAddress headerFrom) => EmailSmtpAddress.Normalize(document.Sender) != null && !EmailSmtpAddress.HasNativeType(document.Sender) &&
        !string.Equals(document.From!.DisplayName, headerFrom.DisplayName, StringComparison.OrdinalIgnoreCase);

    /// <summary>
    /// Finds the SMTP address of a sender whom Outlook names only the way Exchange does, as in the calendar of the organizer.
    /// The list of people has the same person with both names, and marks the organizer.
    /// </summary>
    internal static void ResolveSenders(EmailDocument document) {
        EmailAddress? organizer = document.OutlookItemKind != OutlookItemKind.Appointment || IsResponse(GetMethod(document)) ? null
            : document.Appointment?.Organizer ?? document.From;
        if (IsUnresolved(organizer) && FindRow(organizer!.Address!) == null) {
            EmailRecipient[] marked = document.Recipients.Where(recipient => (recipient.Mapi.GetNullableValue(RecipientFlags) & OrganizerRecipient) > 0).ToArray();
            if (marked.Length == 1) Resolve(organizer.Address!, marked[0].Address);
        }
        foreach (EmailAddress? address in new[] { document.From, document.Sender, document.Appointment?.Organizer }) {
            if (IsUnresolved(address) && FindRow(address!.Address!) is { } row) Resolve(address.Address!, row);
        }

        static bool IsUnresolved(EmailAddress? address) => EmailSmtpAddress.HasNativeType(address) && !string.IsNullOrWhiteSpace(address!.Address) &&
            !IsPlaceholder(address) && EmailSmtpAddress.NormalizeValue(address.Address) == null;

        EmailAddress? FindRow(string name) => document.Recipients.Select(recipient => recipient.Address).FirstOrDefault(address =>
            string.Equals(address.RawValue, name, StringComparison.OrdinalIgnoreCase) && EmailSmtpAddress.NormalizeValue(address.Address) != null);

        void Resolve(string name, EmailAddress known) {
            if (EmailSmtpAddress.NormalizeValue(known.Address) is not { } mailbox) return;
            foreach (EmailAddress? address in new[] { document.From, document.Sender, document.Appointment?.Organizer }) {
                if (!IsUnresolved(address) || !string.Equals(address!.Address, name, StringComparison.OrdinalIgnoreCase)) continue;
                address.RawValue = name;
                address.Address = mailbox;
                address.DisplayName ??= known.DisplayName;
            }
        }
    }

    /// <summary>Outlook takes the organizer of a meeting from the represented sender, and the responder from it in a response.</summary>
    internal static EmailAddress? GetRepresentedSender(EmailDocument document) =>
        document.Appointment?.Organizer is EmailAddress organizer && !IsResponse(GetMethod(document)) ? organizer : document.From;

    /// <summary>Tells whether only the retained headers can say who wrote the message, because Outlook has the organizer in that place.</summary>
    internal static bool HidesAuthor(EmailDocument document) => HasSeparateOrganizer(document) && !IsResponse(GetMethod(document)) &&
        EmailSmtpAddress.Normalize(document.From) != null;

    private static string MessageClassForMethod(string method, IEnumerable<IcsProperty> properties) {
        if (method == "REQUEST") return "IPM.Schedule.Meeting.Request";
        if (method == "CANCEL") return "IPM.Schedule.Meeting.Canceled";
        if (!IsResponse(method)) return "IPM.Appointment";
        string? participation = properties.Where(property => property.Name == "ATTENDEE")
            .Select(property => property.Parameters.TryGetValue("PARTSTAT", out string? value) ? value : null)
            .FirstOrDefault(value => !string.IsNullOrWhiteSpace(value));
        if (string.Equals(participation, "TENTATIVE", StringComparison.OrdinalIgnoreCase)) return TentativeResponseClass;
        if (string.Equals(participation, "DECLINED", StringComparison.OrdinalIgnoreCase)) return DeclinedResponseClass;
        // Proposing another time without an answer leaves the meeting open.
        return method == "COUNTER" && !string.Equals(participation, "ACCEPTED", StringComparison.OrdinalIgnoreCase)
            ? TentativeResponseClass
            : AcceptedResponseClass;
    }

    private static int? ParseParticipation(string? value) =>
        string.Equals(value, "TENTATIVE", StringComparison.OrdinalIgnoreCase) ? 2 :
        string.Equals(value, "ACCEPTED", StringComparison.OrdinalIgnoreCase) ? 3 :
        string.Equals(value, "DECLINED", StringComparison.OrdinalIgnoreCase) ? 4 : (int?)null;

    private static string? FormatParticipation(int? trackStatus) => trackStatus switch {
        2 => "TENTATIVE",
        1 or 3 => "ACCEPTED",
        4 => "DECLINED",
        _ => null
    };

    private static void WriteOrganizerAndAttendees(EmailContentLineOutput output, EmailDocument document) {
        string method = GetMethod(document);
        EmailAddress? organizer = GetOrganizer(document, method);
        if (!IsResponse(method)) {
            WriteOrganizer(output, organizer, HasSeparateOrganizer(document) && !IsSameMailbox(document.Sender, document.From) ? null : document.Sender);
            WriteAttendees(output, document);
            return;
        }
        // RFC 5546 section 3.2.3: a response names the organizer it goes to and only the attendee who answers.
        WriteOrganizer(output, organizer);
        string? responder = EmailSmtpAddress.Normalize(document.From);
        if (responder == null) return;
        string messageClass = GetMessageClass(document);
        string participation = messageClass.IndexOf(".Tent", StringComparison.OrdinalIgnoreCase) >= 0 ? "TENTATIVE" :
            messageClass.IndexOf(".Neg", StringComparison.OrdinalIgnoreCase) >= 0 ? "DECLINED" : "ACCEPTED";
        AppendLine(output, string.Concat("ATTENDEE;PARTSTAT=", participation, FormatCommonName(document.From!),
            ":mailto:", EscapeUriValue(responder)));
    }

    private static void WriteOrganizer(EmailContentLineOutput output, EmailAddress? address, EmailAddress? sender = null) {
        string? mailbox = EmailSmtpAddress.Normalize(address);
        if (mailbox == null) return;
        string organizer = string.Concat("ORGANIZER", FormatCommonName(address!));
        string? sentBy = EmailSmtpAddress.Normalize(sender);
        if (sentBy != null && !string.Equals(sentBy, mailbox, StringComparison.OrdinalIgnoreCase))
            organizer += string.Concat(";SENT-BY=\"mailto:", EscapeParameter(EscapeUriValue(sentBy)), "\"");
        AppendLine(output, string.Concat(organizer, ":mailto:", EscapeUriValue(mailbox)));
    }

    private static string FormatCommonName(EmailAddress address) => string.IsNullOrWhiteSpace(address.DisplayName)
        ? string.Empty
        : string.Concat(";CN=\"", EscapeParameter(address.DisplayName!), "\"");

    private static void WriteAttendees(EmailContentLineOutput output, EmailDocument document) {
        if (!HasAttendees(document)) return;
        bool isRequest = document.OutlookItemKind != OutlookItemKind.Task && GetMethod(document) == "REQUEST";
        bool? asksForReply = document.Mapi.GetNullableValue(ResponseRequested);
        foreach (EmailRecipient recipient in GetInvited(document).Where(IsCalendarRecipient)) {
            string? mailbox = GetPortableAttendeeMailbox(recipient.Address);
            if (mailbox == null) continue;
            bool isPlace = recipient.Kind == EmailRecipientKind.Room || recipient.Kind == EmailRecipientKind.Resource;
            string attendee = string.Concat("ATTENDEE;ROLE=", recipient.Kind == EmailRecipientKind.Cc ? "OPT-PARTICIPANT" :
                isPlace ? "NON-PARTICIPANT" : "REQ-PARTICIPANT");
            if (isPlace) attendee += recipient.Kind == EmailRecipientKind.Room ? ";CUTYPE=ROOM" : ";CUTYPE=RESOURCE";
            attendee += FormatCommonName(recipient.Address);
            string? participation = FormatParticipation(recipient.Mapi.GetNullableValue(RecipientTrackStatus));
            if (participation != null) attendee += string.Concat(";PARTSTAT=", participation);
            if (recipient.Mapi.GetNullableValue(ResponseRequested) ?? asksForReply ?? (isRequest && participation == null)) attendee += ";RSVP=TRUE";
            if (recipient.Mapi.GetNullableValue(RecipientTrackStatusTime) is DateTimeOffset answered && participation != null)
                attendee += string.Concat(";X-MS-OLK-RESPTIME=", FormatUtc(answered));
            AppendLine(output, string.Concat(attendee, ":mailto:", EscapeUriValue(mailbox)));
        }
    }

    /// <summary>
    /// Gets the UID that every message about this meeting has. Outlook keeps it in the global object identifier, and an item
    /// made in code gets one of its own.
    /// </summary>
    internal static string GetUid(EmailDocument document) {
        string? uid = OutlookMeetingIdentity.GetUid(document.Appointment);
        if (uid != null) return uid;
        if (!string.IsNullOrWhiteSpace(document.MessageId)) return document.MessageId!.Trim().Trim('<', '>');
        if (!IsStoredItem(document)) return document.CalendarIdentity.Uid;
        byte[]? searchKey = document.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.SearchKey);
        return searchKey is { Length: > 0 }
            ? string.Concat(OutlookMeetingIdentity.GetUid(searchKey), "@officeimo.local")
            : CreateDeterministicUid(document, document.Appointment?.Start ?? document.Task?.Start ?? document.Task?.Due);
    }

    /// <summary>Tells whether the item was read from an Outlook format. An item made in code can also have MAPI properties.</summary>
    internal static bool IsStoredItem(EmailDocument document) => document.Format == EmailFileFormat.Tnef ||
        document.Mapi.GetValueOrDefault(MapiKnownProperties.PidTag.MessageClass) != null;

    /// <summary>
    /// Creates the identifier of an appointment made in code. A calendar written before and after it was saved in Outlook's
    /// format then has the same UID, and later messages about a meeting belong together.
    /// </summary>
    internal static byte[]? CreateMeetingIdentity(EmailDocument document) =>
        !IsStoredItem(document) && document.Appointment != null
            ? OutlookMeetingIdentity.Create(GetUid(document))
            : null;

    /// <summary>
    /// Gets the identifier of a message. Outlook has no other place for the UID of a task, so a task made in code has it there,
    /// like one that was read from a calendar.
    /// </summary>
    internal static string? GetMessageId(EmailDocument document) => !string.IsNullOrWhiteSpace(document.MessageId)
        ? document.MessageId!.Trim().Trim('<', '>')
        : document.OutlookItemKind == OutlookItemKind.Task && document.Task != null && (document.TaskCommunication?.Kind ?? OutlookTaskCommunicationKind.None) == OutlookTaskCommunicationKind.None &&
            !IsStoredItem(document) ? document.CalendarIdentity.Uid : null;

    /// <summary>
    /// Gets when this version of the item was made. A calendar uses it to tell a newer message from an older one, so it cannot
    /// be the time of the meeting.
    /// </summary>
    private static DateTimeOffset GetTimestamp(EmailDocument document) {
        string method = GetMethod(document);
        OutlookMeetingCommunication? communication = document.MeetingCommunication;
        return (IsResponse(method) ? communication?.AttendeeCriticalChange : communication?.OwnerCriticalChange) ??
            (method == "PUBLISH" ? document.MessageMetadata.ModifiedDate : null) ?? document.Date ?? document.MessageMetadata.ModifiedDate ?? document.MessageMetadata.CreatedDate ??
            // An undated message is as new as the calendar made from it. An undated appointment gives the same calendar each time.
            (!IsStoredItem(document) || method != "PUBLISH" ? document.CalendarIdentity.CreatedAt : DeterministicEpoch);
    }

    /// <summary>Writes which occurrence of a series an update, cancellation or response is about.</summary>
    private static void WriteRecurrenceId(EmailContentLineOutput output, EmailDocument document, OutlookAppointment appointment) {
        if (!(OutlookMeetingIdentity.GetOccurrenceDate(appointment.GlobalObjectId) is DateTime date)) return;
        if (appointment.IsAllDay == true) {
            AppendTemporal(output, "RECURRENCE-ID", IcsTemporalValue.Date(date));
            return;
        }
        if (document.Mapi.GetNullableValue(ExceptionReplaceTime) is DateTimeOffset replaced) {
            AppendTemporal(output, "RECURRENCE-ID", ToEventTime(replaced, appointment.StartTimeZone));
            return;
        }
        // The date in the identifier is local. Outlook packs the time as hour, minute and second in 6-bit fields.
        OutlookTimeZoneDefinition? zone = AsUsable(appointment.StartTimeZone);
        TimeSpan? time = document.Mapi.GetNullableValue(StartRecurrenceTime) is int packed
            ? new TimeSpan(packed >> 12, packed >> 6 & 0x3F, packed & 0x3F)
            : appointment.Start.HasValue
                ? (ToEventTime(appointment.Start.Value, zone).Value).TimeOfDay
                : null;
        if (time.HasValue) AppendTemporal(output, "RECURRENCE-ID", OutlookRecurrenceIcsConverter.ToTemporal(
            date.Add(time.Value), zone?.KeyName ?? OutlookTimeZoneRules.UtcKeyName, dateOnly: false));
    }

    private static void WriteMeetingState(EmailContentLineOutput output, EmailDocument document, string method) {
        OutlookMeetingCommunication? item = document.MeetingCommunication;
        int status = document.Appointment?.MeetingStatus ?? 0;
        if (method == "CANCEL" || (status & CancelledFlag) != 0) AppendLine(output, "STATUS:CANCELLED");
        // A meeting that was received is tentative until it is answered, which says nothing about the meeting itself.
        else if (method == "REQUEST" ? item?.IntendedBusyStatus == TentativeBusyStatus
                : method == "PUBLISH" && document.Appointment?.BusyStatus == TentativeBusyStatus && (status & ReceivedFlag) == 0)
            AppendLine(output, "STATUS:TENTATIVE");
        if (item == null) return;
        if (item.IntendedBusyStatus.HasValue)
            AppendLine(output, string.Concat("X-MICROSOFT-CDO-INTENDEDSTATUS:", FormatBusyStatus(item.IntendedBusyStatus.Value)));
        AppendDateTime(output, "X-MICROSOFT-CDO-OWNER-CRITICAL-CHANGE", item.OwnerCriticalChange);
        AppendDateTime(output, "X-MICROSOFT-CDO-ATTENDEE-CRITICAL-CHANGE", item.AttendeeCriticalChange);
        AppendDateTime(output, "X-MICROSOFT-CDO-REPLYTIME", item.ReplyAt);
        AppendInteger(output, "X-OFFICEIMO-MEETING-TYPE", item.RequestTypeValue);
        AppendBoolean(output, "X-OFFICEIMO-SILENT-RESPONSE", item.IsSilent);
        AppendText(output, "X-OFFICEIMO-REPLY-NAME", item.ReplyName);
        if (method != "COUNTER") return;
        AppendDateTime(output, "X-MS-OLK-ORIGINALSTART", document.Appointment?.Start);
        AppendDateTime(output, "X-MS-OLK-ORIGINALEND", document.Appointment?.End);
    }

    private static IEnumerable<string> GetAttendees(IEnumerable<IcsProperty> properties, bool optional) {
        foreach (IcsProperty property in properties.Where(property => property.Name == "ATTENDEE" && !IsPlace(property))) {
            bool isOptional = property.Parameters.TryGetValue("ROLE", out string? role) &&
                string.Equals(role, "OPT-PARTICIPANT", StringComparison.OrdinalIgnoreCase);
            if (isOptional != optional) continue;
            yield return property.Parameters.TryGetValue("CN", out string? name) && !string.IsNullOrWhiteSpace(name)
                ? name
                : StripMailTo(property.Value) ?? property.Value;
        }
    }

    private static bool IsPlace(IcsProperty attendee) => attendee.Parameters.TryGetValue("CUTYPE", out string? type) &&
        (type.Equals("ROOM", StringComparison.OrdinalIgnoreCase) || type.Equals("RESOURCE", StringComparison.OrdinalIgnoreCase));

    private static bool AsksForReply(IcsProperty attendee) =>
        attendee.Parameters.TryGetValue("RSVP", out string? value) && ParseBoolean(value) == true;

    /// <summary>An organizer who also gets the message is not one of the attendees unless the calendar says so.</summary>
    private static void MarkOrganizer(IReadOnlyList<IcsProperty> properties, EmailDocument document, string method) {
        EmailAddress?[] attendees = properties.Where(property => property.Name == "ATTENDEE").Select(ToAddress).ToArray();
        if (attendees.Length == 0 && method != "REQUEST" && method != "CANCEL") return;
        EmailAddress? organizer = ToAddress(GetProperty(properties, "ORGANIZER"));
        foreach (EmailRecipient recipient in document.Recipients.Where(recipient => IsCalendarRecipient(recipient) &&
                     IsSameMailbox(organizer, recipient.Address) && !attendees.Any(attendee => IsSameMailbox(attendee, recipient.Address))))
            recipient.Mapi.Set(RecipientFlags, SendableRecipient | OrganizerRecipient);
    }

    private static void AddAttendeeRecipients(IReadOnlyList<IcsProperty> properties, EmailDocument document, string method) {
        MarkOrganizer(properties, document, method);
        bool? stated = ParseBoolean(GetValue(properties, "X-MICROSOFT-ISRESPONSEREQUESTED"));
        bool asksForReply = stated ?? properties.Any(property => property.Name == "ATTENDEE" && AsksForReply(property));
        if (stated.HasValue || asksForReply || method == "REQUEST") document.Mapi.Set(ResponseRequested, asksForReply);
        var recipients = new Dictionary<string, List<EmailRecipient>>(StringComparer.OrdinalIgnoreCase);
        foreach (EmailRecipient recipient in document.Recipients) Remember(recipient);
        foreach (IcsProperty property in properties.Where(property => property.Name == "ATTENDEE")) {
            string? address = StripMailTo(property.Value);
            if (string.IsNullOrWhiteSpace(address)) continue;
            bool optional = property.Parameters.TryGetValue("ROLE", out string? role) &&
                string.Equals(role, "OPT-PARTICIPANT", StringComparison.OrdinalIgnoreCase);
            EmailRecipientKind kind = optional ? EmailRecipientKind.Cc : EmailRecipientKind.To;
            if (property.Parameters.TryGetValue("CUTYPE", out string? calendarUserType)) {
                if (calendarUserType.Equals("ROOM", StringComparison.OrdinalIgnoreCase)) kind = EmailRecipientKind.Room;
                else if (calendarUserType.Equals("RESOURCE", StringComparison.OrdinalIgnoreCase)) {
                    kind = EmailRecipientKind.Resource;
                }
            }
            property.Parameters.TryGetValue("CN", out string? name);
            // One mailbox can be both a To and a Cc recipient.
            EmailRecipient? recipient = recipients.TryGetValue(address!, out List<EmailRecipient>? sameAddress)
                ? sameAddress.FirstOrDefault(existing => existing.Kind == kind) ?? sameAddress[0] : null;
            if (recipient == null) {
                recipient = new EmailRecipient(kind, new EmailAddress(address!, name));
                document.RecipientList.Add(recipient);
                Remember(recipient);
            } else {
                // Calendar projection must never promote an envelope Bcc address into a
                // visible To/Cc header during later MIME serialization.
                if (recipient.Kind != EmailRecipientKind.Bcc) recipient.Kind = kind;
                string? current = recipient.Address.DisplayName;
                if (string.IsNullOrWhiteSpace(current) || string.Equals(current, address, StringComparison.OrdinalIgnoreCase)) {
                    recipient.Address.DisplayName = name ?? current;
                }
            }
            if (property.Parameters.TryGetValue("PARTSTAT", out string? participation) && ParseParticipation(participation) is int trackStatus)
                recipient.Mapi.Set(RecipientTrackStatus, trackStatus);
            if (AsksForReply(property) != asksForReply) recipient.Mapi.Set(ResponseRequested, !asksForReply);
            if (property.Parameters.TryGetValue("X-MS-OLK-RESPTIME", out string? answered) && ParseUtc(answered) is DateTimeOffset time)
                recipient.Mapi.Set(RecipientTrackStatusTime, time);
        }

        void Remember(EmailRecipient recipient) {
            if (recipient.Address.Address is not { } address) return;
            if (!recipients.TryGetValue(address, out List<EmailRecipient>? same)) recipients.Add(address, same = new List<EmailRecipient>(1));
            same.Add(recipient);
        }
    }

    /// <summary>
    /// Gets the people of an item without those whom Outlook lists but does not ask to come: the organizer, and somebody who was
    /// removed. Outlook does not always mark the row of the organizer. It writes the flags for every row though, while a
    /// calendar that names its organizer as an attendee leaves a row without any.
    /// </summary>
    internal static IEnumerable<EmailRecipient> GetInvited(EmailDocument document) {
        EmailAddress? organizer = document.OutlookItemKind == OutlookItemKind.Appointment && !IsResponse(GetMethod(document)) ? GetOrganizer(document) : null;
        return document.Recipients.Where(recipient => !(recipient.Mapi.GetNullableValue(RecipientFlags) is int flags) ||
            (flags & (OrganizerRecipient | DeletedRecipient)) == 0 && !IsSameMailbox(organizer, recipient.Address));
    }

    private static bool IsCalendarRecipient(EmailRecipient recipient) =>
        recipient.Kind is EmailRecipientKind.To or EmailRecipientKind.Cc or EmailRecipientKind.Room or EmailRecipientKind.Resource;

    private static bool HasCalendarRecipients(EmailDocument document) => document.Recipients.Any(IsCalendarRecipient);

    /// <summary>Gets the SMTP mailbox represented in an iCalendar attendee URI, including a resolved native address.</summary>
    internal static string? GetPortableAttendeeMailbox(EmailAddress? address) =>
        EmailSmtpAddress.NormalizeValue(address?.Address);
}
