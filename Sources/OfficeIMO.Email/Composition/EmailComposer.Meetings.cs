namespace OfficeIMO.Email;

internal static partial class EmailComposer {
    private const int FreeBusyStatus = 0;
    private const int TentativeBusyStatus = 1;
    private const int BusyBusyStatus = 2;

    /// <summary>
    /// Creates an invitation without recipients. Add the attendees before saving. The meeting gets a <see cref="OutlookAppointment.Uid"/>
    /// unless it has one. Keep the saved request, or the UID, to update or cancel the meeting later.
    /// </summary>
    /// <param name="organizer">The sender, whom the attendees answer.</param>
    /// <param name="subject">The subject of the meeting.</param>
    /// <param name="appointment">Time, place, reminder and series. It is copied. <see cref="OutlookAppointment.BusyStatus"/> says how the
    /// time is shown to attendees once they accept.</param>
    /// <param name="text">Description of the meeting. Without one, EML says in a text when and where it takes place.</param>
    /// <param name="options">Only the date applies to an invitation.</param>
    public static EmailCompositionResult MeetingRequest(EmailAddress organizer, string subject, OutlookAppointment appointment, string? text = null,
        EmailCompositionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(organizer);
        ArgumentNullException.ThrowIfNull(subject);
        ArgumentNullException.ThrowIfNull(appointment);
        string address = Smtp(organizer) ?? throw new ArgumentException("A usable SMTP organizer is required.", nameof(organizer));
        if (!appointment.Start.HasValue) throw new ArgumentException("A meeting needs a start.", nameof(appointment));
        OutlookAppointment meeting = CopyMeeting(appointment);
        if (meeting.Uid == null) meeting.Uid = new CalendarItemIdentity().Uid;
        meeting.Organizer = null;
        EmailDocument draft = CreateMeetingDraft(meeting, OutlookMeetingCommunicationKind.RequestOrUpdate, options);
        draft.From = CopyAddress(organizer, address);
        draft.Subject = subject;
        draft.Body.Text = text;
        MarkAsRequest(draft, appointment.BusyStatus ?? BusyBusyStatus);
        return new EmailCompositionResult(draft, Array.Empty<EmailDiagnostic>());
    }

    /// <summary>
    /// Creates the next version of a meeting for the same attendees. Change the time, the place or anything else in the draft before saving.
    /// </summary>
    /// <param name="request">The latest request or update that was sent, or the organizer's own calendar item.</param>
    /// <param name="text">New description. The one of the request stays when omitted.</param>
    /// <param name="options">Only the date and the limit for references apply.</param>
    /// <remarks>Attachments are shared with the request, so keep it open until the draft is saved.</remarks>
    public static EmailCompositionResult MeetingUpdate(EmailDocument request, string? text = null, EmailCompositionOptions? options = null) {
        OutlookAppointment appointment = GetMeeting(request);
        EmailDocument draft = CreateMeetingDraft(CopyMeeting(appointment), OutlookMeetingCommunicationKind.RequestOrUpdate, options);
        draft.Subject = IcsCalendarCodec.GetSummary(request);
        var diagnostics = new List<EmailDiagnostic>();
        CopyMeetingMessage(request, draft, text, options, diagnostics, isUpdate: true);
        // A received request is tentative until it is answered. That is not what the organizer intends.
        int? busyStatus = request.MeetingCommunication?.IntendedBusyStatus ?? appointment.BusyStatus;
        if (request.MeetingCommunication?.IntendedBusyStatus == null && busyStatus == TentativeBusyStatus &&
            IcsCalendarCodec.IsMeetingMessage(request)) busyStatus = null;
        MarkAsRequest(draft, busyStatus ?? BusyBusyStatus);
        return new EmailCompositionResult(draft, diagnostics.AsReadOnly());
    }

    /// <summary>Cancels a meeting for all its attendees.</summary>
    /// <param name="request">The latest request or update that was sent, or the organizer's own calendar item.</param>
    /// <param name="text">What to tell the attendees. The description of the meeting stays when omitted.</param>
    /// <param name="options">Only the date and the limit for references apply.</param>
    public static EmailCompositionResult MeetingCancellation(EmailDocument request, string? text = null, EmailCompositionOptions? options = null) {
        OutlookAppointment meeting = CopyMeeting(GetMeeting(request));
        // MS-OXOCAL 3.1.4.9.
        meeting.MeetingStatus = IcsCalendarCodec.CancelledMeeting;
        meeting.BusyStatus = FreeBusyStatus;
        new OutlookReminder().CopyTo(meeting.Reminder);
        EmailDocument draft = CreateMeetingDraft(meeting, OutlookMeetingCommunicationKind.Cancellation, options);
        draft.MeetingCommunication!.IntendedBusyStatus = FreeBusyStatus;
        SetMeetingSubject(draft, "Canceled: ", request);
        var diagnostics = new List<EmailDiagnostic>();
        CopyMeetingMessage(request, draft, text, options, diagnostics, isUpdate: false);
        return new EmailCompositionResult(draft, diagnostics.AsReadOnly());
    }

    /// <summary>Answers a request or update. The answer goes to the organizer.</summary>
    /// <param name="request">The request that was received.</param>
    /// <param name="attendee">Who answers. Use the address that was invited, because the organizer finds the attendee by it.</param>
    /// <param name="response">Whether the attendee accepts, tentatively accepts or declines.</param>
    /// <param name="text">A comment for the organizer.</param>
    /// <param name="options">Only the date and the limit for references apply.</param>
    public static EmailCompositionResult MeetingResponse(EmailDocument request, EmailAddress attendee, OutlookMeetingCommunicationKind response,
        string? text = null, EmailCompositionOptions? options = null) {
        ArgumentNullException.ThrowIfNull(attendee);
        string prefix = response switch {
            OutlookMeetingCommunicationKind.ResponseAccepted => "Accepted: ",
            OutlookMeetingCommunicationKind.ResponseTentative => "Tentative: ",
            OutlookMeetingCommunicationKind.ResponseDeclined => "Declined: ",
            _ => throw new ArgumentOutOfRangeException(nameof(response), "The response must accept, tentatively accept or decline.")
        };
        string address = Smtp(attendee) ?? throw new ArgumentException("A usable SMTP attendee is required.", nameof(attendee));
        OutlookAppointment appointment = GetMeeting(request);
        if (IcsCalendarCodec.GetMethod(request) == "CANCEL") throw new InvalidOperationException("This message cancels the meeting, so there is nothing to answer.");
        OutlookAppointment meeting = CopyMeeting(appointment);
        int intended = request.MeetingCommunication?.IntendedBusyStatus ?? (appointment.BusyStatus == FreeBusyStatus ? FreeBusyStatus : BusyBusyStatus);
        meeting.BusyStatus = response == OutlookMeetingCommunicationKind.ResponseDeclined || intended == FreeBusyStatus ? FreeBusyStatus
            : response == OutlookMeetingCommunicationKind.ResponseTentative ? TentativeBusyStatus : intended;
        meeting.MeetingStatus = null;
        meeting.Organizer = null;
        new OutlookReminder().CopyTo(meeting.Reminder);
        EmailDocument draft = CreateMeetingDraft(meeting, response, options);
        var diagnostics = new List<EmailDiagnostic>();
        SetMeetingIdentity(request, draft, diagnostics);
        IcsCalendarCodec.SeparateOccurrences(request, meeting, keepText: false);
        SetMeetingSubject(draft, prefix, request);
        draft.From = CopyAddress(attendee, address);
        draft.Body.Text = text;
        draft.MessageMetadata.Sensitivity = request.MessageMetadata.Sensitivity;
        EmailAddress? organizer = IcsCalendarCodec.GetOrganizer(request);
        if (Smtp(organizer) is string mailbox) draft.RecipientList.Add(new EmailRecipient(EmailRecipientKind.To, CopyAddress(organizer!, mailbox)));
        else diagnostics.Add(CreateOrganizerDiagnostic());
        if (!IcsCalendarCodec.IsInvited(request, draft.From)) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_ATTENDEE_NOT_INVITED",
                "The request does not name this attendee, so the organizer may not recognize the answer."));
        }
        ApplyThreading(request, draft, GetMaxReferences(options), diagnostics);
        return new EmailCompositionResult(draft, diagnostics.AsReadOnly());
    }

    private static OutlookAppointment GetMeeting(EmailDocument request) {
        ArgumentNullException.ThrowIfNull(request);
        if (request.Appointment == null) throw new InvalidOperationException("This message has no meeting. Use an invitation, an update or a calendar item with an Appointment.");
        if (IcsCalendarCodec.GetMethod(request) is "REPLY" or "COUNTER")
            throw new InvalidOperationException("This message is the answer of an attendee, not a request. Use the request it belongs to.");
        return request.Appointment;
    }

    /// <summary>Copies a meeting without what is calculated from its times and attendees, because both can still change.</summary>
    private static OutlookAppointment CopyMeeting(OutlookAppointment source) {
        OutlookAppointment meeting = source.Clone();
        meeting.AllAttendees = meeting.RequiredAttendees = meeting.OptionalAttendees = null;
        meeting.ResponseStatus = meeting.ClientIntentFlags = null;
        if (meeting.Start.HasValue && meeting.End.HasValue) meeting.DurationMinutes = null;
        if (meeting.ReminderDeltaMinutes.HasValue) meeting.ReminderTime = meeting.ReminderSignalTime = null;
        return meeting;
    }

    private static EmailDocument CreateMeetingDraft(OutlookAppointment meeting, OutlookMeetingCommunicationKind kind, EmailCompositionOptions? options) {
        // Calendars and mail headers have whole seconds, so every format gets the same time.
        DateTimeOffset date = options?.Date ?? DateTimeOffset.UtcNow;
        date = date.AddTicks(-(date.Ticks % TimeSpan.TicksPerSecond));
        bool isResponse = kind is not (OutlookMeetingCommunicationKind.RequestOrUpdate or OutlookMeetingCommunicationKind.Cancellation);
        var draft = new EmailDocument {
            Format = EmailFileFormat.Eml,
            OutlookItemKind = OutlookItemKind.Appointment,
            Appointment = meeting,
            Date = date,
            MeetingCommunication = new OutlookMeetingCommunication {
                Kind = kind,
                OwnerCriticalChange = isResponse ? null : date,
                AttendeeCriticalChange = isResponse ? date : null
            }
        };
        draft.MessageClass = MsgWriter.ResolveMessageClass(draft);
        draft.MessageMetadata.IsDraft = true;
        draft.Body.TextCharset = "utf-8";
        return draft;
    }

    private static void MarkAsRequest(EmailDocument draft, int busyStatus) {
        OutlookAppointment meeting = draft.Appointment!;
        meeting.Sequence ??= 0;
        meeting.MeetingStatus = IcsCalendarCodec.ReceivedMeeting;
        meeting.BusyStatus = busyStatus == FreeBusyStatus ? FreeBusyStatus : TentativeBusyStatus;
        draft.MeetingCommunication!.IntendedBusyStatus = busyStatus;
        draft.MeetingCommunication.RequestType = meeting.Sequence > 0 ? OutlookMeetingRequestTypes.FullUpdate : OutlookMeetingRequestTypes.InitialRequest;
        if (!IcsCalendarCodec.HasResponseRequest(draft)) IcsCalendarCodec.SetResponseRequest(draft, true);
    }

    /// <summary>Keeps the meeting, and the occurrence of it, that a message is about.</summary>
    private static void SetMeetingIdentity(EmailDocument request, EmailDocument draft, List<EmailDiagnostic> diagnostics) {
        if (draft.Appointment!.Uid == null) {
            draft.Appointment.Uid = IcsCalendarCodec.GetUid(request);
            // Outlook leaves the identifier out of many items it saves as MSG, and the people invited have the one it uses.
            if (IcsCalendarCodec.IsStoredItem(request)) diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_MEETING_IDENTIFIER_MISSING",
                "The item does not have the identifier of its meeting, so other calendars take the message for one about a new meeting. Set OutlookAppointment.Uid to the UID the invitation has.",
                OfficeDiagnosticSeverity.Warning, "appointment/uid"));
        }
        IcsCalendarCodec.CopyOccurrence(request, draft);
        // The request can be a draft whose text was changed to another link to join.
        draft.Appointment.Location = IcsCalendarCodec.GetMeetingLocation(request);
    }

    private static void SetMeetingSubject(EmailDocument draft, string prefix, EmailDocument request) {
        string summary = IcsCalendarCodec.GetSummary(request) ?? string.Empty;
        draft.Subject = prefix + summary;
        draft.MessageMetadata.SubjectPrefix = prefix;
        draft.MessageMetadata.NormalizedSubject = summary;
    }

    /// <summary>Takes over what the organizer sends again with a later version of the same meeting.</summary>
    private static void CopyMeetingMessage(EmailDocument request, EmailDocument draft, string? text, EmailCompositionOptions? options,
        List<EmailDiagnostic> diagnostics, bool isUpdate) {
        SetMeetingIdentity(request, draft, diagnostics);
        OutlookAppointment meeting = draft.Appointment!;
        bool losesOccurrenceText = IcsCalendarCodec.SeparateOccurrences(request, meeting, keepText: isUpdate && text == null);
        int sequence = Math.Max(0, meeting.Sequence ?? 0);
        meeting.Sequence = sequence == int.MaxValue ? sequence : sequence + 1;
        draft.From = EmailDocument.CopyAddress(request.From);
        draft.Sender = EmailDocument.CopyAddress(request.Sender);
        if (Smtp(IcsCalendarCodec.GetOrganizer(request) ?? request.From) == null) diagnostics.Add(CreateOrganizerDiagnostic());
        draft.MessageMetadata.Sensitivity = request.MessageMetadata.Sensitivity;
        draft.MessageMetadata.Importance = request.MessageMetadata.Importance;
        draft.MessageMetadata.Priority = request.MessageMetadata.Priority;
        foreach (string category in request.MessageMetadata.Categories) draft.MessageMetadata.Categories.Add(category);
        IcsCalendarCodec.CalendarItem? calendar = IcsCalendarCodec.ReadMeeting(request);
        if (IcsCalendarCodec.CopyAttendees(request, calendar, draft) is > 0 and int others) diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_RECIPIENT_OMITTED",
            others.ToString(CultureInfo.InvariantCulture) + " recipients of the request are not attendees in its calendar, so they were left out. Add them to the draft to invite them.",
            OfficeDiagnosticSeverity.Warning, "recipients"));
        bool keepsBody = false;
        if (text != null) draft.Body.Text = text;
        else if (!IcsCalendarCodec.TryUseCalendarDescription(request, calendar, draft.Body)) {
            request.Body.CopyTo(draft.Body);
            keepsBody = true;
            // A calendar has no other description than the text.
            draft.Body.Text = IcsCalendarCodec.GetPlainText(draft.Body);
        }
        // Nobody joins a meeting that is cancelled, so only an update needs the rest of the calendar.
        if (isUpdate) {
            IReadOnlyList<string> omitted = IcsCalendarCodec.KeepMeetingLinks(request, calendar, text, draft, losesOccurrenceText);
            if (omitted.Count > 0) diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_CALENDAR_DATA_OMITTED",
                "The update does not have this data of the request, for which an appointment has no field or which was in the replaced text: " + string.Join(", ", omitted) + ".",
                OfficeDiagnosticSeverity.Warning, "calendar"));
        }
        for (int index = 0; index < request.Attachments.Count; index++) {
            EmailAttachment attachment = request.Attachments[index];
            // A picture belongs to the text that shows it.
            bool isPicture = (attachment.IsInline || attachment.IsMimeRelated) && attachment.ContentType?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) == true;
            bool isShown = isPicture && keepsBody || IsShownIn(draft.Body.Html, attachment);
            if (!isShown && (isPicture || !isUpdate)) continue;
            // The calendar is written again. Its copy as a file, which Google adds, would still have the old times.
            if (IcsCalendarCodec.IsCalendarOfMeeting(request, attachment)) continue;
            if (attachment.IsDetachedSignature || attachment.IsHidden && !isShown) {
                diagnostics.Add(new EmailDiagnostic("EMAIL_COMPOSITION_ATTACHMENT_OMITTED",
                    "A signature or an attachment that Outlook hides belongs to the original message and was not copied.",
                    OfficeDiagnosticSeverity.Information, "attachments/" + index.ToString(CultureInfo.InvariantCulture)));
                continue;
            }
            draft.AttachmentList.Add(attachment.CreateCopy());
        }
        ApplyThreading(request, draft, GetMaxReferences(options), diagnostics);
    }

    private static bool IsShownIn(string? html, EmailAttachment attachment) => html != null &&
        (attachment.ContentId != null && MimeRelatedResourceReference.ContainsContentId(html, attachment.ContentId) ||
            attachment.ContentLocation != null && MimeRelatedResourceReference.ContainsContentLocation(html, attachment.ContentLocation));

    private static EmailDiagnostic CreateOrganizerDiagnostic() => new EmailDiagnostic("EMAIL_COMPOSITION_UNRESOLVED_ADDRESS",
        "The organizer is missing or requires external address resolution.");

    private static int GetMaxReferences(EmailCompositionOptions? options) => options?.MaxReferences is not int maximum ? 100
        : maximum is >= 1 and <= 1000 ? maximum : throw new ArgumentOutOfRangeException(nameof(options), "MaxReferences must be from 1 to 1000.");
}
