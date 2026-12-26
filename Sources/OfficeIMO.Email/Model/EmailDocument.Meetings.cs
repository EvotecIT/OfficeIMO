namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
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
    public static EmailCompositionResult CreateMeetingRequest(EmailAddress organizer, string subject, OutlookAppointment appointment,
        string? text = null, EmailCompositionOptions? options = null) =>
        EmailComposer.MeetingRequest(organizer, subject, appointment, text, options);

    /// <summary>
    /// Creates the next version of this meeting for the same attendees. Change the time, the place or anything else in the draft
    /// before saving. Call it on the latest request or update that was sent, or on the organizer's own calendar item.
    /// </summary>
    /// <param name="text">New description. The one of the request stays when omitted.</param>
    /// <param name="options">Only the date and the limit for references apply.</param>
    /// <remarks>Attachments are shared with this message, so keep it open until the draft is saved.</remarks>
    /// <exception cref="InvalidOperationException">This message has no meeting, or it is the answer of an attendee.</exception>
    public EmailCompositionResult CreateMeetingUpdate(string? text = null, EmailCompositionOptions? options = null) =>
        EmailComposer.MeetingUpdate(this, text, options);

    /// <summary>
    /// Cancels this meeting for all its attendees. Call it on the latest request or update that was sent, or on the organizer's
    /// own calendar item.
    /// </summary>
    /// <param name="text">What to tell the attendees. The description of the meeting stays when omitted.</param>
    /// <param name="options">Only the date and the limit for references apply.</param>
    /// <exception cref="InvalidOperationException">This message has no meeting, or it is the answer of an attendee.</exception>
    public EmailCompositionResult CreateMeetingCancellation(string? text = null, EmailCompositionOptions? options = null) =>
        EmailComposer.MeetingCancellation(this, text, options);

    /// <summary>Answers this request or update. The answer goes to the organizer.</summary>
    /// <param name="attendee">Who answers. Use the address that was invited, because the organizer finds the attendee by it.</param>
    /// <param name="response">Whether the attendee accepts, tentatively accepts or declines.</param>
    /// <param name="text">A comment for the organizer.</param>
    /// <param name="options">Only the date and the limit for references apply.</param>
    /// <exception cref="InvalidOperationException">This message has no meeting, cancels it, or is the answer of an attendee.</exception>
    public EmailCompositionResult CreateMeetingResponse(EmailAddress attendee, OutlookMeetingCommunicationKind response,
        string? text = null, EmailCompositionOptions? options = null) =>
        EmailComposer.MeetingResponse(this, attendee, response, text, options);
}
