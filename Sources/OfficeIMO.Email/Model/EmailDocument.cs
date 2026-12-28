namespace OfficeIMO.Email;

/// <summary>Format-neutral representation of an email or Outlook item.</summary>
[PowerForge.Fluent.Fluent]
public sealed partial class EmailDocument {
    private readonly List<EmailHeader> _headers = new List<EmailHeader>();
    private readonly List<EmailRecipient> _recipients = new List<EmailRecipient>();
    private readonly List<EmailAttachment> _attachments = new List<EmailAttachment>();
    private readonly List<MapiProperty> _mapiProperties = new List<MapiProperty>();
    private readonly List<TnefAttribute> _tnefAttributes = new List<TnefAttribute>();
    private readonly Dictionary<string, object?> _properties = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
    private MapiPropertyBag? _mapi;
    private OutlookUserPropertyCollection? _userProperties;
    private MapiPropertyPatch? _mapiWritePatch;

    /// <summary>Source format used to create the document.</summary>
    public EmailFileFormat Format { get; set; }

    /// <summary>Typed Outlook item classification.</summary>
    public OutlookItemKind OutlookItemKind { get; set; } = OutlookItemKind.Message;

    /// <summary>Outlook message class, such as IPM.Note.</summary>
    public string? MessageClass { get; set; }

    /// <summary>Primary MAPI code page used for legacy PT_STRING8 properties.</summary>
    public int? OutlookCodePage { get; set; }

    /// <summary>Message subject.</summary>
    public string? Subject { get; set; }

    /// <summary>Represented author/from address.</summary>
    public EmailAddress? From { get; set; }

    /// <summary>Actual sender address when different from From.</summary>
    public EmailAddress? Sender { get; set; }

    /// <summary>Recipient stamped by the message store as having received the message.</summary>
    public EmailAddress? ReceivedBy { get; set; }

    /// <summary>Represented recipient stamped by the message store.</summary>
    public EmailAddress? ReceivedRepresenting { get; set; }

    /// <summary>Message-ID value.</summary>
    public string? MessageId { get; set; }

    /// <summary>Date declared by the message.</summary>
    public DateTimeOffset? Date { get; set; }

    /// <summary>Delivery/received timestamp when available.</summary>
    public DateTimeOffset? ReceivedDate { get; set; }

    /// <summary>Body alternatives.</summary>
    public EmailBody Body { get; } = new EmailBody();

    /// <summary>Common Outlook/MAPI message metadata.</summary>
    public EmailMessageMetadata MessageMetadata { get; } = new EmailMessageMetadata();

    /// <summary>Protected-message classification and cryptographic payload handoff.</summary>
    public EmailProtectionInfo Protection { get; } = new EmailProtectionInfo();

    /// <summary>Ordered, duplicate-preserving headers. Use <see cref="AddHeader(EmailHeader)"/> and <see cref="RemoveHeader"/> to change them.</summary>
    public IReadOnlyList<EmailHeader> Headers => _headers;

    /// <summary>Typed recipients. Use <see cref="AddRecipient(EmailRecipient)"/> and <see cref="RemoveRecipient"/> to change them.</summary>
    public IReadOnlyList<EmailRecipient> Recipients => _recipients;

    /// <summary>Attachments and embedded items. Use <c>AddAttachment</c> and <see cref="RemoveAttachment"/> to change them.</summary>
    public IReadOnlyList<EmailAttachment> Attachments => _attachments;

    /// <summary>
    /// Root MAPI properties, including properties not projected onto common fields. Use <see cref="Mapi"/>,
    /// <see cref="AddMapiProperty"/> or <see cref="RemoveMapiProperty"/> to change them.
    /// </summary>
    public IReadOnlyList<MapiProperty> MapiProperties => _mapiProperties;

    /// <summary>Typed MAPI access backed by the exact <see cref="MapiProperties"/> collection.</summary>
    public MapiPropertyBag Mapi => _mapi ?? (_mapi = new MapiPropertyBag(_mapiProperties));

    /// <summary>
    /// Exact property overrides applied after normal typed projection by MSG, TNEF, PST, and semantic writers.
    /// Empty by default; use this only when an advanced property-level patch must win over a typed projection.
    /// </summary>
    public MapiPropertyPatch MapiWritePatch => _mapiWritePatch ?? (_mapiWritePatch = new MapiPropertyPatch());

    /// <summary>Outlook-compatible item user fields backed by the root MAPI property bag.</summary>
    public OutlookUserPropertyCollection UserProperties =>
        _userProperties ?? (_userProperties = new OutlookUserPropertyCollection(this));

    /// <summary>Ordered raw TNEF attributes when the source format is TNEF.</summary>
    public IReadOnlyList<TnefAttribute> TnefAttributes => _tnefAttributes;

    internal List<EmailHeader> HeaderList => _headers;
    internal List<EmailRecipient> RecipientList => _recipients;
    internal List<EmailAttachment> AttachmentList => _attachments;
    internal List<MapiProperty> MapiPropertyList => _mapiProperties;
    internal List<TnefAttribute> TnefAttributeList => _tnefAttributes;

    /// <summary>Typed appointment projection when <see cref="OutlookItemKind"/> is Appointment.</summary>
    public OutlookAppointment? Appointment { get; set; }

    /// <summary>Typed meeting request, update, cancellation, response, or forward-notification envelope.</summary>
    public OutlookMeetingCommunication? MeetingCommunication { get; set; }

    /// <summary>Typed contact projection when <see cref="OutlookItemKind"/> is Contact.</summary>
    public OutlookContact? Contact { get; set; }

    /// <summary>Typed personal distribution-list projection.</summary>
    public OutlookDistributionList? DistributionList { get; set; }

    /// <summary>Typed task projection when <see cref="OutlookItemKind"/> is Task.</summary>
    public OutlookTask? Task { get; set; }

    /// <summary>Typed task request, acceptance, rejection, or update envelope.</summary>
    public OutlookTaskCommunication? TaskCommunication { get; set; }

    /// <summary>Typed journal projection when <see cref="OutlookItemKind"/> is Journal.</summary>
    public OutlookJournal? Journal { get; set; }

    /// <summary>Typed note projection when <see cref="OutlookItemKind"/> is Note.</summary>
    public OutlookNote? Note { get; set; }

    /// <summary>Extensible source property bag for MAPI and format-specific metadata.</summary>
    public IDictionary<string, object?> Properties => _properties;

#if NET8_0_OR_GREATER
    internal void EnsurePropertyCapacity(int count) => _properties.EnsureCapacity(count);
#endif

    /// <summary>Original artifact bytes when raw preservation was requested.</summary>
    public byte[]? RawSource { get; internal set; }

    /// <summary>
    /// Bytes a store export writes instead of a rebuilt message. Set only on a document that the export read itself and
    /// writes next, so unlike <see cref="RawSource"/> they need no check for changes.
    /// </summary>
    internal byte[]? StoredSource { get; set; }

    /// <summary>
    /// The mailbox state, such as "Flagged" or "Forwarded", that the target of a store export keeps for this message. It is null
    /// outside an export. The export reports the flags its target cannot hold, so the conversion analysis leaves them out.
    /// </summary>
    internal IReadOnlyCollection<string>? MailboxStateHeldByTarget { get; set; }

    /// <summary>Whether the mailbox flags were read from an <c>X-Status</c> header, so that a missing flag property means no flag.</summary>
    internal bool HasFlagsFromHeader { get; set; }

    /// <summary>Whether the header of <see cref="StoredSource"/> differs from the original in a field that a DKIM or ARC signature covers.</summary>
    internal bool StoredSourceBreaksTransportSignatures { get; set; }

    internal byte[]? RawSourceModelFingerprint { get; set; }

    internal MimeSubjectEditSource? MimeSubjectEditSource { get; set; }

    internal List<MimeRegenerationLoss>? MimeRegenerationLosses { get; set; }

    internal string? MimeRelatedHtmlAlternativeLocation { get; set; }

    internal byte[]? MimeSemanticSourceModelFingerprint { get; set; }

    internal bool MimeSemanticProjectionIsIncomplete { get; set; }

    /// <summary>Names what the calendar holds and the Outlook model does not.</summary>
    internal List<string>? MimeSemanticProjectionLosses { get; set; }

    internal CalendarAdjustments CalendarAdjustments { get; set; }

    /// <summary>The link to join the online meeting, from a calendar or an earlier version of the meeting. Outlook's properties have their own.</summary>
    internal string? OnlineMeetingLink { get; set; }

    /// <summary>The text and place of a meeting as it was loaded or an update of it was made. Null when that does not matter.</summary>
    internal IcsCalendarCodec.ComposedMeeting? ComposedMeeting { get; set; }

    /// <summary>The calendar the item was read from, until it is known what the item keeps of it.</summary>
    internal IcsCalendarCodec.CalendarSource? CalendarSource { get; set; }

    private CalendarItemIdentity? _calendarIdentity;
    internal CalendarItemIdentity CalendarIdentity => LazyInitializer.EnsureInitialized(ref _calendarIdentity, static () => new CalendarItemIdentity())!;

    internal VCardProjectionDetails? VCardProjection { get; set; }

    internal bool MimeHasMessageBody { get; set; }

    internal bool MimeSemanticSourceHasTextBody { get; set; }
}
