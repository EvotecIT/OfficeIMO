namespace OfficeIMO.Email;

/// <summary>Kind of machine-readable report carried by a message.</summary>
public enum EmailReportKind {
    /// <summary>Delivery status notification (RFC 3464), such as a bounce or a delay warning.</summary>
    DeliveryStatus = 0,
    /// <summary>Message disposition notification (RFC 8098), such as a read receipt.</summary>
    Disposition = 1,
    /// <summary>Abuse report in the Abuse Reporting Format (RFC 5965).</summary>
    Feedback = 2
}

/// <summary>Where a report was read from.</summary>
public enum EmailReportSource {
    /// <summary>A machine-readable report part, as the report standards define it.</summary>
    ReportPart = 0,
    /// <summary>
    /// The <c>X-Failed-Recipients</c> header field of a bounce without a report part, as Exim writes it. It names the
    /// recipients only: there is no status, diagnostic code or reporting server.
    /// </summary>
    Header = 1
}

/// <summary>A report field of the form <c>type; value</c>, such as <c>rfc822; user@example.com</c>.</summary>
public sealed class EmailReportTypedValue {
    internal EmailReportTypedValue(string? type, string value) {
        Type = type;
        Value = value;
    }

    /// <summary>Type in lowercase, such as <c>rfc822</c>, <c>dns</c> or <c>smtp</c>; null when the field names none.</summary>
    public string? Type { get; }

    /// <summary>Value after the type, as written.</summary>
    public string Value { get; }

    /// <inheritdoc />
    public override string ToString() => Type == null ? Value : Type + "; " + Value;
}

/// <summary>One report field in source order.</summary>
public sealed class EmailReportField {
    internal EmailReportField(string name, string value) {
        Name = name;
        Value = value;
    }

    /// <summary>Field name as written.</summary>
    public string Name { get; }

    /// <summary>Unfolded field value.</summary>
    public string Value { get; }
}

/// <summary>
/// Typed delivery status notification, read receipt or abuse report read from a <c>multipart/report</c> message, or the
/// failed recipients a bounce names in its header. <see cref="Source"/> says which.
/// Everything here is what the reporting system wrote; a report can be forged like any other message.
/// </summary>
public sealed class EmailReport {
    internal EmailReport(EmailReportKind kind, IReadOnlyList<EmailDiagnostic> diagnostics) {
        Kind = kind;
        Diagnostics = diagnostics;
    }

    /// <summary>Report kind. It selects which of the typed properties is set.</summary>
    public EmailReportKind Kind { get; }

    /// <summary>Whether the report was read from a report part or only from a header field.</summary>
    public EmailReportSource Source { get; internal set; }

    /// <summary>
    /// True when the message header declares <c>multipart/report</c>. Some systems send the machine-readable part in another
    /// container, which is still read.
    /// </summary>
    public bool IsReportContainer { get; internal set; }

    /// <summary>Human-readable explanation from the message's plain-text body.</summary>
    public string? Explanation { get; internal set; }

    /// <summary>Delivery status fields when <see cref="Kind"/> is <see cref="EmailReportKind.DeliveryStatus"/>.</summary>
    public EmailDeliveryStatusReport? DeliveryStatus { get; internal set; }

    /// <summary>Read receipt fields when <see cref="Kind"/> is <see cref="EmailReportKind.Disposition"/>.</summary>
    public EmailDispositionReport? Disposition { get; internal set; }

    /// <summary>Abuse report fields when <see cref="Kind"/> is <see cref="EmailReportKind.Feedback"/>.</summary>
    public EmailFeedbackReport? Feedback { get; internal set; }

    /// <summary>Header fields of the message the report is about, when the report returns the message or its headers.</summary>
    public IReadOnlyList<EmailReportField> OriginalHeaders { get; internal set; } = Array.Empty<EmailReportField>();

    /// <summary>
    /// Index in <see cref="EmailDocument.Attachments"/> of the returned message or its headers; null when there is none.
    /// A complete returned message is the <see cref="EmailAttachment.EmbeddedDocument"/> of that attachment.
    /// </summary>
    public int? OriginalMessageAttachmentIndex { get; internal set; }

    /// <summary>Missing, malformed or omitted report content.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }

    /// <summary>
    /// Reads the report a message carries. Returns false when the message has no delivery status, disposition notification
    /// or feedback part of its own and is not an automatic bounce with an <c>X-Failed-Recipients</c> field; reports inside
    /// attached messages are not considered.
    /// </summary>
    /// <param name="document">Loaded message. Its attachment content is needed for the report fields.</param>
    /// <param name="report">The report, or null when the message carries none.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    public static bool TryRead(EmailDocument document, out EmailReport? report, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(document);
        report = EmailReportReader.Read(document, cancellationToken);
        return report != null;
    }
}

/// <summary>What happened to delivery for one recipient (RFC 3464 section 2.3.3).</summary>
public enum EmailDeliveryAction {
    /// <summary>The field is missing or holds a value the standard does not define.</summary>
    Unknown = 0,
    /// <summary>Delivery failed and is no longer attempted.</summary>
    Failed = 1,
    /// <summary>Delivery has not succeeded yet and is still attempted.</summary>
    Delayed = 2,
    /// <summary>The message was delivered.</summary>
    Delivered = 3,
    /// <summary>The message was passed to a system that sends no delivery reports.</summary>
    Relayed = 4,
    /// <summary>The message was delivered and forwarded to several more addresses.</summary>
    Expanded = 5
}

/// <summary>Class of an enhanced status code (RFC 3463), its first number.</summary>
public enum EmailDeliveryStatusClass {
    /// <summary>The status is missing or malformed.</summary>
    Unknown = 0,
    /// <summary>2.x.x, success.</summary>
    Success = 2,
    /// <summary>4.x.x, a temporary failure that may succeed later.</summary>
    TemporaryFailure = 4,
    /// <summary>5.x.x, a permanent failure.</summary>
    PermanentFailure = 5
}

/// <summary>Per-message fields of a delivery status notification (RFC 3464).</summary>
public sealed class EmailDeliveryStatusReport {
    internal EmailDeliveryStatusReport() { }

    /// <summary>Server that made the report.</summary>
    public EmailReportTypedValue? ReportingMta { get; internal set; }

    /// <summary>Gateway that translated a foreign report.</summary>
    public EmailReportTypedValue? DsnGateway { get; internal set; }

    /// <summary>Server the reporting server received the message from.</summary>
    public EmailReportTypedValue? ReceivedFromMta { get; internal set; }

    /// <summary>When the message arrived at the reporting server.</summary>
    public DateTimeOffset? ArrivalDate { get; internal set; }

    /// <summary>Envelope identifier the sender supplied.</summary>
    public string? OriginalEnvelopeId { get; internal set; }

    /// <summary>One entry per reported recipient, in source order.</summary>
    public IReadOnlyList<EmailDeliveryStatusRecipient> Recipients { get; internal set; } = Array.Empty<EmailDeliveryStatusRecipient>();

    /// <summary>All per-message fields in source order, including extensions.</summary>
    public IReadOnlyList<EmailReportField> Fields { get; internal set; } = Array.Empty<EmailReportField>();
}

/// <summary>Delivery status of one recipient.</summary>
public sealed class EmailDeliveryStatusRecipient {
    internal EmailDeliveryStatusRecipient() { }

    /// <summary>Recipient address the sender used.</summary>
    public EmailReportTypedValue? OriginalRecipient { get; internal set; }

    /// <summary>Recipient address the report is about, after any forwarding.</summary>
    public EmailReportTypedValue? FinalRecipient { get; internal set; }

    /// <summary>Delivery action.</summary>
    public EmailDeliveryAction Action { get; internal set; }

    /// <summary>Enhanced status code such as <c>5.1.1</c>, without comments.</summary>
    public string? Status { get; internal set; }

    /// <summary>Class of <see cref="Status"/>.</summary>
    public EmailDeliveryStatusClass StatusClass { get; internal set; }

    /// <summary>Server that gave the reported answer.</summary>
    public EmailReportTypedValue? RemoteMta { get; internal set; }

    /// <summary>Answer of that server, such as <c>smtp; 550 5.1.1 User unknown</c>.</summary>
    public EmailReportTypedValue? DiagnosticCode { get; internal set; }

    /// <summary>Last delivery attempt.</summary>
    public DateTimeOffset? LastAttemptDate { get; internal set; }

    /// <summary>When a delayed delivery will be given up.</summary>
    public DateTimeOffset? WillRetryUntil { get; internal set; }

    /// <summary>All fields of this recipient in source order, including extensions.</summary>
    public IReadOnlyList<EmailReportField> Fields { get; internal set; } = Array.Empty<EmailReportField>();
}

/// <summary>What happened to a message at its recipient (RFC 8098 section 3.2.6.2).</summary>
public enum EmailDispositionType {
    /// <summary>The field is missing or holds a value the standard does not define.</summary>
    Unknown = 0,
    /// <summary>The message was displayed. This does not show that anyone read or understood it.</summary>
    Displayed = 1,
    /// <summary>The message was deleted; the recipient may or may not have seen it.</summary>
    Deleted = 2,
    /// <summary>The message was sent on, for example forwarded or printed, without being displayed.</summary>
    Dispatched = 3,
    /// <summary>The message was processed by rules without being displayed.</summary>
    Processed = 4
}

/// <summary>Whether a person or a program caused an action.</summary>
public enum EmailDispositionMode {
    /// <summary>The field is missing or holds a value the standard does not define.</summary>
    Unknown = 0,
    /// <summary>A person did it.</summary>
    Manual = 1,
    /// <summary>A program did it.</summary>
    Automatic = 2
}

/// <summary>Fields of a message disposition notification (RFC 8098).</summary>
public sealed class EmailDispositionReport {
    internal EmailDispositionReport() { }

    /// <summary>Mail program that made the report.</summary>
    public string? ReportingUserAgent { get; internal set; }

    /// <summary>Gateway that translated a foreign report.</summary>
    public EmailReportTypedValue? MdnGateway { get; internal set; }

    /// <summary>Recipient address the sender used.</summary>
    public EmailReportTypedValue? OriginalRecipient { get; internal set; }

    /// <summary>Recipient the report is about.</summary>
    public EmailReportTypedValue? FinalRecipient { get; internal set; }

    /// <summary>Message-ID of the message the report is about, without angle brackets.</summary>
    public string? OriginalMessageId { get; internal set; }

    /// <summary>What happened to the message.</summary>
    public EmailDispositionType Disposition { get; internal set; }

    /// <summary>Whether a person or a program caused the disposition.</summary>
    public EmailDispositionMode ActionMode { get; internal set; }

    /// <summary>Whether a person or a program sent the report.</summary>
    public EmailDispositionMode SendingMode { get; internal set; }

    /// <summary>Disposition modifiers in lowercase, such as <c>error</c>.</summary>
    public IReadOnlyList<string> Modifiers { get; internal set; } = Array.Empty<string>();

    /// <summary>Texts of the Error fields.</summary>
    public IReadOnlyList<string> Errors { get; internal set; } = Array.Empty<string>();

    /// <summary>All fields in source order, including extensions.</summary>
    public IReadOnlyList<EmailReportField> Fields { get; internal set; } = Array.Empty<EmailReportField>();
}

/// <summary>Registered feedback type of an abuse report.</summary>
public enum EmailFeedbackType {
    /// <summary>The field is missing or holds an unregistered value; see <see cref="EmailFeedbackReport.FeedbackTypeText"/>.</summary>
    Unknown = 0,
    /// <summary>Unsolicited mail or other abuse (RFC 5965).</summary>
    Abuse = 1,
    /// <summary>Fraud or phishing (RFC 5965).</summary>
    Fraud = 2,
    /// <summary>A virus (RFC 5965).</summary>
    Virus = 3,
    /// <summary>Another kind of feedback (RFC 5965).</summary>
    Other = 4,
    /// <summary>The message was wrongly treated as spam (RFC 6430).</summary>
    NotSpam = 5,
    /// <summary>An authentication failure (RFC 6591).</summary>
    AuthenticationFailure = 6
}

/// <summary>Fields of an abuse report (RFC 5965).</summary>
public sealed class EmailFeedbackReport {
    internal EmailFeedbackReport() { }

    /// <summary>Feedback type.</summary>
    public EmailFeedbackType FeedbackType { get; internal set; }

    /// <summary>Feedback type as written.</summary>
    public string? FeedbackTypeText { get; internal set; }

    /// <summary>Program that made the report.</summary>
    public string? UserAgent { get; internal set; }

    /// <summary>Report format version.</summary>
    public string? Version { get; internal set; }

    /// <summary>Envelope identifier of the reported message.</summary>
    public string? OriginalEnvelopeId { get; internal set; }

    /// <summary>Envelope sender of the reported message, without angle brackets. Empty for a null sender.</summary>
    public string? OriginalMailFrom { get; internal set; }

    /// <summary>Envelope recipients of the reported message, without angle brackets.</summary>
    public IReadOnlyList<string> OriginalRecipients { get; internal set; } = Array.Empty<string>();

    /// <summary>When the reported message arrived.</summary>
    public DateTimeOffset? ArrivalDate { get; internal set; }

    /// <summary>Server that made the report.</summary>
    public EmailReportTypedValue? ReportingMta { get; internal set; }

    /// <summary>IP address the reported message came from, as written.</summary>
    public string? SourceIp { get; internal set; }

    /// <summary>Number of incidents the report stands for, when stated.</summary>
    public long? Incidents { get; internal set; }

    /// <summary>Domains the reporter considers relevant.</summary>
    public IReadOnlyList<string> ReportedDomains { get; internal set; } = Array.Empty<string>();

    /// <summary>Links the reporter considers relevant.</summary>
    public IReadOnlyList<string> ReportedUris { get; internal set; } = Array.Empty<string>();

    /// <summary>Authentication results the reporter states for the reported message.</summary>
    public IReadOnlyList<EmailAuthenticationClaim> AuthenticationResults { get; internal set; } = Array.Empty<EmailAuthenticationClaim>();

    /// <summary>All fields in source order, including extensions.</summary>
    public IReadOnlyList<EmailReportField> Fields { get; internal set; } = Array.Empty<EmailReportField>();
}
