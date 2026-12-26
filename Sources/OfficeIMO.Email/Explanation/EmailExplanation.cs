namespace OfficeIMO.Email;

/// <summary>Area of a message an explanation covers.</summary>
public enum EmailExplanationArea {
    /// <summary>Delivery path from Received header fields.</summary>
    Delivery = 0,
    /// <summary>Signatures verified here and results stated by header fields.</summary>
    Authentication = 1,
    /// <summary>Sender addresses and display names.</summary>
    Sender = 2,
    /// <summary>Links in the message body.</summary>
    Links = 3,
    /// <summary>Text in the HTML body that a reader does not see.</summary>
    HiddenText = 4,
    /// <summary>Attachment names, declared types and content.</summary>
    Attachments = 5,
    /// <summary>Delivery status, read receipt or abuse report carried by the message.</summary>
    Report = 6
}

/// <summary>Where the evidence of a finding comes from.</summary>
public enum EmailFindingBasis {
    /// <summary>Read from the message itself. Whoever sent or relayed the message wrote it.</summary>
    MessageContent = 0,
    /// <summary>A header field states a result of a check made elsewhere. It was not checked here and can be forged.</summary>
    HeaderClaim = 1,
    /// <summary>Computed here by verifying a signature with a public key from the caller's resolver.</summary>
    VerifiedHere = 2
}

/// <summary>
/// One observation about a message. It says what was seen, not whether the message is safe or malicious.
/// </summary>
public sealed class EmailFinding : IOfficeDiagnostic {
    internal EmailFinding(string code, EmailExplanationArea area, OfficeDiagnosticSeverity severity, EmailFindingBasis basis,
        string message, string? location, IReadOnlyDictionary<string, string> evidence) {
        Code = code;
        Area = area;
        Severity = severity;
        Basis = basis;
        Message = message;
        Location = location;
        Evidence = evidence;
    }

    /// <summary>Stable machine-readable code.</summary>
    public string Code { get; }

    /// <summary>Area the finding belongs to.</summary>
    public EmailExplanationArea Area { get; }

    /// <summary>
    /// <see cref="OfficeDiagnosticSeverity.Warning"/> for an observation worth a closer look, and
    /// <see cref="OfficeDiagnosticSeverity.Information"/> for one that is common in ordinary mail.
    /// </summary>
    public OfficeDiagnosticSeverity Severity { get; }

    /// <summary>Whether this was read from the message, stated by a header field or verified here.</summary>
    public EmailFindingBasis Basis { get; }

    /// <summary>Plain-language description.</summary>
    public string Message { get; }

    /// <summary>Logical source location.</summary>
    public string? Location { get; }

    /// <summary>
    /// Observed values by name. Values are shortened, control and direction-changing characters are written as
    /// <c>\uXXXX</c>, and links leave out passwords and query strings.
    /// </summary>
    public IReadOnlyDictionary<string, string> Evidence { get; }
}

/// <summary>How far the checks of one area got.</summary>
public enum EmailExplanationStatus {
    /// <summary>All checks of the area ran.</summary>
    Completed = 0,
    /// <summary>Some content was not checked; the message says what and why.</summary>
    Partial = 1,
    /// <summary>The area was not checked; the message says why.</summary>
    NotChecked = 2
}

/// <summary>Coverage of one area. An area without findings is only informative together with its status.</summary>
public sealed class EmailExplanationCoverage {
    internal EmailExplanationCoverage(EmailExplanationArea area, EmailExplanationStatus status, string? message) {
        Area = area;
        Status = status;
        Message = message;
    }

    /// <summary>Area.</summary>
    public EmailExplanationArea Area { get; }

    /// <summary>How far the checks got.</summary>
    public EmailExplanationStatus Status { get; }

    /// <summary>What was not checked and why; null when the checks completed.</summary>
    public string? Message { get; }
}

/// <summary>Sender addresses of a message.</summary>
public sealed class EmailSenderSummary {
    internal EmailSenderSummary() { }

    /// <summary>Author address from the From field.</summary>
    public string? From { get; internal set; }

    /// <summary>Author display name from the From field.</summary>
    public string? FromDisplayName { get; internal set; }

    /// <summary>Address from the Sender field.</summary>
    public string? Sender { get; internal set; }

    /// <summary>Addresses that replies go to.</summary>
    public IReadOnlyList<string> ReplyTo { get; internal set; } = Array.Empty<string>();

    /// <summary>Envelope sender from the Return-Path field; empty for a null sender, which reports use.</summary>
    public string? ReturnPath { get; internal set; }
}

/// <summary>What the attachment checks saw for one attachment.</summary>
public sealed class EmailAttachmentSummary {
    internal EmailAttachmentSummary(int index) => Index = index;

    /// <summary>Index in <see cref="EmailDocument.Attachments"/>.</summary>
    public int Index { get; }

    /// <summary>File name as written.</summary>
    public string? FileName { get; internal set; }

    /// <summary>Declared content type.</summary>
    public string? DeclaredContentType { get; internal set; }

    /// <summary>Content type recognized from the first bytes; null when the content is not recognized or was not read.</summary>
    public string? DetectedContentType { get; internal set; }

    /// <summary>Decoded length in bytes; null when the source of the content does not state it.</summary>
    public long? Length { get; internal set; }

    /// <summary>True when the content was read. False for embedded messages, linked files and content that was not loaded.</summary>
    public bool ContentInspected { get; internal set; }
}

/// <summary>
/// Explanation of one message: how it travelled, what authenticates it, and observations about its sender, links, hidden
/// text and attachments. It is evidence for a person or a policy, never a verdict that a message is safe or malicious.
/// </summary>
public sealed class EmailExplanation {
    internal EmailExplanation(EmailDeliveryPath delivery, EmailAuthenticationSummary authentication, EmailSenderSummary sender,
        IReadOnlyList<EmailAttachmentSummary> attachments, EmailReport? report, int linkCount,
        IReadOnlyList<EmailFinding> findings, IReadOnlyList<EmailExplanationCoverage> coverage) {
        Delivery = delivery;
        Authentication = authentication;
        Sender = sender;
        Attachments = attachments;
        Report = report;
        LinkCount = linkCount;
        Findings = findings;
        Coverage = coverage;
    }

    /// <summary>Delivery path stated by the Received header fields.</summary>
    public EmailDeliveryPath Delivery { get; }

    /// <summary>Signatures verified here and, separately, results that header fields state.</summary>
    public EmailAuthenticationSummary Authentication { get; }

    /// <summary>Sender addresses.</summary>
    public EmailSenderSummary Sender { get; }

    /// <summary>Attachments in document order, up to the configured limit.</summary>
    public IReadOnlyList<EmailAttachmentSummary> Attachments { get; }

    /// <summary>Delivery status, read receipt or abuse report carried by the message; null when it carries none.</summary>
    public EmailReport? Report { get; }

    /// <summary>Number of links checked, repeated links included.</summary>
    public int LinkCount { get; }

    /// <summary>Observations grouped by area. No findings does not mean that a message is safe.</summary>
    public IReadOnlyList<EmailFinding> Findings { get; }

    /// <summary>How far the checks of each area got.</summary>
    public IReadOnlyList<EmailExplanationCoverage> Coverage { get; }
}
