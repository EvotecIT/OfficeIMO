namespace OfficeIMO.Email;

/// <summary>Source structure that the flat email projection cannot reliably regenerate.</summary>
internal sealed class MimeRegenerationLoss {
    internal MimeRegenerationLoss(string code, string message, string location, EmailRecipientKind? recipientKind = null,
        bool hadProjectedRecipients = false) {
        Code = code;
        Message = message;
        Location = location;
        RecipientKind = recipientKind;
        HadProjectedRecipients = hadProjectedRecipients;
    }

    internal string Code { get; }
    internal string Message { get; }
    internal string Location { get; }
    private EmailRecipientKind? RecipientKind { get; }
    private bool HadProjectedRecipients { get; }

    internal bool AppliesTo(EmailDocument document, EmailFileFormat targetFormat, EmailWriterOptions options) {
        if (RecipientKind == EmailRecipientKind.Bcc && targetFormat == EmailFileFormat.Eml && !options.IncludeBccHeader)
            return false;
        // An empty-only group remains in the raw header when there are no projected recipients for this field.
        return !RecipientKind.HasValue || HadProjectedRecipients ||
            document.Recipients.Any(recipient => recipient.Kind == RecipientKind.Value);
    }
}

internal static partial class MimeParser {
    private static void RecordAddressRegenerationLosses(EmailDocument document, IReadOnlyList<EmailHeader> headers) {
        foreach (EmailHeader header in headers) {
            string value = header.RawValue ?? header.Value;
            if (value.IndexOf(':') < 0 && value.IndexOf(',') < 0) continue;
            EmailRecipientKind? recipientKind = null;
            switch (header.Name.ToUpperInvariant()) {
                case "FROM":
                case "SENDER":
                    break;
                case "TO":
                    recipientKind = EmailRecipientKind.To;
                    break;
                case "CC":
                    recipientKind = EmailRecipientKind.Cc;
                    break;
                case "BCC":
                    recipientKind = EmailRecipientKind.Bcc;
                    break;
                case "REPLY-TO":
                    recipientKind = EmailRecipientKind.ReplyTo;
                    break;
                default:
                    continue;
            }

            if (!MimeAddressParser.HasStructuredList(value, multipleMailboxesAreStructured: !recipientKind.HasValue)) continue;
            (document.MimeRegenerationLosses ??= new List<MimeRegenerationLoss>()).Add(new MimeRegenerationLoss(
                EmailArtifactDiagnosticCodes.MimeAddressStructureNotPreserved,
                "Regenerating the message can flatten an address group or a multi-author originator field.",
                "headers/" + header.Name, recipientKind,
                recipientKind.HasValue && document.Recipients.Any(recipient => recipient.Kind == recipientKind.Value)));
        }
    }

    private static string GetAlternativeMediaType(IReadOnlyList<EmailHeader> headers) {
        string mediaType = MimeHeaderParser.GetValue(headers, "Content-Type") ?? "text/plain";
        int parameterStart = mediaType.IndexOf(';');
        if (parameterStart >= 0) mediaType = mediaType.Substring(0, parameterStart);
        return mediaType.Trim().ToLowerInvariant();
    }

    private static int RecordAlternativeRegenerationLoss(EmailDocument document, string mediaType,
        string location, int previousOrder) {
        int order = mediaType switch {
            "text/plain" => 1,
            "text/html" => 2,
            "text/rtf" => 3,
            "text/calendar" => 4,
            _ => 0
        };
        if (order <= previousOrder) {
            RecordStructureRegenerationLoss(document, location,
                "The alternative representation or its order cannot be regenerated from the message model.");
        }
        return Math.Max(previousOrder, order);
    }

    private static void RecordStructureRegenerationLoss(EmailDocument document, string location, string message) {
        (document.MimeRegenerationLosses ??= new List<MimeRegenerationLoss>()).Add(new MimeRegenerationLoss(
            EmailArtifactDiagnosticCodes.MimeStructureNotPreserved, message, GetRelativeMimeLocation(location)));
    }

    private static string GetRelativeMimeLocation(string location) {
        int nestedMessage = location.LastIndexOf("/message", StringComparison.Ordinal);
        return nestedMessage < 0 ? location : location.Substring(nestedMessage + 1);
    }
}
