using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Decides which mailbox state kept beside an mbox, EMLX or Maildir message a PST item can hold.</summary>
internal static class PstMailboxMetadata {
    private const string FlagPrefix = "Emlx:Flag:";
    private const long ReadFlag = 1L << 0;
    private const long DraftFlag = 1L << 6;
    private const int AttachmentCountShift = 10;
    private const long AttachmentCountMask = 0x3FL;

    /// <summary>
    /// True when every value of the Apple Mail trailer also reaches the PST item: the read and draft flags, the
    /// attachment count, and the dates, subject and message ID the message itself carries.
    /// </summary>
    internal static bool IsAppleMailTrailerRepresented(EmailDocument document) {
        if (document.Properties.TryGetValue("Emlx:Metadata", out object? catalog)) {
            return catalog is IReadOnlyDictionary<string, object?> values &&
                values.All(pair => IsRepresented(document, pair.Key, pair.Value));
        }
        // A trailer without a property list is represented only when it holds nothing but white space.
        return document.Properties.TryGetValue("Emlx:RawMetadata", out object? raw) && raw is byte[] bytes &&
            bytes.All(value => value is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n');
    }

    /// <summary>Reports mailbox flags, such as flagged or answered, that a PST item would lose.</summary>
    internal static void ReportLostFlags(EmailDocument document, ICollection<EmailDiagnostic> diagnostics) {
        string[] lost = document.Properties
            .Where(pair => pair.Value is true && pair.Key.StartsWith(FlagPrefix, StringComparison.OrdinalIgnoreCase))
            .Select(pair => pair.Key.Substring(FlagPrefix.Length))
            .Where(flag => !IsFlagRepresented(document, flag))
            .OrderBy(flag => flag, StringComparer.Ordinal).ToArray();
        if (lost.Length == 0) return;
        diagnostics.Add(EmailConversionAnalyzer.CreateLossDiagnostic(OfficeLossPolicy.Report,
            "EMAIL_STORE_PST_MAILBOX_FLAGS_NOT_REPRESENTED",
            "The PST item does not keep these mailbox flags: " + string.Join(", ", lost) + ".",
            "source-metadata/flags"));
    }

    private static bool IsFlagRepresented(EmailDocument document, string flag) {
        char? status = flag switch {
            "Answered" => 'A',
            "Flagged" => 'F',
            "Deleted" => 'D',
            _ => null
        };
        if (flag == "Flagged" && document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged) return true;
        // An mbox X-Status header is stored with the message's other transport headers.
        return status.HasValue && document.Headers.Any(header =>
            string.Equals(header.Name, MboxStatusFlags.HeaderName, StringComparison.OrdinalIgnoreCase) &&
            header.Value?.IndexOf(status.Value) >= 0);
    }

    private static bool IsRepresented(EmailDocument document, string key, object? value) => key switch {
        "flags" => value is long flags &&
            (flags & ~(ReadFlag | DraftFlag | (AttachmentCountMask << AttachmentCountShift))) == 0 &&
            (flags & ReadFlag) != 0 == (document.MessageMetadata.IsRead == true) &&
            ((flags & DraftFlag) == 0 || document.MessageMetadata.IsDraft) &&
            ((flags >> AttachmentCountShift) & AttachmentCountMask) ==
                Math.Min(document.Attachments.Count, AttachmentCountMask),
        "date-received" => value is long received && document.ReceivedDate?.ToUnixTimeSeconds() == received,
        "date-sent" => value is long sent && document.Date?.ToUnixTimeSeconds() == sent,
        "subject" => value is string subject && subject == document.Subject,
        "message-id" => value is string identifier &&
            identifier.Trim().Trim('<', '>') == document.MessageId?.Trim().Trim('<', '>'),
        _ => false
    };
}
