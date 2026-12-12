using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Decides which mailbox state kept beside an mbox, EMLX or Maildir message a PST item can hold.</summary>
internal static class PstMailboxMetadata {
    private const string FlagPrefix = "Emlx:Flag:";
    private const long ReadFlag = 1L << 0;
    private const long DraftFlag = 1L << 6;
    private const int AttachmentCountShift = 10;
    private const int AttachmentCountMask = 0x3F;
    private const int PriorityShift = 16;
    private const int PriorityMask = 0x7F;
    // Font size, junk level and highlighting. Higher bits have no published meaning and appear on ordinary messages.
    private const long DisplayStateFlags = 0x1FL << 26;
    private const int RepliedIcon = 0x105;
    private const int ForwardedIcon = 0x106;

    /// <summary>Writes the flagged, answered and forwarded state of a mailbox message as Outlook properties.</summary>
    internal static void AddMessageState(MsgPropertyBuilder properties, EmailDocument document) {
        if (CreatesFollowUp(document)) {
            var followUp = new OutlookFollowUp();
            followUp.SetFlagged(icon: OutlookFollowUpIcon.Red);
            OutlookMessageSemanticsWriter.WriteFollowUp(properties, followUp);
        }
        if (document.Mapi.GetNullableValue(MboxStatusFlags.LastVerbExecuted).HasValue || GetVerb(document) is not int verb) return;
        properties.Set(MboxStatusFlags.LastVerbExecuted, verb);
        if (!document.MessageMetadata.IconIndex.HasValue && !document.MessageMetadata.IsDraft) {
            properties.Set(MapiKnownProperties.PidTag.IconIndex,
                verb == MboxStatusFlags.ForwardedVerb ? ForwardedIcon : RepliedIcon);
        }
    }

    /// <summary>
    /// True when every value of the Apple Mail trailer also reaches the PST item. Flags with a name of their own are
    /// left to <see cref="ReportLostFlags"/>.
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

    private static bool IsFlagRepresented(EmailDocument document, string flag) => flag switch {
        "Flagged" => CreatesFollowUp(document) ||
            document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged || HasStatusHeader(document, 'F'),
        "Answered" => GetVerb(document) is MboxStatusFlags.RepliedVerb or MboxStatusFlags.RepliedToAllVerb ||
            HasStatusHeader(document, 'A'),
        "Forwarded" => GetVerb(document) == MboxStatusFlags.ForwardedVerb,
        "Deleted" => HasStatusHeader(document, 'D'),
        "Signed" or "Encrypted" => document.Protection.IsProtected,
        _ => false
    };

    // An mbox X-Status header is stored with the message's other transport headers.
    private static bool HasStatusHeader(EmailDocument document, char flag) => document.Headers.Any(header =>
        string.Equals(header.Name, MboxStatusFlags.HeaderName, StringComparison.OrdinalIgnoreCase) &&
        header.Value?.IndexOf(flag) >= 0);

    private static bool CreatesFollowUp(EmailDocument document) =>
        MboxStatusFlags.IsSet(document, MboxStatusFlags.FlaggedProperty) &&
        !document.MessageMetadata.FollowUp.Status.HasValue && !document.MessageMetadata.FollowUp.RawStatus.HasValue &&
        OutlookMessageSemanticsWriter.SupportsFollowUp(document);

    // Outlook keeps only the last action, so a message both answered and forwarded keeps the answer.
    private static int? GetVerb(EmailDocument document) =>
        document.Mapi.GetNullableValue(MboxStatusFlags.LastVerbExecuted) ??
        (MboxStatusFlags.IsAnswered(document) ? MboxStatusFlags.RepliedVerb
            : MboxStatusFlags.IsForwarded(document) ? MboxStatusFlags.ForwardedVerb : null);

    private static bool AreFlagsRepresented(EmailDocument document, long flags) {
        int attachments = (int)(flags >> AttachmentCountShift) & AttachmentCountMask;
        EmailMessageImportance importance = document.MessageMetadata.Importance ?? EmailMessageImportance.Normal;
        return (flags & DisplayStateFlags) == 0 &&
            (flags & ReadFlag) != 0 == (document.MessageMetadata.IsRead == true) &&
            ((flags & DraftFlag) == 0 || document.MessageMetadata.IsDraft) &&
            // The largest count is also the value Apple Mail stores when it has not counted the attachments.
            (attachments == AttachmentCountMask || attachments <= document.Attachments.Count) &&
            ((int)(flags >> PriorityShift) & PriorityMask) switch {
                0 or 3 => true,
                1 or 2 => importance == EmailMessageImportance.High,
                4 or 5 => importance == EmailMessageImportance.Low,
                _ => false
            };
    }

    private static bool IsRepresented(EmailDocument document, string key, object? value) => key switch {
        "flags" => value is long flags && AreFlagsRepresented(document, flags),
        "date-received" => value is long received && document.ReceivedDate?.ToUnixTimeSeconds() == received,
        "date-sent" => value is long sent && document.Date?.ToUnixTimeSeconds() == sent,
        "subject" => value is string subject && subject == document.Subject,
        "message-id" => value is string identifier &&
            identifier.Trim().Trim('<', '>') == document.MessageId?.Trim().Trim('<', '>'),
        _ => false
    };
}
