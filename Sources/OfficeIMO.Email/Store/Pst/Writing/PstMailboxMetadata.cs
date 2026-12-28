using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Decides which mailbox state kept beside an mbox, EMLX or Maildir message an Outlook item or another message file can hold.</summary>
internal static class PstMailboxMetadata {
    private const string FlagPrefix = "Emlx:Flag:";
    private const string NotJunkFlag = "IsNotJunk";
    private const long ReadFlag = 1L << 0;
    private const long DraftFlag = 1L << 6;
    private const int AttachmentCountShift = 10;
    private const int AttachmentCountMask = 0x3F;
    private const int PriorityShift = 16;
    private const int PriorityMask = 0x7F;
    // Font size, junk level and highlighting.
    private const long DisplayStateFlags = 0x1FL << 26;
    // Described publicly only as "additional internal state": https://kb-macfor-io.pages.dev/docs/communication/mail/emlx
    private const int InternalStateShift = 31;
    private const int MaxReportedValueLength = 256;

    // Apple Mail's own bookkeeping. These values describe its local copy of the mailbox, not the message.
    private static readonly HashSet<string> BookkeepingKeys = new HashSet<string>(StringComparer.Ordinal) {
        "conversation-id", "date-last-viewed", "original-mailbox", "remote-id"
    };
    private const int RepliedIcon = 0x105;
    private const int ForwardedIcon = 0x106;

    /// <summary>Writes the flagged, answered and forwarded state of a mailbox message as Outlook properties.</summary>
    internal static void AddMessageState(MsgPropertyBuilder properties, EmailDocument document) {
        if (CreatesFollowUp(document)) {
            var followUp = new OutlookFollowUp();
            followUp.SetFlagged(icon: OutlookFollowUpIcon.Red);
            OutlookMessageSemanticsWriter.WriteFollowUp(properties, followUp);
        }
        AddLastVerb(properties, document);
        // A property the caller set or removed goes last.
        document.MapiWritePatch.Apply(properties);
    }

    private static void AddLastVerb(MsgPropertyBuilder properties, EmailDocument document) {
        if (document.Mapi.GetNullableValue(MboxStatusFlags.LastVerbExecuted).HasValue || GetVerb(document) is not int verb) return;
        properties.Set(MboxStatusFlags.LastVerbExecuted, verb);
        if (!document.MessageMetadata.IconIndex.HasValue && !document.MessageMetadata.IsDraft) {
            properties.Set(MapiKnownProperties.PidTag.IconIndex,
                verb == MboxStatusFlags.ForwardedVerb ? ForwardedIcon : RepliedIcon);
        }
    }

    /// <summary>
    /// True when every value of the Apple Mail trailer that belongs to the message also reaches the PST item. Flags with
    /// a name of their own are left to <see cref="ReportLostFlags"/>, Apple Mail's own values to <see cref="ReportBookkeeping"/>.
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

    /// <summary>Lists the values Apple Mail keeps for itself. They are not part of the message, so leaving them out is no loss.</summary>
    internal static void ReportBookkeeping(EmailDocument document, ICollection<EmailDiagnostic> diagnostics) {
        var kept = new List<string>();
        if (MboxStatusFlags.IsSet(document, FlagPrefix + NotJunkFlag)) kept.Add("flags not junk=true");
        IReadOnlyDictionary<string, object?>? values =
            document.Properties.TryGetValue("Emlx:Metadata", out object? catalog)
                ? catalog as IReadOnlyDictionary<string, object?>
                : null;
        foreach (KeyValuePair<string, object?> pair in (values ?? new Dictionary<string, object?>()).OrderBy(pair => pair.Key, StringComparer.Ordinal)) {
            if (IsBookkeeping(pair.Key, pair.Value)) kept.Add(pair.Key + "=" + FormatValue(pair.Value));
            if (pair.Key != "flags" || pair.Value is not long flags) continue;
            if (flags >> InternalStateShift != 0) {
                kept.Add("flags bits " + InternalStateShift.ToString(CultureInfo.InvariantCulture) + " and up=0x" +
                    (flags >> InternalStateShift).ToString("X", CultureInfo.InvariantCulture));
            }
            if (GetAttachmentCount(flags) == AttachmentCountMask && document.Attachments.Count != AttachmentCountMask) {
                kept.Add("flags attachment count=" + AttachmentCountMask.ToString(CultureInfo.InvariantCulture));
            }
        }
        if (kept.Count == 0) return;
        diagnostics.Add(new EmailDiagnostic("EMAIL_STORE_PST_APPLE_MAIL_BOOKKEEPING",
            "Apple Mail kept these values for its own use, and the PST item does not have them: " +
            string.Join(", ", kept) + ".", OfficeDiagnosticSeverity.Information, "source-metadata/emlx"));
    }

    /// <summary>Reports mailbox flags, such as flagged or answered, that a PST item would lose.</summary>
    internal static void ReportLostFlags(EmailDocument document, ICollection<EmailDiagnostic> diagnostics) {
        // An mbox X-Status header is stored with the message's other transport headers.
        string[] lost = FindFlags(document, flag => IsFlagRepresented(document, flag) ||
            flag is "Flagged" or "Answered" or "Deleted" && HasStatusHeader(document, flag[0]));
        if (lost.Length == 0) return;
        diagnostics.Add(EmailConversionAnalyzer.CreateLossDiagnostic(OfficeLossPolicy.Report,
            "EMAIL_STORE_PST_MAILBOX_FLAGS_NOT_REPRESENTED",
            "The PST item does not keep these mailbox flags: " + string.Join(", ", lost) + ".",
            "source-metadata/flags"));
    }

    /// <summary>Reports mailbox flags that a message file does not restore when it is opened again.</summary>
    internal static void ReportLostExportFlags(EmailDocument document, EmailFileFormat format, string itemId,
        ICollection<EmailDiagnostic> diagnostics) {
        // An EML file has the X-Status header for these three, and an Outlook file has properties for all but the deleted mark.
        string[] lost = FindFlags(document, flag => format == EmailFileFormat.Eml
            ? flag is "Flagged" or "Answered" or "Deleted" || IsProtectionKept(document, flag)
            : IsFlagRepresented(document, flag));
        // Outlook items say it with their last action.
        if (format == EmailFileFormat.Eml && MboxStatusFlags.IsForwarded(document)) lost = lost.Union(new[] { "Forwarded" }).ToArray();
        if (lost.Length == 0) return;
        diagnostics.Add(EmailDiagnostic.ForStore("EMAIL_STORE_EXPORT_FLAGS_NOT_WRITTEN",
            "The message file does not keep these mailbox flags: " + string.Join(", ", lost) + ".",
            OfficeDiagnosticSeverity.Warning, string.Concat("item/", itemId), OfficeConversionLossKind.Omission,
            operation: "export-messages", suggestedAction: "Export to a Maildir or EMLX tree to keep these flags."));
    }

    private static string[] FindFlags(EmailDocument document, Func<string, bool> isKept) => document.Properties
        .Where(pair => pair.Value is true && pair.Key.StartsWith(FlagPrefix, StringComparison.OrdinalIgnoreCase))
        .Select(pair => pair.Key.Substring(FlagPrefix.Length))
        .Where(flag => flag != NotJunkFlag && !isKept(flag))
        .OrderBy(flag => flag, StringComparer.Ordinal).ToArray();

    private static bool IsFlagRepresented(EmailDocument document, string flag) => flag switch {
        "Flagged" => CreatesFollowUp(document) ||
            document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged,
        "Answered" => GetVerb(document) is MboxStatusFlags.RepliedVerb or MboxStatusFlags.RepliedToAllVerb,
        "Forwarded" => GetVerb(document) == MboxStatusFlags.ForwardedVerb,
        _ => IsProtectionKept(document, flag)
    };

    private static bool IsProtectionKept(EmailDocument document, string flag) =>
        flag is "Signed" or "Encrypted" && document.Protection.IsProtected;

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

    private static bool IsBookkeeping(string key, object? value) =>
        BookkeepingKeys.Contains(key) && value is (string or long or double or bool or DateTimeOffset);

    private static string FormatValue(object? value) {
        string text = value switch {
            DateTimeOffset date => date.ToString("O", CultureInfo.InvariantCulture),
            double real => OfficeIMO.Core.Internal.OfficeRoundTripText.Format(real, CultureInfo.InvariantCulture),
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty
        };
        return text.Length <= MaxReportedValueLength ? text : text.Substring(0, MaxReportedValueLength) + "...";
    }

    private static int GetAttachmentCount(long flags) => (int)(flags >> AttachmentCountShift) & AttachmentCountMask;

    private static bool AreFlagsRepresented(EmailDocument document, long flags) {
        int attachments = GetAttachmentCount(flags);
        EmailMessageImportance importance = document.MessageMetadata.Importance ?? EmailMessageImportance.Normal;
        return (flags & DisplayStateFlags) == 0 &&
            (flags & ReadFlag) != 0 == (document.MessageMetadata.IsRead == true) &&
            ((flags & DraftFlag) == 0 || document.MessageMetadata.IsDraft) &&
            // The largest count also appears on messages without attachments, so it is reported instead of compared.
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
        _ => IsBookkeeping(key, value)
    };
}
