using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Decides which mailbox state kept beside an mbox, EMLX or Maildir message an Outlook item or another message file can hold.</summary>
internal static class PstMailboxMetadata {
    private const string FlagPrefix = "Emlx:Flag:";
    internal const string FlagsNotWritten = "EMAIL_STORE_EXPORT_FLAGS_NOT_WRITTEN";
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
    /// <summary>The name of the received time among the state a target keeps beside the message.</summary>
    internal const string ReceivedDate = "date-received";
    private const int RepliedIcon = 0x105;
    private const int ForwardedIcon = 0x106;

    /// <summary>Writes the flagged, answered and forwarded state of a mailbox message as Outlook properties.</summary>
    internal static void AddMessageState(MsgPropertyBuilder properties, EmailDocument document) {
        if (CreatesFollowUp(document)) {
            // The mailbox knows no more than the flag. Texts, dates and a color the message already has stay.
            properties.Set(MapiKnownProperties.PidTag.FlagStatus, (int)OutlookFollowUpStatus.Flagged);
            properties.SetDefault(MapiKnownProperties.PidTag.FollowupIcon, (int)OutlookFollowUpIcon.Red);
            // Every open flag has these, and PST verification expects them.
            properties.SetDefault(MapiKnownProperties.PidLid.TaskComplete, false);
            properties.SetDefault(MapiKnownProperties.PidLid.TaskStatus, 0);
            properties.SetDefault(MapiKnownProperties.PidLid.PercentComplete, 0d);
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
    /// Names the values of the Apple Mail trailer that belong to the message and that the target does not keep, or returns null
    /// when the trailer could not be read. Apple Mail's own values are left to <see cref="ReportBookkeeping"/>, and with
    /// <paramref name="reportsFlags"/> false the flags with a name of their own are left to the caller. A message whose stored
    /// bytes are copied does not get a subject, date or identifier that only the trailer has.
    /// </summary>
    internal static IReadOnlyList<string>? FindTrailerLosses(EmailDocument document, EmailFileFormat target, bool reportsFlags,
        bool copiesSource) {
        if (!document.Properties.TryGetValue("Emlx:Metadata", out object? catalog)) {
            // A trailer without a property list loses nothing when it holds nothing but white space.
            return document.Properties.TryGetValue("Emlx:RawMetadata", out object? raw) && raw is byte[] bytes &&
                bytes.All(value => value is (byte)' ' or (byte)'\t' or (byte)'\r' or (byte)'\n') ? Array.Empty<string>() : null;
        }
        if (catalog is not IReadOnlyDictionary<string, object?> values) return null;
        var lost = new List<string>();
        foreach (KeyValuePair<string, object?> pair in values.OrderBy(pair => pair.Key, StringComparer.Ordinal)) {
            if (pair.Key == "flags" && pair.Value is long flags) lost.AddRange(FindLostFlagValues(document, flags));
            else if (!IsRepresented(document, pair.Key, pair.Value, target, copiesSource)) lost.Add(FormatValue(pair.Key));
        }
        if (reportsFlags) {
            lost.AddRange(FindFlagsLostInMessageFile(document, target).Select(flag => flag + " flag"));
        }
        return lost;
    }

    /// <summary>
    /// Names the mailbox flags that a single message file, written outside a store export, does not keep. A written EML file gets
    /// an <c>X-Status</c> header, as in an export. A copy of the original message has only the header it was read with.
    /// </summary>
    internal static string[] FindFlagsLostInMessageFile(EmailDocument document, EmailFileFormat target, bool writesStatusHeader = true) =>
        target != EmailFileFormat.Eml ? FindFlags(document, OutlookKeeps(document)) : FindFlags(document, flag =>
            MboxStatusFlags.HeaderState.Contains(flag) && (writesStatusHeader || MboxStatusFlags.IsInHeader(document, flag)) ||
            IsProtectionKept(document, flag));

    /// <summary>Names the mailbox flags that were removed from a message but are still in the header of its original.</summary>
    internal static string[] FindFlagsLeftInOriginal(EmailDocument document) => MboxStatusFlags.HeaderState.Where(flag =>
        document.Properties.TryGetValue(FlagPrefix + flag, out object? value) && value is false && MboxStatusFlags.IsInHeader(document, flag)).ToArray();

    internal static string DescribeLostFlags(string[] flags) =>
        "The target does not keep these mailbox flags: " + string.Join(", ", flags) + ".";

    /// <summary>Lists the values Apple Mail keeps for itself. They are not part of the message, so leaving them out is no loss.</summary>
    internal static void ReportBookkeeping(EmailDocument document, ICollection<EmailDiagnostic> diagnostics,
        string code = "EMAIL_STORE_PST_APPLE_MAIL_BOOKKEEPING", string target = "PST item") {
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
        diagnostics.Add(new EmailDiagnostic(code,
            "Apple Mail kept these values for its own use, and the " + target + " does not have them: " +
            string.Join(", ", kept) + ".", OfficeDiagnosticSeverity.Information, "source-metadata/emlx"));
    }

    /// <summary>Reports mailbox flags, such as flagged or answered, that a PST item would lose.</summary>
    internal static void ReportLostFlags(EmailDocument document, ICollection<EmailDiagnostic> diagnostics) {
        // An X-Status header stays among the transport headers, where a mail program looks for none of these flags.
        string[] lost = FindFlags(document, OutlookKeeps(document));
        if (lost.Length == 0) return;
        diagnostics.Add(EmailConversionAnalyzer.CreateLossDiagnostic(OfficeLossPolicy.Report,
            "EMAIL_STORE_PST_MAILBOX_FLAGS_NOT_REPRESENTED",
            "The PST item does not keep these mailbox flags: " + string.Join(", ", lost) + ".",
            "source-metadata/flags"));
    }

    /// <summary>
    /// Records the state the target of an export keeps for a message, and reports the mailbox flags that do not come back when
    /// the target is opened again.
    /// </summary>
    internal static void HoldState(EmailDocument document, string itemId, string operation,
        ICollection<EmailDiagnostic> diagnostics, params string[] held) {
        document.MailboxStateHeldByTarget = held;
        string[] lost = FindLostFlags(document);
        if (lost.Length == 0) return;
        diagnostics.Add(EmailDiagnostic.ForStore(FlagsNotWritten, DescribeLostFlags(lost),
            OfficeDiagnosticSeverity.Warning, string.Concat("item/", itemId), OfficeConversionLossKind.Omission,
            operation: operation, suggestedAction: "Export to EMLX files with their metadata to keep these flags."));
    }

    /// <summary>Names the mailbox flags of a message that <see cref="EmailDocument.MailboxStateHeldByTarget"/> does not have.</summary>
    internal static string[] FindLostFlags(EmailDocument document) {
        IReadOnlyCollection<string> held = document.MailboxStateHeldByTarget ?? Array.Empty<string>();
        // Outlook items say three of them with a follow-up flag and their last action.
        var state = new List<string>();
        if (MboxStatusFlags.IsFlagged(document)) state.Add("Flagged");
        if (MboxStatusFlags.IsAnswered(document)) state.Add("Answered");
        if (MboxStatusFlags.IsForwarded(document)) state.Add("Forwarded");
        return FindFlags(document, flag => IsProtectionKept(document, flag)).Union(state)
            .Where(flag => !held.Contains(flag)).OrderBy(flag => flag, StringComparer.Ordinal).ToArray();
    }

    /// <summary>The state an Outlook file keeps. It has no deleted mark and only one last action.</summary>
    internal static string[] GetStateHeldByOutlookFile(EmailDocument document) =>
        new[] { "Flagged", "Answered", "Forwarded" }.Where(OutlookKeeps(document)).ToArray();

    /// <summary>
    /// True for an Outlook property that says no more than a mailbox flag the target keeps. A completed flag, its dates and texts,
    /// another color, and a reply to all say more.
    /// </summary>
    internal static bool IsHeldAsFlag(EmailDocument document, ushort propertyId, object? value, IReadOnlyCollection<string>? held) {
        if (held is not { Count: > 0 }) return false;
        bool flagged = held.Contains("Flagged") && document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged;
        int? verb = document.Mapi.GetNullableValue(MboxStatusFlags.LastVerbExecuted);
        bool replied = held.Contains("Answered") && verb == MboxStatusFlags.RepliedVerb;
        bool forwarded = held.Contains("Forwarded") && verb == MboxStatusFlags.ForwardedVerb;
        if (propertyId == MapiKnownProperties.PidTag.FlagStatus.GetStandardPropertyId()) {
            return flagged && value is (int)OutlookFollowUpStatus.Flagged;
        }
        if (propertyId == MapiKnownProperties.PidTag.FollowupIcon.GetStandardPropertyId()) return flagged && value is (int)OutlookFollowUpIcon.Red;
        if (propertyId == MboxStatusFlags.LastVerbExecuted.GetStandardPropertyId()) return replied || forwarded;
        return propertyId == MapiKnownProperties.PidTag.IconIndex.GetStandardPropertyId() &&
            (replied && value is RepliedIcon || forwarded && value is ForwardedIcon);
    }

    private static string[] FindFlags(EmailDocument document, Func<string, bool> isKept) => document.Properties
        .Where(pair => pair.Value is true && pair.Key.StartsWith(FlagPrefix, StringComparison.OrdinalIgnoreCase))
        .Select(pair => pair.Key.Substring(FlagPrefix.Length))
        .Where(flag => flag != NotJunkFlag && !isKept(flag))
        .OrderBy(flag => flag, StringComparer.Ordinal).ToArray();

    // Looks at the properties an Outlook file gets in the end, because the caller can set or remove them last.
    private static Func<string, bool> OutlookKeeps(EmailDocument document) {
        if (!document.Properties.Keys.Any(static key => key.StartsWith(FlagPrefix, StringComparison.OrdinalIgnoreCase)) &&
            !MboxStatusFlags.IsFlagged(document) && !MboxStatusFlags.IsAnswered(document) && !MboxStatusFlags.IsForwarded(document)) return static _ => false;
        var properties = new MsgPropertyBuilder(document.MapiProperties.Where(static property =>
            MapiKnownProperties.PidTag.FlagStatus.Matches(property) || MboxStatusFlags.LastVerbExecuted.Matches(property)));
        if (OutlookMessageSemanticsWriter.SupportsFollowUp(document)) {
            OutlookMessageSemanticsWriter.WriteFollowUp(properties, document.MessageMetadata.FollowUp);
        }
        AddMessageState(properties, document);
        int? status = properties.Properties.GetNullableMapiValue(MapiKnownProperties.PidTag.FlagStatus);
        int? verb = properties.Properties.GetNullableMapiValue(MboxStatusFlags.LastVerbExecuted);
        return flag => flag switch {
            // A completed follow-up says that the message was flagged and is done.
            "Flagged" => status is (int)OutlookFollowUpStatus.Flagged or (int)OutlookFollowUpStatus.Complete,
            "Answered" => verb is MboxStatusFlags.RepliedVerb or MboxStatusFlags.RepliedToAllVerb,
            "Forwarded" => verb == MboxStatusFlags.ForwardedVerb,
            _ => IsProtectionKept(document, flag)
        };
    }

    private static bool IsProtectionKept(EmailDocument document, string flag) =>
        flag is "Signed" or "Encrypted" && document.Protection.IsProtected;

    private static bool CreatesFollowUp(EmailDocument document) =>
        MboxStatusFlags.IsSet(document, MboxStatusFlags.FlaggedProperty) &&
        !document.MessageMetadata.FollowUp.Status.HasValue && !document.MessageMetadata.FollowUp.RawStatus.HasValue &&
        !document.Mapi.GetNullableValue(MapiKnownProperties.PidTag.FlagStatus).HasValue &&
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

    // The flags with a name of their own are not among these.
    private static IEnumerable<string> FindLostFlagValues(EmailDocument document, long flags) {
        if ((flags & DisplayStateFlags) != 0) yield return "text size, junk level or highlighting";
        if ((flags & ReadFlag) != 0 != (document.MessageMetadata.IsRead == true)) yield return "read state";
        if ((flags & DraftFlag) != 0 && !document.MessageMetadata.IsDraft) yield return "draft state";
        int attachments = GetAttachmentCount(flags);
        // The largest count also appears on messages without attachments, so it is reported instead of compared.
        if (attachments != AttachmentCountMask && attachments > document.Attachments.Count) yield return "attachment count";
        EmailMessageImportance importance = document.MessageMetadata.Importance ?? EmailMessageImportance.Normal;
        bool isPriorityKept = ((int)(flags >> PriorityShift) & PriorityMask) switch {
            0 or 3 => true,
            1 or 2 => importance == EmailMessageImportance.High,
            4 or 5 => importance == EmailMessageImportance.Low,
            _ => false
        };
        if (!isPriorityKept) yield return "priority";
    }

    private static bool IsInMessage(EmailDocument document, string header, bool copiesSource) => !copiesSource || document.Headers.Any(item => item.Name.Equals(header, StringComparison.OrdinalIgnoreCase));

    private static bool IsReceivedDateKept(EmailDocument document, long received, EmailFileFormat target) =>
        target != EmailFileFormat.Eml || document.MailboxStateHeldByTarget?.Contains(ReceivedDate) == true ||
        MimeParser.ReadReceivedDate(document.Headers, new List<EmailDiagnostic>(), "headers")?.ToUnixTimeSeconds() == received;

    private static bool IsRepresented(EmailDocument document, string key, object? value, EmailFileFormat target, bool copiesSource) => key switch {
        "date-received" => value is long received && document.ReceivedDate?.ToUnixTimeSeconds() == received &&
            IsReceivedDateKept(document, received, target),
        "date-sent" => value is long sent && document.Date?.ToUnixTimeSeconds() == sent && IsInMessage(document, "Date", copiesSource),
        "subject" => value is string subject && subject == document.Subject && IsInMessage(document, "Subject", copiesSource),
        "message-id" => value is string identifier &&
            identifier.Trim().Trim('<', '>') == document.MessageId?.Trim().Trim('<', '>') && IsInMessage(document, "Message-ID", copiesSource),
        _ => IsBookkeeping(key, value)
    };
}
