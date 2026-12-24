namespace OfficeIMO.Email;

/// <summary>
/// Decides which MAPI properties an EML file loses. A property is lost unless the MIME message carries its value, or it
/// only describes the stored copy (identifiers, sizes, code pages) and every mail store creates its own.
/// Anything this class does not recognise counts as lost.
/// </summary>
internal static class EmlSourceMetadata {
    private const int MaximumNames = 5;
    private static readonly Guid AttachmentSet = new Guid("96357F7F-59E1-47D0-99A7-46515C183B54");

    // Written to the message as headers, bodies or parts, unless IsContentWritten finds a value that is not. Unresolved addresses are reported by the envelope analysis.
    private static readonly HashSet<ushort> MessageContent = new HashSet<ushort> {
        0x0017, 0x0023, 0x0026, 0x0029, 0x0036, 0x0037, 0x0039, 0x003D, 0x0042, 0x0050, 0x0064, 0x0065, 0x0070, 0x0071,
        0x007D, 0x0C1A, 0x0C1E, 0x0C1F, 0x0E03, 0x0E04, 0x0E1B, 0x0E1D, 0x0E1F, 0x1000, 0x1009, 0x1013, 0x1016, 0x1035,
        0x1039, 0x1042, 0x5D01, 0x5D02
    };

    // Identity, access, size, encoding, timestamps and delivery bookkeeping of the stored copy. The icon (0x1080) is
    // checked through the typed metadata.
    private static readonly HashSet<ushort> StoredCopy = new HashSet<ushort> {
        0x0002, 0x003B, 0x003F, 0x0040, 0x0041, 0x0043, 0x0044, 0x0051, 0x0052, 0x0057, 0x0058, 0x0063, 0x0075, 0x0076,
        0x0077, 0x0078, 0x0C17, 0x0C19, 0x0C1D, 0x0E01, 0x0E06, 0x0E07, 0x0E08, 0x0E09, 0x0E17, 0x0E20, 0x0E21, 0x0FF4,
        0x0FF5, 0x0FF6, 0x0FF7, 0x0FF8, 0x0FF9, 0x0FFA, 0x0FFB, 0x0FFE, 0x0FFF, 0x1080, 0x1097, 0x3007, 0x3008, 0x300B,
        0x3013, 0x3016, 0x340D, 0x3FDE, 0x3FF1, 0x3FFA, 0x3FFC, 0x3FFD, 0x5909, 0x65E0, 0x65E1, 0x65E2, 0x65E3, 0x67F2,
        0x67F3
    };

    private static readonly HashSet<ushort> AttachmentContent = new HashSet<ushort> {
        // Name, data, extension, method, rendering, media type, content ID, location and inline flag.
        0x3001, 0x3701, 0x3703, 0x3704, 0x3705, 0x3707, 0x3709, 0x370B, 0x370E, 0x3712, 0x3713, 0x3714,
        // Exception times, which matter only with nonzero exception flags, and the hidden flag, which is checked
        // through the typed attachment.
        0x7FFA, 0x7FFB, 0x7FFC, 0x7FFE
    };

    // These say something only when set: original sensitivity, last action, follow-up, to-do and calendar flags.
    private static readonly HashSet<ushort> LostWhenSet = new HashSet<ushort> {
        0x002E, 0x0E2B, 0x1081, 0x1082, 0x1090, 0x1095, 0x7FFD, 0x7FFF
    };

    // PSETID_Common: reminder timing (read with ReminderSet), privacy, aging, side effects, versions, sending account.
    private static readonly HashSet<uint> CommonStoredCopy = new HashSet<uint> {
        0x8501, 0x8502, 0x8506, 0x850E, 0x8510, 0x8552, 0x8554, 0x8560, 0x8580, 0x8581, 0x85BF
    };

    // PSETID_Common ReminderSet and TaskMode.
    private static readonly HashSet<uint> CommonLostWhenSet = new HashSet<uint> { 0x8503, 0x8518 };

    // PSETID_Task status, percent complete and complete, which Outlook also writes to ordinary messages.
    private static readonly HashSet<uint> TaskLostWhenSet = new HashSet<uint> { 0x8101, 0x8102, 0x811C };

    /// <summary>Returns the names of the lost values, or null when EML carries everything.</summary>
    internal static string? DescribeLoss(EmailDocument document, EmailSaveOptions options) {
        var lost = new List<string>();
        foreach (MapiProperty property in document.MapiProperties) {
            if (!IsMessagePropertyKept(document, property, options)) Add(property);
        }
        foreach (EmailAttachment attachment in document.Attachments) {
            foreach (MapiProperty property in attachment.MapiProperties) {
                if (!IsAttachmentPropertyKept(property)) Add(property);
            }
            // Hiding is implied for inline content. Any other hidden attachment becomes an ordinary visible one.
            if (attachment.IsHidden && !attachment.IsInline) lost.Add(MapiKnownProperties.PidTag.AttachmentHidden.CanonicalName);
            // The place of an attachment inside a rich-text body has no counterpart in a MIME part.
            if (attachment.RenderingPosition >= 0 && document.Body.Rtf != null && document.Body.Html == null) {
                lost.Add(MapiKnownProperties.PidTag.RenderingPosition.CanonicalName);
            }
            if (attachment.TnefAttributes.Count > 0) lost.Add("TNEF attachment attributes");
            if (attachment.StructuredStorageStreams.Count > 0) lost.Add("structured attachment storage");
        }
        if (document.TnefAttributes.Count > 0) lost.Add("TNEF message attributes");
        if (document.MapiProperties.Count > 0) {
            // The typed values can change after loading, and Bcc recipients exist without the display property.
            if (!IsMessageClassKept(document, document.MessageClass)) lost.Add(MapiKnownProperties.PidTag.MessageClass.CanonicalName);
            if (!options.IncludeBccHeader && document.Recipients.Any(recipient => recipient.Kind == EmailRecipientKind.Bcc)) {
                lost.Add(MapiKnownProperties.PidTag.DisplayBcc.CanonicalName);
            }
            // A receipt request needs an address to answer to: its own destination, the sender or the From address.
            EmailHeader[] receipts = MimeMessageMetadataProjection.CreateReceiptHeaders(document, preserveRawAddressList: false).ToArray();
            if (document.MessageMetadata.ReadReceiptRequested && !receipts.Any(header => header.Name == "Disposition-Notification-To")) {
                lost.Add(MapiKnownProperties.PidTag.ReadReceiptRequested.CanonicalName);
            }
            if (document.MessageMetadata.DeliveryReceiptRequested && !receipts.Any(header => header.Name == "Return-Receipt-To")) {
                lost.Add(MapiKnownProperties.PidTag.OriginatorDeliveryReportRequested.CanonicalName);
            }
            if (document.MessageMetadata.OriginalSensitivity is not (null or 0)) {
                lost.Add(MapiKnownProperties.PidTag.OriginalSensitivity.CanonicalName);
            }
            // Follow-up, reminder and voting state, as the properties Outlook would store for the current values.
            var semantics = new MsgPropertyBuilder(Array.Empty<MapiProperty>());
            var unwritable = new List<EmailDiagnostic>();
            OutlookMessageSemanticsWriter.Apply(semantics, document, 65001, unwritable, "message");
            if (unwritable.Count > 0) lost.Add(MapiKnownProperties.PidLid.VerbStream.CanonicalName);
            foreach (MapiProperty property in semantics.Properties) {
                if (!IsMessagePropertyKept(document, property, options)) Add(property);
            }
        }
        EmailMessageMetadata metadata = document.MessageMetadata;
        // Replied, forwarded and custom icons are state. The others follow from the read and draft flags.
        if (metadata.IconIndex is int icon && icon is not (-1 or 0x100 or 0x101 or 0x102 or 0x103)) {
            lost.Add(MapiKnownProperties.PidTag.IconIndex.CanonicalName);
        }
        if (metadata.ReactionsSummary != null || metadata.OwnerReactionHistory != null ||
            !string.IsNullOrEmpty(metadata.OwnerReactionType) || metadata.ReactionsCount > 0) lost.Add("reactions");
        if (lost.Count == 0) return null;

        string[] names = lost.Distinct(StringComparer.Ordinal).ToArray();
        string listed = string.Join(", ", names.Take(MaximumNames));
        return names.Length <= MaximumNames ? listed : string.Concat(listed, " and ",
            (names.Length - MaximumNames).ToString(CultureInfo.InvariantCulture), " more");

        void Add(MapiProperty property) => lost.Add(Describe(property));
    }

    private static bool IsMessagePropertyKept(EmailDocument document, MapiProperty property, EmailSaveOptions options) {
        if (IsEmpty(property)) return true;
        if (property.Name is MapiNamedProperty name) return IsNamedPropertyKept(document, name, property.Value);
        ushort id = property.PropertyId;
        if (id == MapiKnownProperties.PidTag.MessageClass.GetStandardPropertyId()) {
            return property.Value is string messageClass && IsMessageClassKept(document, messageClass);
        }
        if (id == MapiKnownProperties.PidTag.DisplayBcc.GetStandardPropertyId()) {
            // The Bcc header is written from the recipients or the retained header, never from this property.
            return options.IncludeBccHeader && (document.Recipients.Any(recipient => recipient.Kind == EmailRecipientKind.Bcc) ||
                document.Headers.Any(header => header.Name.Equals("Bcc", StringComparison.OrdinalIgnoreCase)));
        }
        return MessageContent.Contains(id) && property.Value != null && IsContentWritten(document, id, property.Value) ||
            StoredCopy.Contains(id) || LostWhenSet.Contains(id) && IsUnset(property.Value);
    }

    // The message is written from the typed document, so a value that loading could not turn into one is lost.
    private static bool IsContentWritten(EmailDocument document, ushort id, object value) {
        if (Is(MapiKnownProperties.PidTag.DisplayTo)) return HasRecipient(EmailRecipientKind.To, "To");
        if (Is(MapiKnownProperties.PidTag.DisplayCc)) return HasRecipient(EmailRecipientKind.Cc, "Cc");
        if (Is(MapiKnownProperties.PidTag.ReplyRecipientNames)) return HasRecipient(EmailRecipientKind.ReplyTo, "Reply-To");
        if (Is(MapiKnownProperties.PidTag.Importance)) return value is int importance && Enum.IsDefined(typeof(EmailMessageImportance), importance);
        if (Is(MapiKnownProperties.PidTag.Priority)) return value is int priority && Enum.IsDefined(typeof(EmailMessagePriority), priority);
        if (Is(MapiKnownProperties.PidTag.Sensitivity)) return value is >= 0 and <= 3;
        if (Is(MapiKnownProperties.PidTag.TransportMessageHeaders)) {
            return document.Headers.Count > 0 || value is string text && (string.IsNullOrWhiteSpace(text) || text.IndexOf(':') >= 0);
        }
        // Rich text that decompresses but is not in the body was removed by the caller.
        return !Is(MapiKnownProperties.PidTag.RtfCompressed) || document.Body.Rtf != null || value is byte[] compressed &&
            MapiCompressedRtfCodec.TryDecompress(compressed, long.MaxValue, new List<EmailDiagnostic>(), "rtf", CancellationToken.None, out _);

        bool Is(MapiPropertyKey key) => id == key.GetStandardPropertyId();
        bool HasRecipient(EmailRecipientKind kind, string header) => document.Recipients.Any(recipient => recipient.Kind == kind) ||
            document.Headers.Any(item => item.Name.Equals(header, StringComparison.OrdinalIgnoreCase));
    }

    // Calendar, contact and task classes are described by the part that replaces them.
    private static bool IsMessageClassKept(EmailDocument document, string? messageClass) =>
        string.IsNullOrEmpty(messageClass) || document.OutlookItemKind != OutlookItemKind.Message ||
        string.Equals(messageClass, "IPM.Note", StringComparison.OrdinalIgnoreCase);

    private static bool IsAttachmentPropertyKept(MapiProperty property) {
        if (IsEmpty(property)) return true;
        if (property.Name is MapiNamedProperty name) {
            return name.PropertySet == AttachmentSet && name.Name == "AttachmentWasSavedToCloud" && IsUnset(property.Value);
        }
        ushort id = property.PropertyId;
        return AttachmentContent.Contains(id) && (property.Value != null || property.PropertyType == MapiPropertyType.Object) ||
            StoredCopy.Contains(id) || LostWhenSet.Contains(id) && IsUnset(property.Value);
    }

    private static bool IsNamedPropertyKept(EmailDocument document, MapiNamedProperty name, object? value) {
        if (name.Name is string text) {
            // The language is written as a header. Others are lost only when the retained headers no longer have them.
            if (name.PropertySet == MapiPropertySets.InternetHeaders) {
                return text.Equals("acceptlanguage", StringComparison.OrdinalIgnoreCase) && value is string ||
                    document.Headers.Any(header => header.Name.Equals(text, StringComparison.OrdinalIgnoreCase));
            }
            return name.PropertySet == MapiPropertySets.PublicStrings && text.Equals("Keywords", StringComparison.OrdinalIgnoreCase) ||
                name.PropertySet == MapiPropertySets.Common && text == "InTransitMessageCorrelator";
        }
        uint id = name.LocalId.GetValueOrDefault();
        if (name.PropertySet == MapiPropertySets.Common) {
            return CommonStoredCopy.Contains(id) || CommonLostWhenSet.Contains(id) && IsUnset(value);
        }
        return name.PropertySet == MapiPropertySets.Task && TaskLostWhenSet.Contains(id) && IsUnset(value);
    }

    // A value that could not be decoded is retained as raw bytes. A Null property never has a value.
    private static bool IsEmpty(MapiProperty property) => property.Value switch {
        null => property.PropertyType == MapiPropertyType.Null || property.RawData is not { Length: > 0 },
        string text => text.Length == 0,
        Array array => array.Length == 0,
        _ => false
    };

    private static bool IsUnset(object? value) => value switch {
        bool flag => !flag,
        short number => number == 0,
        int number => number == 0,
        long number => number == 0,
        double number => number == 0,
        _ => false
    };

    private static string Describe(MapiProperty property) => MapiKnownProperties.Find(property)?.CanonicalName ??
        property.Name?.Name ?? (property.Name?.LocalId is uint localId
            ? "named property 0x" + localId.ToString("X4", CultureInfo.InvariantCulture)
            : "property 0x" + property.PropertyId.ToString("X4", CultureInfo.InvariantCulture));
}
