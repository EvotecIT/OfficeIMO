using OfficeIMO.Email.Store;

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
        0x007D, 0x0C1A, 0x0C1E, 0x0C1F, 0x0E03, 0x0E04, 0x0E1B, 0x0E1D, 0x0E1F, 0x1000, 0x1009, 0x1013, 0x1014, 0x1016, 0x1035,
        0x1039, 0x1042, 0x5D01, 0x5D02
    };

    // Identity, access, size, encoding, timestamps and delivery bookkeeping of the stored copy. The icon (0x1080) is
    // checked through the typed metadata.
    private static readonly HashSet<ushort> StoredCopy = new HashSet<ushort> {
        0x0002, 0x003B, 0x003F, 0x0040, 0x0041, 0x0043, 0x0044, 0x0051, 0x0052, 0x0057, 0x0058, 0x0063, 0x0075, 0x0076,
        0x0077, 0x0078, 0x0C17, 0x0C19, 0x0C1D, 0x0E01, 0x0E06, 0x0E07, 0x0E08, 0x0E09, 0x0E17, 0x0E20, 0x0E21, 0x0FF4,
        0x0FF5, 0x0FF6, 0x0FF7, 0x0FF8, 0x0FF9, 0x0FFA, 0x0FFB, 0x0FFE, 0x0FFF, 0x1080, 0x1097, 0x3007, 0x3008, 0x300B,
        0x3013, 0x3016, 0x340D, 0x3FD9, 0x3FDE, 0x3FF1, 0x3FFA, 0x3FFC, 0x3FFD, 0x5909, 0x65E0, 0x65E1, 0x65E2, 0x65E3
    };

    // MS-OXPROPS 1.3.3: properties that a message store keeps for itself and that are never sent with a message.
    private const ushort FirstStoreProperty = 0x6600;
    private const ushort LastStoreProperty = 0x67FF;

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

    // PSETID_Common: reminder timing (read with ReminderSet), privacy, aging, side effects, versions, sending account and
    // the sort order of the to-do list.
    private static readonly HashSet<uint> CommonStoredCopy = new HashSet<uint> {
        0x8501, 0x8502, 0x8506, 0x850E, 0x8510, 0x8552, 0x8554, 0x8560, 0x8580, 0x8581, 0x85A0, 0x85A1, 0x85BF
    };

    // PSETID_Common ReminderSet and TaskMode.
    private static readonly HashSet<uint> CommonLostWhenSet = new HashSet<uint> { 0x8503, 0x8518 };

    // PSETID_Task status, percent complete and complete, which Outlook also writes to ordinary messages.
    private static readonly HashSet<uint> TaskLostWhenSet = new HashSet<uint> { 0x8101, 0x8102, 0x811C };

    // PSETID_Task: recalculation and offline bookkeeping of a task form.
    private static readonly HashSet<uint> TaskItemLostWhenSet = new HashSet<uint> { 0x8124, 0x812C };

    // PSETID_Address values that Outlook derives from the contact: how the file-as name was chosen, whether there is a
    // picture, the character set, the lists of e-mail slots in use, and the entry IDs of its e-mail addresses. Addresses
    // without an SMTP form are reported by the portable content analysis.
    private static readonly HashSet<uint> ContactDerived = new HashSet<uint> {
        0x8006, 0x8015, 0x8023, 0x8026, 0x8027, 0x8028, 0x8029, 0x8085, 0x8095, 0x80A5
    };

    // PSETID_Address automatic journaling, and an undocumented flag that Outlook writes next to it.
    private static readonly HashSet<uint> ContactLostWhenSet = new HashSet<uint> { 0x8025, 0x8063 };

    // PSETID_Appointment values derived from the time, recurrence and attendees that the calendar part holds, and the
    // sending and display state of the stored item. A recurrence that cannot be written is reported on its own.
    private static readonly HashSet<uint> AppointmentDerived = new HashSet<uint> {
        0x8200, 0x8202, 0x8203, 0x8204, 0x8207, 0x8213, 0x8229, 0x8231, 0x8232, 0x8234, 0x8235, 0x8236, 0x8237, 0x8238, 0x823A,
        0x823B, 0x823C, 0x825E, 0x825F
    };

    // PSETID_Appointment color, counter proposal and undocumented flags.
    private static readonly HashSet<uint> AppointmentLostWhenSet = new HashSet<uint> {
        0x8214, 0x8241, 0x8244, 0x8245, 0x8256, 0x8257, 0x8259
    };
    private const uint IntendedBusyStatus = 0x8224;
    private const uint SeriesTimeZone = 0x8233;
    private const uint SeriesTimeZoneDefinition = 0x8260;

    /// <summary>
    /// Reports the values EML does not carry. Losing stored Outlook data follows the loss policy. Bcc recipients and
    /// follow-up state that only the message model holds do not stop the save, but they are reported.
    /// </summary>
    internal static IEnumerable<EmailDiagnostic> Analyze(EmailDocument document, EmailSaveOptions options, bool hasAppleMailFlags,
        bool writesStatusHeader = false) {
        IReadOnlyCollection<string>? held = document.MailboxStateHeldByTarget ?? (writesStatusHeader ? MboxStatusFlags.HeaderState : null);
        List<string> lost = FindLostSourceData(document, options, held);
        List<string> state = FindLostState(document, options, held);
        bool isOutlookSource = document.MapiProperties.Count > 0;
        bool omitsBcc = !options.IncludeBccHeader && HasBcc(document);
        if (isOutlookSource) {
            lost.AddRange(state);
        } else {
            // The Apple Mail envelope has a flag of its own.
            if (hasAppleMailFlags && document.MessageMetadata.FollowUp.Status == OutlookFollowUpStatus.Flagged) {
                state.Remove(MapiKnownProperties.PidTag.FlagStatus.CanonicalName);
            }
            if (state.Count > 0) yield return Create(OfficeLossPolicy.Report, state);
            if (omitsBcc) {
                yield return new EmailDiagnostic(EmailDiagnosticCodes.BccRecipientsOmitted,
                    "The Bcc recipients are left out so that the file does not show them to the other recipients. " + IncludeBcc,
                    OfficeDiagnosticSeverity.Information, "recipients/bcc");
            }
        }
        if (lost.Count > 0) {
            yield return Create(options.LossPolicy, lost,
                lost.Contains(MapiKnownProperties.PidTag.DisplayBcc.CanonicalName) && omitsBcc ? " " + IncludeBcc : null);
        }

        static EmailDiagnostic Create(OfficeLossPolicy policy, List<string> values, string? advice = null) {
            string[] names = values.Distinct(StringComparer.Ordinal).ToArray();
            string listed = string.Join(", ", names.Take(MaximumNames));
            if (names.Length > MaximumNames) {
                listed += " and " + (names.Length - MaximumNames).ToString(CultureInfo.InvariantCulture) + " more";
            }
            return EmailConversionAnalyzer.CreateLossDiagnostic(policy, EmailDiagnosticCodes.SourceMetadataNotRepresentedInEml,
                "The message content is kept, but EML has no place for this Outlook metadata: " + listed + "." + advice, "source-metadata");
        }
    }

    private const string IncludeBcc = "Set EmailSaveOptions.IncludeBccHeader to write them.";

    private static bool HasBcc(EmailDocument document) =>
        document.Recipients.Any(recipient => recipient.Kind == EmailRecipientKind.Bcc) ||
        document.Headers.Any(header => header.Name.Equals("Bcc", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(header.Value));

    private static List<string> FindLostSourceData(EmailDocument document, EmailSaveOptions options, IReadOnlyCollection<string>? held) {
        var lost = new List<string>();
        SemanticPartProperties? carried = null;
        foreach (MapiProperty property in document.MapiProperties) {
            if (IsMessagePropertyKept(document, property, options, held)) continue;
            carried ??= SemanticPartProperties.Create(document, options.MaxOutputBytes);
            if (!carried.Holds(property)) lost.Add(Describe(property));
        }
        EmailAttachment? contactPhoto = VCardCodec.FindPhotoInCard(document, VCardCodec.FindSemanticAttachment(document) != null &&
            EmailConversionAnalyzer.HasUnchangedMimeSemanticSource(document));
        foreach (EmailAttachment attachment in document.Attachments) {
            // The vCard holds the contact picture, which says that the attachment is one and why Outlook hides it.
            bool isContactPhoto = ReferenceEquals(attachment, contactPhoto);
            foreach (MapiProperty property in attachment.MapiProperties) {
                if (!IsAttachmentPropertyKept(attachment, property) &&
                    !(isContactPhoto && MapiKnownProperties.PidTag.AttachmentContactPhoto.Matches(property))) lost.Add(Describe(property));
            }
            // Hiding is implied for inline content. Any other hidden attachment becomes an ordinary visible one.
            if (attachment.IsHidden && !attachment.IsInline && !isContactPhoto) lost.Add(MapiKnownProperties.PidTag.AttachmentHidden.CanonicalName);
            // The place of an attachment inside a rich-text body has no counterpart in a MIME part.
            if (attachment.RenderingPosition >= 0 && !isContactPhoto && document.Body.Rtf != null && document.Body.Html == null) {
                lost.Add(MapiKnownProperties.PidTag.RenderingPosition.CanonicalName);
            }
            if (attachment.StructuredStorageStreams.Count > 0) lost.Add("structured attachment storage");
        }
        lost.AddRange(TnefSourceAttributes.FindUnrepresented(document));
        if (document.MapiProperties.Count > 0 && !options.IncludeBccHeader &&
            document.Recipients.Any(recipient => recipient.Kind == EmailRecipientKind.Bcc)) {
            // Bcc recipients exist without the display property.
            lost.Add(MapiKnownProperties.PidTag.DisplayBcc.CanonicalName);
        }
        EmailMessageMetadata metadata = document.MessageMetadata;
        // Replied, forwarded and custom icons are state. The others follow from the read and draft flags.
        if (metadata.IconIndex is int icon && icon is not (-1 or 0x100 or 0x101 or 0x102 or 0x103) &&
            !(HasSemanticPart(document) && icon is >= 0x200 and < 0x600) &&
            !PstMailboxMetadata.IsHeldAsFlag(document, MapiKnownProperties.PidTag.IconIndex.GetStandardPropertyId(), icon, held)) {
            lost.Add(MapiKnownProperties.PidTag.IconIndex.CanonicalName);
        }
        if (metadata.ReactionsSummary != null || metadata.OwnerReactionHistory != null ||
            !string.IsNullOrEmpty(metadata.OwnerReactionType) || metadata.ReactionsCount > 0) lost.Add("reactions");
        return lost;
    }

    // The typed values can be set on a message without MAPI properties and can change after loading.
    private static List<string> FindLostState(EmailDocument document, EmailSaveOptions options, IReadOnlyCollection<string>? held) {
        var lost = new List<string>();
        EmailMessageMetadata metadata = document.MessageMetadata;
        if (!IsMessageClassKept(document, document.MessageClass)) lost.Add(MapiKnownProperties.PidTag.MessageClass.CanonicalName);
        // A receipt request needs an address to answer to: its own destination, the sender or the From address.
        EmailHeader[] receipts = MimeMessageMetadataProjection.CreateReceiptHeaders(document, preserveRawAddressList: false).ToArray();
        if (metadata.ReadReceiptRequested && !receipts.Any(header => header.Name == "Disposition-Notification-To")) {
            lost.Add(MapiKnownProperties.PidTag.ReadReceiptRequested.CanonicalName);
        }
        if (metadata.DeliveryReceiptRequested && !receipts.Any(header => header.Name == "Return-Receipt-To")) {
            lost.Add(MapiKnownProperties.PidTag.OriginatorDeliveryReportRequested.CanonicalName);
        }
        if (metadata.OriginalSensitivity is not (null or 0)) lost.Add(MapiKnownProperties.PidTag.OriginalSensitivity.CanonicalName);
        // Follow-up, reminder and voting state, as the properties Outlook would store for the current values.
        var semantics = new MsgPropertyBuilder(Array.Empty<MapiProperty>());
        var unwritable = new List<EmailDiagnostic>();
        OutlookMessageSemanticsWriter.Apply(semantics, document, 65001, unwritable, "message");
        if (unwritable.Count > 0) lost.Add(MapiKnownProperties.PidLid.VerbStream.CanonicalName);
        foreach (MapiProperty property in semantics.Properties) {
            if (!IsMessagePropertyKept(document, property, options, held)) lost.Add(Describe(property));
        }
        return lost;
    }

    private static bool IsMessagePropertyKept(EmailDocument document, MapiProperty property, EmailSaveOptions options, IReadOnlyCollection<string>? held) {
        if (IsEmpty(property)) return true;
        if (property.Name is MapiNamedProperty name) return IsNamedPropertyKept(document, name, property.Value);
        ushort id = property.PropertyId;
        // PidTagStartDate and PidTagEndDate repeat the time of an appointment.
        if (id == 0x0060 && document.Appointment?.Start is { } start) return property.Value is DateTimeOffset value && value == start;
        if (id == 0x0061 && document.Appointment?.End is { } end) return property.Value is DateTimeOffset value && value == end;
        if (id == MapiKnownProperties.PidTag.MessageClass.GetStandardPropertyId()) {
            return property.Value is string messageClass && IsMessageClassKept(document, messageClass);
        }
        if (id == MapiKnownProperties.PidTag.DisplayBcc.GetStandardPropertyId()) {
            // The Bcc header is written from the recipients or the retained header, never from this property.
            return options.IncludeBccHeader && (document.Recipients.Any(recipient => recipient.Kind == EmailRecipientKind.Bcc) ||
                document.Headers.Any(header => header.Name.Equals("Bcc", StringComparison.OrdinalIgnoreCase)));
        }
        return MessageContent.Contains(id) && property.Value != null && IsContentWritten(document, id, property.Value) ||
            IsStoredCopy(id) || LostWhenSet.Contains(id) && IsUnset(property.Value) || PstMailboxMetadata.IsHeldAsFlag(document, id, property.Value, held);
    }

    private static bool IsStoredCopy(ushort id) => StoredCopy.Contains(id) || id is >= FirstStoreProperty and <= LastStoreProperty;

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
        if (Is(MsgWriter.BodyContentLocation)) return document.Body.HtmlContentLocation != null;
        // Rich text that decompresses but is not in the body was removed by the caller.
        return !Is(MapiKnownProperties.PidTag.RtfCompressed) || document.Body.Rtf != null || value is byte[] compressed &&
            MapiCompressedRtfCodec.TryDecompress(compressed, long.MaxValue, new List<EmailDiagnostic>(), "rtf", CancellationToken.None, out _);

        bool Is(MapiPropertyKey key) => id == key.GetStandardPropertyId();
        bool HasRecipient(EmailRecipientKind kind, string header) => document.Recipients.Any(recipient => recipient.Kind == kind) ||
            document.Headers.Any(item => item.Name.Equals(header, StringComparison.OrdinalIgnoreCase));
    }

    // These items are written as a calendar or vCard part.
    private static bool HasSemanticPart(EmailDocument document) =>
        document.OutlookItemKind is OutlookItemKind.Appointment or OutlookItemKind.Contact or OutlookItemKind.Task;

    // Calendar, contact and task classes are described by the part that replaces them.
    private static bool IsMessageClassKept(EmailDocument document, string? messageClass) =>
        string.IsNullOrEmpty(messageClass) || document.OutlookItemKind != OutlookItemKind.Message ||
        string.Equals(messageClass, "IPM.Note", StringComparison.OrdinalIgnoreCase);

    private static bool IsAttachmentPropertyKept(EmailAttachment attachment, MapiProperty property) {
        if (IsEmpty(property)) return true;
        if (property.Name is MapiNamedProperty name) {
            return EmailAttachmentPlacement.IsCarriedByPart(attachment, name, property.Value) || name.PropertySet == AttachmentSet && name.Name == "AttachmentWasSavedToCloud" && IsUnset(property.Value);
        }
        ushort id = property.PropertyId;
        return AttachmentContent.Contains(id) && (property.Value != null || property.PropertyType == MapiPropertyType.Object) ||
            IsStoredCopy(id) || LostWhenSet.Contains(id) && IsUnset(property.Value);
    }

    private static bool IsNamedPropertyKept(EmailDocument document, MapiNamedProperty name, object? value) {
        if (document.OutlookItemKind == OutlookItemKind.Appointment && IcsCalendarCodec.IsOnlineMeetingLink(document, name, value)) return true;
        if (name.Name is string text) {
            // The language is written as a header. Others are lost only when the retained headers no longer have them.
            if (name.PropertySet == MapiPropertySets.InternetHeaders) {
                return text.Equals("acceptlanguage", StringComparison.OrdinalIgnoreCase) && value is string ||
                    document.Headers.Any(header => header.Name.Equals(text, StringComparison.OrdinalIgnoreCase));
            }
            return name.PropertySet == MapiPropertySets.PublicStrings && text.Equals("Keywords", StringComparison.OrdinalIgnoreCase) ||
                name.PropertySet == MapiPropertySets.Common && text == "InTransitMessageCorrelator" ||
                name.PropertySet == MapiPropertySets.Appointment && text == "ResponseModeInternal" && IsUnset(value);
        }
        uint id = name.LocalId.GetValueOrDefault();
        if (document.OutlookItemKind == OutlookItemKind.Appointment && document.Appointment is { IsAllDay: true } allDay && value is DateTimeOffset time) {
            // The calendar part holds the dates of an all-day item, which read back as midnight in another time zone.
            if (MapiKnownProperties.PidLid.AppointmentStartWhole.Name!.Equals(name) || MapiKnownProperties.PidLid.CommonStart.Name!.Equals(name)) return time == allDay.Start;
            if (MapiKnownProperties.PidLid.AppointmentEndWhole.Name!.Equals(name) || MapiKnownProperties.PidLid.CommonEnd.Name!.Equals(name)) return time == allDay.End;
        }
        if (name.PropertySet == MapiPropertySets.Common) {
            return CommonStoredCopy.Contains(id) || CommonLostWhenSet.Contains(id) && IsUnset(value);
        }
        if (name.PropertySet == MapiPropertySets.Address && document.OutlookItemKind == OutlookItemKind.Contact) {
            return ContactDerived.Contains(id) || ContactLostWhenSet.Contains(id) && IsUnset(value);
        }
        if (name.PropertySet == MapiPropertySets.Appointment && document.OutlookItemKind == OutlookItemKind.Appointment) {
            return AppointmentDerived.Contains(id) || AppointmentLostWhenSet.Contains(id) && IsUnset(value) ||
                id == IntendedBusyStatus && value is -1 ||
                // MS-OXOCAL 2.2.1.39 and 2.2.1.41: the zone of a series. It says nothing more about a single item, whose start and end are written.
                id is SeriesTimeZone or SeriesTimeZoneDefinition && document.Appointment is { Recurrence: null, RecurrenceState: null };
        }
        return name.PropertySet == MapiPropertySets.Task && IsUnset(value) && (TaskLostWhenSet.Contains(id) ||
            document.OutlookItemKind == OutlookItemKind.Task && TaskItemLostWhenSet.Contains(id));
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
