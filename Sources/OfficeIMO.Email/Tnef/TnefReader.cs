using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal static class TnefReader {
    private static readonly Guid IidMessage = new Guid("00020307-0000-0000-C000-000000000046");
    private static readonly Guid IidStorage = new Guid("0000000B-0000-0000-C000-000000000046");

    internal static EmailDocument Read(byte[] data, EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, EmailProcessingBudget? budget = null, bool ownsData = false) {
        var state = new MsgParserState(options, diagnostics, cancellationToken, budget);
        return ReadMessage(data, state, 0, "tnef", ownsData);
    }

    internal static EmailDocument Read(byte[] data, MsgParserState state, int nestedDepth, string location) {
        return ReadMessage(data, state, nestedDepth, location, ownsData: false);
    }

    /// <summary>Reads one message. When nothing else can change <paramref name="data"/>, <paramref name="ownsData"/> lets the
    /// document refer to it instead of copying each attribute.</summary>
    private static EmailDocument ReadMessage(byte[] data, MsgParserState state, int nestedDepth, string location, bool ownsData) {
        state.ThrowIfCancellationRequested();
        var document = new EmailDocument { Format = EmailFileFormat.Tnef, OutlookItemKind = OutlookItemKind.Message };
        if (data.Length < 6 || EmailBinary.ReadUInt32(data, 0) != TnefConstants.Signature) {
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_SIGNATURE_INVALID",
                "The TNEF signature is missing or invalid.", OfficeDiagnosticSeverity.Error, location));
            return document;
        }
        ushort key = EmailBinary.ReadUInt16(data, 4);
        if (key == 0) {
            state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_KEY_INVALID",
                "The TNEF attachment key is zero.", OfficeDiagnosticSeverity.Warning, location));
        }

        List<ParsedAttribute> attributes = ParseAttributes(data, state, location, ownsData);
        int codePage = ReadCodePage(attributes);
        document.OutlookCodePage = codePage;
        EmailAttachment? currentAttachment = null;
        string? subject = null;
        string? body = null;
        string? messageClass = null;
        string? messageId = null;
        DateTimeOffset? date = null;
        DateTimeOffset? received = null;

        foreach (ParsedAttribute attribute in attributes) {
            state.ThrowIfCancellationRequested();
            var rawAttribute = new TnefAttribute(attribute.Level, attribute.Tag, attribute.Data, attribute.ChecksumIsValid);
            if (attribute.Level == TnefAttributeLevel.Message) {
                document.TnefAttributeList.Add(rawAttribute);
                switch (attribute.Tag) {
                    case TnefConstants.Subject: subject = DecodeString(attribute.ReadBytes(), codePage, state, location); break;
                    case TnefConstants.Body: body = DecodeString(attribute.ReadBytes(), codePage, state, location); break;
                    case TnefConstants.MessageClass: messageClass = DecodeString(attribute.ReadBytes(), codePage, state, location); break;
                    case TnefConstants.MessageId: messageId = DecodeString(attribute.ReadBytes(), codePage, state, location); break;
                    case TnefConstants.DateSent:
                        date = DecodeDate(attribute.ReadBytes(), state.Diagnostics, string.Concat(location, "/attDateSent"));
                        break;
                    case TnefConstants.DateReceived:
                        received = DecodeDate(attribute.ReadBytes(), state.Diagnostics, string.Concat(location, "/attDateRecd"));
                        break;
                    case TnefConstants.MessageProperties:
                        AddProperties(document.MapiPropertyList,
                            TnefMapiCodec.ReadProperties(attribute.Data, codePage, state, string.Concat(location, "/mapi")));
                        break;
                    case TnefConstants.RecipientTable:
                        AddRecipients(document, TnefMapiCodec.ReadRecipientTable(attribute.Data, codePage, state,
                            string.Concat(location, "/recipients")));
                        break;
                }
            } else {
                if (attribute.Tag == TnefConstants.AttachRendData || currentAttachment == null) {
                    currentAttachment = new EmailAttachment();
                    document.AttachmentList.Add(currentAttachment);
                    if (attribute.Tag != TnefConstants.AttachRendData) {
                        state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_ATTACHMENT_BOUNDARY_MISSING",
                            "An attachment attribute appeared before attAttachRendData.", OfficeDiagnosticSeverity.Warning, location));
                    }
                }
                currentAttachment.TnefAttributeList.Add(rawAttribute);
                ApplyAttachmentAttribute(currentAttachment, attribute, codePage, state, location);
            }
        }

        MsgProjection.Apply(document, state, location, MapiStringEncodingContext.FromCodePage(codePage));
        MsgProjection.ApplyTransportHeaderRecipients(document, state, location);
        document.Format = EmailFileFormat.Tnef;
        document.Subject = subject ?? document.Subject;
        document.Body.Text = body ?? document.Body.Text;
        document.MessageClass = messageClass ?? document.MessageClass;
        document.OutlookItemKind = MsgProjection.Classify(document.MessageClass);
        MsgProjection.ApplyTyped(document);
        IcsCalendarCodec.ResolveSenders(document);
        IcsCalendarCodec.RememberMeeting(document);
        document.MessageId = string.IsNullOrWhiteSpace(messageId) ? document.MessageId : messageId!.Trim().Trim('<', '>');
        document.Date = date ?? document.Date;
        document.ReceivedDate = received ?? document.ReceivedDate;

        foreach (EmailAttachment attachment in document.Attachments) {
            state.ThrowIfCancellationRequested();
            ProjectAttachment(attachment, data, state, nestedDepth, location);
        }
        MsgProjection.ApplyAttachmentSemantics(document);
        EmailProtectionProjection.Apply(document, state.Diagnostics, location);
        return document;
    }

    private static List<ParsedAttribute> ParseAttributes(byte[] data, MsgParserState state, string location,
        bool ownsData) {
        var result = new List<ParsedAttribute>();
        int offset = 6;
        long completedAttachmentBytes = 0;
        long currentAttachmentBytes = 0;
        long pendingDecodedPropertyBytes = 0;
        while (offset < data.Length) {
            state.CountTnefAttribute();
            if (offset + 9 > data.Length) {
                bool trailingGarbage = result.Count > 0 && data[offset] != 1 && data[offset] != 2;
                state.Diagnostics.Add(new EmailDiagnostic(
                    trailingGarbage ? "EMAIL_TNEF_TRAILING_DATA_IGNORED" : "EMAIL_TNEF_ATTRIBUTE_TRUNCATED",
                    trailingGarbage
                        ? "Trailing data after the final complete TNEF attribute was ignored."
                        : "A TNEF attribute header is truncated.",
                    trailingGarbage ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error, location));
                break;
            }
            byte rawLevel = data[offset++];
            uint tag = EmailBinary.ReadUInt32(data, offset);
            offset += 4;
            uint rawLength = EmailBinary.ReadUInt32(data, offset);
            offset += 4;
            if (rawLength > int.MaxValue || offset > data.Length - (int)rawLength - 2) {
                bool trailingGarbage = result.Count > 0 && rawLevel != 1 && rawLevel != 2;
                state.Diagnostics.Add(new EmailDiagnostic(
                    trailingGarbage ? "EMAIL_TNEF_TRAILING_DATA_IGNORED" : "EMAIL_TNEF_ATTRIBUTE_LENGTH_INVALID",
                    trailingGarbage
                        ? "Trailing data after the final complete TNEF attribute was ignored."
                        : "A TNEF attribute length exceeds the remaining input.",
                    trailingGarbage ? OfficeDiagnosticSeverity.Warning : OfficeDiagnosticSeverity.Error, location));
                break;
            }
            long attachmentMapiPayloadLength = 0;
            if (tag == TnefConstants.MessageProperties || tag == TnefConstants.RecipientTable ||
                tag == TnefConstants.AttachmentProperties) {
                if (!TnefMapiCodec.TryPreflightProperties(
                    data, offset, (int)rawLength, state, tag == TnefConstants.RecipientTable,
                    out long decodedPropertyBytes, out attachmentMapiPayloadLength)) {
                    state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_MAPI_PREFLIGHT_INVALID",
                        string.Concat("TNEF MAPI attribute 0x", tag.ToString("X8", CultureInfo.InvariantCulture),
                            " is malformed and was rejected before buffering."),
                        OfficeDiagnosticSeverity.Error, location));
                    break;
                }
                pendingDecodedPropertyBytes = checked(pendingDecodedPropertyBytes + decodedPropertyBytes);
                state.EnsureDecodedPropertyBytesWithinLimits(pendingDecodedPropertyBytes);
            }
            if (rawLevel == (byte)TnefAttributeLevel.Attachment) {
                if (tag == TnefConstants.AttachRendData) {
                    completedAttachmentBytes = checked(completedAttachmentBytes + currentAttachmentBytes);
                    currentAttachmentBytes = 0;
                }
                long candidateLength = tag == TnefConstants.AttachData
                    ? rawLength
                    : tag == TnefConstants.AttachmentProperties
                        ? attachmentMapiPayloadLength
                        : 0;
                if (candidateLength > currentAttachmentBytes) {
                    currentAttachmentBytes = candidateLength;
                    state.EnsureAttachmentBytesWithinLimits(currentAttachmentBytes, completedAttachmentBytes);
                }
            }
            ArraySegment<byte> bytes = ownsData ? new ArraySegment<byte>(data, offset, (int)rawLength)
                : new ArraySegment<byte>(EmailBinary.Slice(data, offset, (int)rawLength));
            offset += (int)rawLength;
            ushort storedChecksum = EmailBinary.ReadUInt16(data, offset);
            offset += 2;
            ushort actualChecksum = CalculateChecksum(bytes);
            bool validChecksum = storedChecksum == actualChecksum;
            if (!validChecksum) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_CHECKSUM_MISMATCH",
                    string.Concat("Attribute 0x", tag.ToString("X8", CultureInfo.InvariantCulture), " has an invalid checksum."),
                    OfficeDiagnosticSeverity.Warning, location));
            }
            TnefAttributeLevel level = rawLevel == 2 ? TnefAttributeLevel.Attachment : TnefAttributeLevel.Message;
            if (rawLevel != 1 && rawLevel != 2) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_LEVEL_UNKNOWN",
                    string.Concat("Unknown TNEF attribute level ", rawLevel.ToString(CultureInfo.InvariantCulture), " was treated as message-level."),
                    OfficeDiagnosticSeverity.Warning, location));
            }
            result.Add(new ParsedAttribute(level, tag, bytes, validChecksum));
        }
        return result;
    }

    private static void ApplyAttachmentAttribute(EmailAttachment attachment, ParsedAttribute attribute, int codePage,
        MsgParserState state, string location) {
        switch (attribute.Tag) {
            case TnefConstants.AttachRendData:
                byte[] rendition = attribute.ReadBytes();
                if (rendition.Length >= 12) {
                    ushort type = EmailBinary.ReadUInt16(rendition, 0);
                    attachment.MapiAttachMethod = type == 2 ? 6 : 1;
                    attachment.RenderingPosition = EmailBinary.ReadInt32(rendition, 2);
                    attachment.IsInline = attachment.RenderingPosition >= 0;
                } else {
                    state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_ATTACHMENT_RENDITION_INCOMPLETE",
                        "The incomplete TNEF attachment rendition could not be decoded.",
                        OfficeDiagnosticSeverity.Warning, string.Concat(location, "/attAttachRendData"),
                        OfficeConversionLossKind.Omission));
                }
                break;
            case TnefConstants.AttachTitle:
            case TnefConstants.AttachTransportFilename:
                attachment.FileName = DecodeString(attribute.ReadBytes(), codePage, state, location);
                break;
            case TnefConstants.AttachData:
                attachment.Length = attribute.Data.Count;
                attachment.Content = state.Options.IncludeAttachmentContent
                    ? EmailBinary.Slice(attribute.Data.Array!, attribute.Data.Offset, attribute.Data.Count) : null;
                break;
            case TnefConstants.AttachmentProperties:
                AddProperties(attachment.MapiPropertyList,
                    TnefMapiCodec.ReadProperties(attribute.Data, codePage, state, string.Concat(location, "/attachment-mapi")));
                break;
        }
    }

    private static void ProjectAttachment(EmailAttachment attachment, byte[] source, MsgParserState state,
        int nestedDepth, string location) {
        MapiPropertyBag mapi = attachment.Mapi;
        attachment.FileName = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachLongFilename) ??
            mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachFilename) ?? attachment.FileName;
        attachment.ContentType = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachMimeTag) ?? attachment.ContentType;
        attachment.ContentId = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentId)?.Trim().Trim('<', '>') ??
            attachment.ContentId;
        attachment.ContentLocation = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentLocation) ??
            attachment.ContentLocation;
        attachment.IsHidden = mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachmentHidden) ?? attachment.IsHidden;
        attachment.IsContactPhoto = mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachmentContactPhoto) ??
            attachment.IsContactPhoto;
        attachment.RenderingPosition = mapi.GetNullableValue(MapiKnownProperties.PidTag.RenderingPosition) ??
            attachment.RenderingPosition;
        attachment.CreatedDate = mapi.GetNullableValue(MapiKnownProperties.PidTag.CreationTime) ?? attachment.CreatedDate;
        attachment.ModifiedDate = mapi.GetNullableValue(MapiKnownProperties.PidTag.LastModificationTime) ??
            attachment.ModifiedDate;
        attachment.LinkedPath = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachLongPathname) ?? attachment.LinkedPath;
        attachment.IsInline = attachment.IsInline || !string.IsNullOrWhiteSpace(attachment.ContentId) ||
            ((mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachFlags) ?? 0) & 0x00000004) != 0;
        int method = mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachMethod) ?? attachment.MapiAttachMethod ?? 1;
        attachment.MapiAttachMethod = method;
        MapiProperty? dataProperty = mapi.Find(MapiKnownProperties.PidTag.AttachData);
        byte[]? objectBytes = dataProperty?.Value as byte[];
        if (method == 5 && objectBytes != null && objectBytes.Length >= 20 && new Guid(EmailBinary.Slice(objectBytes, 0, 16)) == IidMessage) {
            int nestedLength = objectBytes.Length - 16;
            attachment.Length = nestedLength;
            state.CountAttachment(nestedLength);
            if (!state.Options.IncludeEmbeddedMessages) {
                if (state.Options.IncludeAttachmentContent) attachment.Content = (byte[])objectBytes.Clone();
            } else {
                byte[] nested = EmailBinary.Slice(objectBytes, 16, nestedLength);
                if (nestedDepth < state.Options.MaxNestedMessageDepth && nested.Length >= 4 && EmailBinary.ReadUInt32(nested, 0) == TnefConstants.Signature) {
                    attachment.EmbeddedDocument = ReadMessage(nested, state, nestedDepth + 1, string.Concat(location, "/embedded"),
                        ownsData: true);
                } else {
                    if (state.Options.IncludeAttachmentContent) attachment.Content = (byte[])objectBytes.Clone();
                    bool depthLimited = nestedDepth >= state.Options.MaxNestedMessageDepth;
                    state.Diagnostics.Add(new EmailDiagnostic(
                        depthLimited ? "EMAIL_TNEF_NESTED_MESSAGE_LIMIT" : "EMAIL_TNEF_EMBEDDED_MESSAGE_INVALID",
                        depthLimited
                            ? "The embedded TNEF message was retained as opaque content but not projected because the nested-message limit was reached."
                            : "The embedded TNEF message was retained as opaque content but could not be projected.",
                        OfficeDiagnosticSeverity.Warning, location));
                }
            }
        } else if (method == 6 && objectBytes != null && objectBytes.Length > 16 && new Guid(EmailBinary.Slice(objectBytes, 0, 16)) == IidStorage) {
            int compoundLength = objectBytes.Length - 16;
            state.EnsureAttachmentBytesWithinLimits(compoundLength);
            byte[] compoundBytes = EmailBinary.Slice(objectBytes, 16, compoundLength);
            OfficeCompoundFile? compound;
            string? compoundError;
            bool compoundRead;
            try {
                compoundRead = OfficeCompoundFileReader.TryRead(compoundBytes,
                    EmailCompoundReadPolicy.CreateForAttachment(state.Options, state.TotalAttachmentBytes),
                    out compound, out compoundError);
            } catch (OfficeCompoundStreamLimitExceededException exception) {
                throw EmailLimit.Exceeded(
                    exception.LimitName, exception.ActualValue, exception.MaximumValue);
            }
            if (compoundRead && compound != null) {
                foreach (KeyValuePair<string, byte[]> stream in compound.Streams) {
                    state.ThrowIfCancellationRequested();
                    if (state.Options.IncludeAttachmentContent) {
                        attachment.StructuredStorageStreams[stream.Key] = stream.Value;
                    }
                }
                attachment.Length = compoundBytes.LongLength;
                if (state.Options.IncludeAttachmentContent) attachment.Content = compoundBytes;
                state.CountAttachment(compoundBytes.LongLength);
            } else {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_COMPOUND_ATTACHMENT_INVALID",
                    compoundError ?? "The TNEF compound attachment could not be read.",
                    OfficeDiagnosticSeverity.Warning, location));
                attachment.Length = compoundBytes.LongLength;
                state.CountAttachment(compoundBytes.LongLength);
                attachment.Content = state.Options.IncludeAttachmentContent ? compoundBytes : null;
            }
        } else {
            byte[]? mapiContent = dataProperty?.Value as byte[];
            long mapiLength = mapiContent?.LongLength ?? dataProperty?.RawData?.LongLength ?? 0;
            if (mapiContent != null) {
                attachment.Length = mapiLength;
                if (state.Options.IncludeAttachmentContent) {
                    attachment.Content = (byte[])mapiContent.Clone();
                }
            } else if (mapiLength > 0) {
                attachment.Length = mapiLength;
            }
            state.CountAttachment(mapiLength > 0 ? mapiLength : attachment.Content?.LongLength ?? attachment.Length);
        }

        if (!state.Options.IncludeAttachmentContent && dataProperty != null) {
            dataProperty.Value = null;
            dataProperty.RawData = null;
        }
    }

    private static void AddRecipients(EmailDocument document, IEnumerable<List<MapiProperty>> rows) {
        foreach (List<MapiProperty> properties in rows) {
            EmailAddress? address = MsgAddressProjection.ReadAddress(
                properties, MapiKnownProperties.PidTag.DisplayName, MapiKnownProperties.PidTag.SmtpAddress,
                MapiKnownProperties.PidTag.EmailAddress, MapiKnownProperties.PidTag.AddressType,
                MapiKnownProperties.PidTag.OriginatorEmailAddress);
            var mapi = new MapiPropertyBag(properties);
            var recipient = new EmailRecipient(
                MsgAddressProjection.ReadRecipientKind(properties),
                address ?? new EmailAddress(null)) {
                MapiRowId = mapi.GetNullableValue(MapiKnownProperties.PidTag.RowId),
                MapiObjectType = mapi.GetNullableValue(MapiKnownProperties.PidTag.ObjectType),
                MapiDisplayType = mapi.GetNullableValue(MapiKnownProperties.PidTag.DisplayType),
                MapiDisplayTypeEx = mapi.GetNullableValue(MapiKnownProperties.PidTag.DisplayTypeEx)
            };
            foreach (MapiProperty property in properties) recipient.MapiProperties.Add(property);
            document.RecipientList.Add(recipient);
        }
    }

    private static void AddProperties(IList<MapiProperty> target, IEnumerable<MapiProperty> source) {
        foreach (MapiProperty property in source) target.Add(property);
    }

    private static int ReadCodePage(IEnumerable<ParsedAttribute> attributes) {
        ParsedAttribute? attribute = attributes.FirstOrDefault(item => item.Tag == TnefConstants.OemCodePage);
        return attribute != null && attribute.Data.Count >= 4 ? EmailBinary.ReadInt32(attribute.ReadBytes(), 0) : 1252;
    }

    private static string DecodeString(byte[] bytes, int codePage, MsgParserState state, string location) {
        return MimeTextCodec.DecodeText(bytes, codePage, state.Diagnostics, location).TrimEnd('\0');
    }

    internal static bool TryReadDate(byte[] bytes, out DateTimeOffset date) {
        DateTimeOffset? value = DecodeDate(bytes, new List<EmailDiagnostic>(), "tnef");
        date = value.GetValueOrDefault();
        return value.HasValue;
    }

    private static DateTimeOffset? DecodeDate(byte[] bytes, IList<EmailDiagnostic> diagnostics, string location) {
        string problem = "The TNEF date record is shorter than 14 bytes.";
        if (bytes.Length >= 14) {
            try {
                return new DateTimeOffset(EmailBinary.ReadUInt16(bytes, 0), EmailBinary.ReadUInt16(bytes, 2),
                    EmailBinary.ReadUInt16(bytes, 4), EmailBinary.ReadUInt16(bytes, 6), EmailBinary.ReadUInt16(bytes, 8),
                    EmailBinary.ReadUInt16(bytes, 10), TimeSpan.Zero);
            } catch (ArgumentOutOfRangeException ex) {
                problem = ex.Message;
            }
        }
        diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_DATE_INVALID", problem,
            OfficeDiagnosticSeverity.Warning, location, OfficeConversionLossKind.Omission));
        return null;
    }

    private static ushort CalculateChecksum(ArraySegment<byte> bytes) {
        uint checksum = 0;
        byte[] data = bytes.Array!;
        int end = bytes.Offset + bytes.Count;
        for (int index = bytes.Offset; index < end; index++) checksum += data[index];
        return unchecked((ushort)checksum);
    }

    private sealed class ParsedAttribute {
        internal ParsedAttribute(TnefAttributeLevel level, uint tag, ArraySegment<byte> data, bool checksumIsValid) {
            Level = level; Tag = tag; Data = data; ChecksumIsValid = checksumIsValid;
        }
        internal TnefAttributeLevel Level { get; }
        internal uint Tag { get; }
        internal ArraySegment<byte> Data { get; }
        /// <summary>The bytes as an array that is only read.</summary>
        internal byte[] ReadBytes() => Data.Count == Data.Array!.Length ? Data.Array : EmailBinary.Slice(Data.Array, Data.Offset, Data.Count);
        internal bool ChecksumIsValid { get; }
    }
}
