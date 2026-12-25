using OfficeIMO.Email;
using System.Security.Cryptography;

namespace OfficeIMO.Email.Store;

internal sealed partial class PstStoreWriterCore {
    private PstWriterTableLayout? _recipientLayout;
    private HashSet<uint> _recipientLayoutTags = new HashSet<uint>();

    private WrittenMessage WriteMessage(EmailDocument document, uint messageNid,
        int depth, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.MaxNestedMessageDepth) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.EmailStore, "MaxNestedMessageDepth", _options.MaxNestedMessageDepth, message: "The embedded-message depth exceeds the configured PST limit.");
        }

        var emailDiagnostics = new List<EmailDiagnostic>();
        bool trailerRepresented = PstMailboxMetadata.IsAppleMailTrailerRepresented(document);
        emailDiagnostics.AddRange(EmailConversionAnalyzer.AnalyzeArchiveMetadata(document, trailerRepresented));
        emailDiagnostics.AddRange(EmailConversionAnalyzer.AnalyzeUndecodedContent(document, writesMime: false,
            OfficeLossPolicy.Report));
        // In a store report every warning stands for a loss, so a note about a value that is kept becomes information.
        emailDiagnostics.AddRange(EmailConversionAnalyzer.AnalyzeOutlookProjection(document, OfficeLossPolicy.Report).Select(diagnostic =>
            diagnostic.Severity == OfficeDiagnosticSeverity.Warning && diagnostic.LossKind == OfficeConversionLossKind.None
                ? new EmailDiagnostic(diagnostic.Code, diagnostic.Message, OfficeDiagnosticSeverity.Information, diagnostic.Location) : diagnostic));
        PstMailboxMetadata.ReportLostFlags(document, emailDiagnostics);
        PstMailboxMetadata.ReportBookkeeping(document, emailDiagnostics);
        MsgPropertyBuilder messageBuilder = MsgWriter.CreateMessageProperties(
            document, emailDiagnostics, string.Concat("message/", FormatId(messageNid)),
            new EmailSaveOptions {
                LossPolicy = OfficeLossPolicy.Report,
                MaxNestedMessageDepth = _options.MaxNestedMessageDepth,
                MaxOutputBytes = uint.MaxValue
            });
        PstMailboxMetadata.AddMessageState(messageBuilder, document);
        // PidTagMessageSize is calculated from the serialized PC and all of its
        // recursively referenced subnode data after those objects are written.
        messageBuilder.Set(MapiKnownProperties.PidTag.MessageSize, 0);
        // Outlook expects both times on every stored message. The reader takes 1970 as "no date".
        messageBuilder.SetDefault(MapiKnownProperties.PidTag.CreationTime, DateTimeOffset.FromUnixTimeSeconds(0));
        messageBuilder.SetDefault(MapiKnownProperties.PidTag.LastModificationTime, DateTimeOffset.FromUnixTimeSeconds(0));
        messageBuilder.Set(MapiKnownProperties.PidTag.MessageStatus,
            document.MapiProperties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageStatus) ?? 0);
        messageBuilder.Set(MapiKnownProperties.PidTag.SearchKey,
            document.MapiProperties.GetMapiValueOrDefault(MapiKnownProperties.PidTag.SearchKey) ??
                CreateObjectKey(messageNid));
        messageBuilder.Set(MapiKnownProperties.PidTag.DisplayTo,
            PstWriterProjection.JoinDisplayRecipients(document, EmailRecipientKind.To));
        messageBuilder.Set(MapiKnownProperties.PidTag.DisplayCc,
            PstWriterProjection.JoinDisplayRecipients(document, EmailRecipientKind.Cc));
        messageBuilder.Set(MapiKnownProperties.PidTag.DisplayBcc,
            PstWriterProjection.JoinDisplayRecipients(document, EmailRecipientKind.Bcc));
        // PST-required defaults are added after the shared MSG projection, so restore
        // the public patch as the final preservation authority before serialization.
        document.MapiWritePatch.Apply(messageBuilder);
        // MessageSize is structural PST evidence and is always regenerated from the
        // final serialized PC/subnode graph, even when a preservation patch removes it.
        messageBuilder.Set(MapiKnownProperties.PidTag.MessageSize, 0);
        TranslateDiagnostics(emailDiagnostics);

        IReadOnlyList<MapiProperty> messageProperties =
            _namedProperties.Map(messageBuilder.Properties, Report,
                string.Concat("message/", FormatId(messageNid)));
        int codePage = ResolveCodePage(document);
        var messageSubnodes = new List<PstWriterSubnode>();

        EmailRecipient[] recipients = document.Recipients
            .Where(item => item.Kind != EmailRecipientKind.ReplyTo).ToArray();
        var recipientRows = new List<PstWriterTableRow>(recipients.Length);
        for (int index = 0; index < recipients.Length; index++) {
            EmailRecipient recipient = recipients[index];
            MsgPropertyBuilder recipientBuilder = MsgWriter.CreateRecipientProperties(recipient, index);
            recipientBuilder.Set(MapiKnownProperties.PidTag.RecordKey,
                recipient.MapiProperties.GetMapiValueOrDefault(MapiKnownProperties.PidTag.RecordKey) ??
                    CreateObjectKey(checked((uint)index + 1)));
            PstWriterProjection.AddRecipientDefaults(recipientBuilder, recipient);
            recipientRows.Add(new PstWriterTableRow(checked((uint)index + 1),
                _namedProperties.Map(recipientBuilder.Properties, Report,
                    string.Concat("message/", FormatId(messageNid), "/recipient/",
                        index.ToString(CultureInfo.InvariantCulture)))));
        }
        messageSubnodes.Add(WriteRecipientTable(messageNid, recipientRows, codePage));

        EmailAttachment[] attachments = document.Attachments
            .Where(item => !item.IsProjectedSemanticContent).ToArray();
        var attachmentRows = new List<PstWriterTableRow>(attachments.Length);
        for (int index = 0; index < attachments.Length; index++) {
            cancellationToken.ThrowIfCancellationRequested();
            uint attachmentNid = checked(((uint)(index + 0x10) << 5) | 0x05U);
            WrittenAttachment written = WriteAttachment(attachments[index], attachmentNid,
                codePage, depth, cancellationToken);
            messageSubnodes.Add(new PstWriterSubnode(attachmentNid, written.Context));
            attachmentRows.Add(new PstWriterTableRow(attachmentNid,
                SelectTableProperties(written.TableProperties, AttachmentColumns)));
        }
        return WriteMessageContext(messageNid, messageProperties, codePage,
            attachmentRows, messageSubnodes);
    }

    private WrittenMessage WriteMessageContext(uint messageNid, IReadOnlyList<MapiProperty> messageProperties,
        int codePage, List<PstWriterTableRow> attachmentRows,
        List<PstWriterSubnode> messageSubnodes) {
        if (attachmentRows.Count > 0) {
            PstWriterContextResult attachmentTable = PstTableContextWriter.Write(_file,
                attachmentRows, codePage, AttachmentColumns, Report,
                string.Concat("message/", FormatId(messageNid), "/attachments"));
            messageSubnodes.Add(new PstWriterSubnode(0x671, attachmentTable));
        }

        PstWriterContextResult context = PstPropertyContextWriter.WriteWithCalculatedSize(_file,
            messageProperties, codePage, messageSubnodes, null, null,
            Report, string.Concat("message/", FormatId(messageNid)),
            MapiKnownProperties.PidTag.MessageSize);
        ushort messageSizeId = MapiKnownProperties.PidTag.MessageSize.GetStandardPropertyId();
        ushort conversationIdId = MapiKnownProperties.PidTag.ConversationId.GetStandardPropertyId();
        var tableProperties = new List<MapiProperty>();
        foreach (MapiProperty property in messageProperties) {
            // The size and conversation of the row are the ones calculated here.
            if (property.PropertyId != messageSizeId && property.PropertyId != conversationIdId &&
                (ContentsColumns.Requires(property.PropertyId) || AssociatedColumns.Requires(property.PropertyId))) {
                tableProperties.Add(property);
            }
        }
        tableProperties.Add(Property(MapiKnownProperties.PidTag.MessageSize,
            checked((int)Math.Min(context.SerializedDataLength, int.MaxValue))));
        tableProperties.Add(Property(0x0E30, MapiPropertyType.Binary,
            CreateReplicaId(messageNid)));
        tableProperties.Add(Property(MapiKnownProperties.PidTag.ReplChangenum,
            checked((long)messageNid)));
        tableProperties.Add(Property(MapiKnownProperties.PidTag.ReplVersionHistory,
            CreateReplVersionHistory()));
        tableProperties.Add(Property(MapiKnownProperties.PidTag.ReplFlags, 0));
        tableProperties.Add(Property(MapiKnownProperties.PidTag.LtpRowVer, 1));
        byte[]? conversationId = CreateConversationId(messageProperties);
        if (conversationId != null) {
            tableProperties.Add(Property(MapiKnownProperties.PidTag.ConversationId,
                conversationId));
        }
        return new WrittenMessage(context, tableProperties);
    }

    private PstWriterSubnode WriteRecipientTable(uint messageNid, List<PstWriterTableRow> rows, int codePage) {
        string location = string.Concat("message/", FormatId(messageNid), "/recipients");
        PstWriterContextResult table = PstTableContextWriter.Write(_file, rows, codePage,
            GetRecipientColumns(rows, location), Report, location);
        return new PstWriterSubnode(0x692, table);
    }

    private PstWriterTableLayout GetRecipientColumns(IReadOnlyList<PstWriterTableRow> rows, string location) {
        var tags = new HashSet<uint>();
        var added = new List<MapiProperty>();
        bool omitted = false;
        // The table writer supplies LtpRowId and LtpRowVer as its two mandatory columns.
        foreach (PstWriterTableRow row in rows) {
            foreach (MapiProperty property in row.Properties) {
                if (property.PropertyId == MapiKnownProperties.PidTag.LtpRowId.PropertyId ||
                    property.PropertyId == MapiKnownProperties.PidTag.LtpRowVer.PropertyId ||
                    RecipientColumns.HasColumn(property.PropertyTag) || tags.Contains(property.PropertyTag)) continue;
                if (RecipientColumns.RequiredColumns.Count + added.Count == PstTableContextWriter.MaxColumns - 2) {
                    omitted = true;
                    continue;
                }
                tags.Add(property.PropertyTag);
                added.Add(property);
            }
        }
        if (omitted) {
            Report(new EmailStoreDiagnostic("EMAIL_STORE_PST_RECIPIENT_COLUMNS_OMITTED",
                "Some recipient properties exceeded the PST recipient table's 255-column limit.",
                OfficeDiagnosticSeverity.Warning, location, operation: "write",
                byteOffset: null, limitName: null, actualValue: null, maximumValue: null,
                EmailDiagnosticDisposition.Observed, EmailDataLossRisk.Confirmed, suggestedAction: null));
        }
        // Messages of one source add the same properties, so the last layout usually fits the next message.
        if (_recipientLayout == null || !_recipientLayoutTags.SetEquals(tags)) {
            _recipientLayout = new PstWriterTableLayout(RecipientColumns.RequiredColumns.Concat(added)
                .Select(property => new MapiProperty(property.PropertyId, property.PropertyType)).ToArray());
            _recipientLayoutTags = tags;
        }
        return _recipientLayout;
    }

    private WrittenAttachment WriteAttachment(EmailAttachment attachment, uint attachmentNid,
        int codePage, int parentDepth, CancellationToken cancellationToken) {
        var diagnostics = new List<EmailDiagnostic>();
        int method = attachment.MapiAttachMethod ??
            (attachment.EmbeddedDocument != null ? 5 :
                attachment.StructuredStorageStreams.Count > 0 ? 6 : 1);
        bool hasSource = attachment.Content != null || attachment.ContentSource != null ||
            attachment.EmbeddedDocument != null || attachment.StructuredStorageStreams.Count > 0;
        MsgPropertyBuilder builder = MsgWriter.CreateAttachmentProperties(
            attachment, checked((int)(attachmentNid >> 5)), method, diagnostics,
            string.Concat("attachment/0x", attachmentNid.ToString("X8", CultureInfo.InvariantCulture)),
            hasRetainedObjectContent: hasSource, materializedContent: null);
        var subnodes = new List<PstWriterSubnode>();
        var valueReferences = new Dictionary<ushort, PstWriterValueReference>();
        var objectReferences = new Dictionary<ushort, PstWriterObjectReference>();
        long contentLength = Math.Max(0, attachment.Length);

        if (method == 5 && attachment.EmbeddedDocument != null) {
            if (parentDepth >= _options.MaxNestedMessageDepth) {
                Report(new EmailStoreDiagnostic(
                    "EMAIL_STORE_PST_WRITE_EMBEDDED_DEPTH_LIMIT",
                    "An embedded item could not be written because the configured nesting limit was reached.",
                    OfficeDiagnosticSeverity.Error,
                    string.Concat("attachment/0x", attachmentNid.ToString("X8", CultureInfo.InvariantCulture))));
            } else {
                const uint embeddedNid = 0x224;
                WrittenMessage embedded = WriteMessage(attachment.EmbeddedDocument,
                    embeddedNid, parentDepth + 1, cancellationToken);
                contentLength = embedded.Context.SerializedDataLength;
                subnodes.Add(new PstWriterSubnode(embeddedNid, embedded.Context));
                objectReferences[MapiKnownProperties.PidTag.AttachData.GetStandardPropertyId()] =
                    new PstWriterObjectReference(embeddedNid, contentLength);
                builder.Set(MapiKnownProperties.PidTag.AttachData, MapiPropertyType.Object, null);
            }
        } else if (method == 5) {
            Report(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_WRITE_EMBEDDED_CONTENT_UNAVAILABLE",
                "An embedded attachment has no projected embedded item and was retained as metadata only.",
                OfficeDiagnosticSeverity.Error,
                string.Concat("attachment/0x", attachmentNid.ToString("X8", CultureInfo.InvariantCulture))));
        } else if (method == 6) {
            if (TryWriteAttachmentPayload(attachment, out ulong contentBid,
                out contentLength, cancellationToken)) {
                const uint contentNid = 0x29; // OLE object subnodes use NID type 0x09.
                subnodes.Add(new PstWriterSubnode(contentNid, contentBid, serializedDataLength: contentLength));
                objectReferences[MapiKnownProperties.PidTag.AttachData.GetStandardPropertyId()] =
                    new PstWriterObjectReference(contentNid, contentLength);
                builder.Set(MapiKnownProperties.PidTag.AttachData, MapiPropertyType.Object, null);
            } else if (attachment.StructuredStorageStreams.Count > 0) {
                Report(new EmailStoreDiagnostic(
                    "EMAIL_STORE_PST_WRITE_STRUCTURED_STORAGE_OMITTED",
                    "Structured-storage attachment streams require an original compound payload and were retained as metadata only.",
                    OfficeDiagnosticSeverity.Error,
                    string.Concat("attachment/0x", attachmentNid.ToString("X8", CultureInfo.InvariantCulture)),
                    operation: "write",
                    byteOffset: null,
                    limitName: null,
                    actualValue: null,
                    maximumValue: null,
                    disposition: EmailDiagnosticDisposition.Skipped,
                    dataLossRisk: EmailDataLossRisk.Confirmed,
                    suggestedAction: null));
            }
        } else if (TryWriteAttachmentPayload(attachment, out ulong contentBid,
            out contentLength, cancellationToken)) {
            const uint contentNid = 0x3F;
            valueReferences[MapiKnownProperties.PidTag.AttachData.GetStandardPropertyId()] =
                new PstWriterValueReference(contentNid, contentBid, contentLength);
            builder.Set(MapiKnownProperties.PidTag.AttachData, Array.Empty<byte>());
        } else if (attachment.Length > 0) {
            Report(new EmailStoreDiagnostic(
                "EMAIL_STORE_PST_WRITE_ATTACHMENT_CONTENT_UNAVAILABLE",
                "Attachment content was unavailable and only its metadata could be written.",
                OfficeDiagnosticSeverity.Error,
                string.Concat("attachment/0x", attachmentNid.ToString("X8", CultureInfo.InvariantCulture)),
                operation: "write",
                byteOffset: null,
                limitName: null,
                actualValue: null,
                maximumValue: null,
                disposition: EmailDiagnosticDisposition.Skipped,
                dataLossRisk: EmailDataLossRisk.Confirmed,
                suggestedAction: null));
        }
        builder.Set(MapiKnownProperties.PidTag.AttachSize, 0);
        TranslateDiagnostics(diagnostics);
        string location = string.Concat("attachment/0x",
            attachmentNid.ToString("X8", CultureInfo.InvariantCulture));
        IReadOnlyList<MapiProperty> properties = _namedProperties.Map(
            builder.Properties, Report, location);
        return WriteAttachmentContext(properties, codePage, contentLength, subnodes,
            valueReferences, objectReferences, location);
    }

    private WrittenAttachment WriteAttachmentContext(IReadOnlyList<MapiProperty> properties,
        int codePage, long contentLength, List<PstWriterSubnode> subnodes,
        Dictionary<ushort, PstWriterValueReference> valueReferences,
        Dictionary<ushort, PstWriterObjectReference> objectReferences, string location) {
        var finalProperties = new MsgPropertyBuilder(properties);
        finalProperties.Set(MapiKnownProperties.PidTag.AttachSize,
            CalculateAttachmentObjectSize(properties, codePage, contentLength,
                valueReferences, objectReferences));
        properties = finalProperties.Properties;
        PstWriterContextResult context = PstPropertyContextWriter.Write(_file,
            properties, codePage, subnodes, valueReferences, objectReferences,
            Report, location);
        return new WrittenAttachment(context, properties);
    }

    private bool TryWriteAttachmentPayload(EmailAttachment attachment,
        out ulong dataBid, out long length, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (attachment.Content != null) {
            length = attachment.Content.LongLength;
            dataBid = _file.WriteDataTree(attachment.Content);
            return true;
        }
        if (attachment.ContentSource != null) {
            using (Stream stream = attachment.OpenContentStream()) {
                cancellationToken.ThrowIfCancellationRequested();
                dataBid = _file.WriteDataTree(stream, out length);
                return true;
            }
        }
        dataBid = 0;
        length = 0;
        return false;
    }

    private static int CalculateAttachmentObjectSize(IReadOnlyList<MapiProperty> properties,
        int codePage, long contentLength,
        IReadOnlyDictionary<ushort, PstWriterValueReference> valueReferences,
        IReadOnlyDictionary<ushort, PstWriterObjectReference> objectReferences) {
        ushort attachDataId = MapiKnownProperties.PidTag.AttachData.GetStandardPropertyId();
        long total = 0;
        foreach (MapiProperty property in MapiPropertySelection.LastByPropertyId(properties)) {
            long valueSize;
            if (property.PropertyId == attachDataId && valueReferences.ContainsKey(attachDataId)) {
                valueSize = contentLength;
            } else if (property.PropertyId == attachDataId &&
                objectReferences.TryGetValue(attachDataId, out PstWriterObjectReference? reference)) {
                valueSize = reference.Size;
            } else {
                valueSize = PstPropertyValueWriter.GetLogicalValueSize(property, codePage);
            }
            total = checked(total + Math.Max(0, valueSize));
        }
        return checked((int)Math.Min(total, int.MaxValue));
    }

    private void TranslateDiagnostics(IEnumerable<EmailDiagnostic> diagnostics) {
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            Report(new EmailStoreDiagnostic(diagnostic.Code, diagnostic.Message,
                diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                diagnostic.Location, diagnostic.Operation, diagnostic.ByteOffset, diagnostic.LimitName, diagnostic.ActualValue,
                diagnostic.MaximumValue, diagnostic.Disposition,
                diagnostic.LossKind == OfficeConversionLossKind.Omission ? EmailDataLossRisk.Confirmed : diagnostic.DataLossRisk,
                diagnostic.SuggestedAction, diagnostic.IsRetryable));
        }
    }

    private static int ResolveCodePage(EmailDocument document) =>
        document.OutlookCodePage.GetValueOrDefault(65001) > 0
            ? document.OutlookCodePage.GetValueOrDefault(65001)
            : 65001;

    private static byte[]? CreateConversationId(IReadOnlyList<MapiProperty> properties) {
        byte[]? retained = properties.GetMapiValueOrDefault(MapiKnownProperties.PidTag.ConversationId);
        if (retained != null && retained.Length == 16) return (byte[])retained.Clone();
        bool tracking = properties.GetNullableMapiValue(
            MapiKnownProperties.PidTag.ConversationIndexTracking) == true;
        byte[]? conversationIndex = properties.GetMapiValueOrDefault(
            MapiKnownProperties.PidTag.ConversationIndex);
        if (tracking && conversationIndex != null && conversationIndex.Length >= 22 &&
            conversationIndex[0] == 0x01) {
            var fromIndex = new byte[16];
            Buffer.BlockCopy(conversationIndex, 6, fromIndex, 0, fromIndex.Length);
            return fromIndex;
        }
        string? topic = properties.GetMapiValueOrDefault(
            MapiKnownProperties.PidTag.ConversationTopic);
        if (string.IsNullOrEmpty(topic)) return null;
        int terminator = topic!.IndexOf('\0');
        if (terminator >= 0) topic = topic.Substring(0, terminator);
        if (topic.Length == 0) return null;
        string normalized = topic.Length > 255 ? topic.Substring(0, 255) : topic;
        byte[] bytes = Encoding.Unicode.GetBytes(normalized.ToUpperInvariant());
        using (MD5 md5 = MD5.Create()) return md5.ComputeHash(bytes);
    }

    private byte[] CreateObjectKey(uint value) {
        byte[] bytes = _providerUid.ToByteArray();
        PstBinary.WriteUInt32(bytes, 0, PstBinary.UInt32(bytes, 0) ^ value);
        return bytes;
    }

    private readonly struct WrittenAttachment {
        internal WrittenAttachment(PstWriterContextResult context,
            IReadOnlyList<MapiProperty> tableProperties) {
            Context = context;
            TableProperties = tableProperties;
        }
        internal PstWriterContextResult Context { get; }
        internal IReadOnlyList<MapiProperty> TableProperties { get; }
    }
}
