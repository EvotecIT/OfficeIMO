using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed partial class PstStoreReader {
    private EmailLoadOptions? _projectionOptions;
    private long _projectionLimit;

    private EmailStoreItemSummary CreateSummary(IReadOnlyList<MapiProperty> properties, string location) {
        var document = new EmailDocument { Format = EmailFileFormat.Unknown };
        document.MapiPropertyList.AddRange(properties);
        ProjectItem(document, properties, location, includePropertyValues: false);
        int messageStatus = EmailStoreItemContentAvailability.GetMessageStatus(properties) ?? 0;
        return new EmailStoreItemSummary(
            document,
            properties.GetNullableMapiValue(MapiKnownProperties.PidTag.HasAttachments),
            properties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageFlags).HasValue
                ? document.MessageMetadata.IsRead
                : null,
            EmailStoreItemContentAvailability.TryGetHeaderOnly(properties),
            (messageStatus & 0x00001000) != 0,
            (messageStatus & 0x00002000) != 0);
    }

    private EmailStoreItem ReadItem(PstNodeReference node, string folderId, EmailStoreFormat format,
        bool isAssociated, bool isOrphaned, EmailStoreItemReadOptions options,
        EmailStoreItemSummary? summary = null) {
        string id = FormatId(node.Nid);
        string location = string.Concat("item/", id);
        var attachmentBudget = new PstAttachmentAggregateBudget(_options.MaxTotalAttachmentBytes,
            _options.MaxDecodedPropertyBytes, Ndb.StreamLength);
        EmailDocument document = ReadItemDocument(
            node.DataBid, node.SubnodeBid, id, folderId, format, location, nestedDepth: 0, options,
            attachmentBudget);
        return new EmailStoreItem(id, folderId, document, isAssociated, isOrphaned,
            options.Parts, format, summary);
    }

    private EmailDocument ReadItemDocument(ulong dataBid, ulong subnodeBid, string id, string? folderId,
        EmailStoreFormat format, string location, int nestedDepth, EmailStoreItemReadOptions options,
        PstAttachmentAggregateBudget attachmentBudget,
        PstDecodedObjectBudget? decodedObjectBudget = null) {
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes =
            Ndb.ReadSubnodes(subnodeBid, _cancellationToken);
        ISet<ushort>? includedPropertyIds = GetIncludedItemPropertyIds(options);
        long maximumDecodedBytes = ResolveMaximumDecodedBytes(options, decodedObjectBudget);
        IReadOnlyList<MapiProperty> properties = ReadProperties(
            dataBid, subnodeBid, location, subnodes, includedPropertyIds: includedPropertyIds,
            maximumDecodedBytes: maximumDecodedBytes,
            limitName: GetDecodedLimitName(options, decodedObjectBudget));
        decodedObjectBudget?.AddProperties(properties);
        var document = new EmailDocument { Format = EmailFileFormat.Unknown };
        document.Properties["EmailStore:Format"] = format.ToString();
        document.Properties["EmailStore:ItemId"] = id;
        if (folderId != null) document.Properties["EmailStore:FolderId"] = folderId;
        document.MapiPropertyList.AddRange(properties);

        int? messageCodePage = PstPropertyContextReader.TryResolveCodePage(properties);
        if (options.Includes(EmailStoreItemReadParts.Recipients)) {
            ReadItemRecipients(document, subnodes, location, attachmentBudget,
                decodedObjectBudget, messageCodePage);
        }
        if (options.Includes(EmailStoreItemReadParts.AttachmentMetadata)) {
            ReadItemAttachments(document, subnodes, format, location, nestedDepth, options,
                attachmentBudget, decodedObjectBudget, messageCodePage);
        }
        if (options.Parts != EmailStoreItemReadParts.None) {
            ProjectItem(document, properties, location,
                ResolveMaximumDecodedBytes(options, decodedObjectBudget));
            EmailAttachmentPlacement.Apply(document, includedPropertyIds == null || options.Includes(EmailStoreItemReadParts.Bodies) ||
                !document.Attachments.Any(EmailAttachmentPlacement.DependsOnBody)
                ? null : ReadBodyForPlacement(dataBid, subnodeBid, location, subnodes, maximumDecodedBytes));
            if (options.Includes(EmailStoreItemReadParts.Bodies) && document.Body.Text == null) {
                // Outlook stores some items with only HTML or compressed RTF, but exposes a plain body.
                // The rich bodies are charged to the decoded budget with the generated text, so the text gets what they leave.
                long available = ResolveMaximumDecodedBytes(options, decodedObjectBudget);
                if (decodedObjectBudget != null) {
                    available -= ((long)(document.Body.Html?.Length ?? 0) + (document.Body.Rtf?.Length ?? 0)) * sizeof(char);
                }
                int maximumCharacters = (int)Math.Min(int.MaxValue, Math.Max(0, available) / sizeof(char));
                string text = PstHtmlBodyText.FromRichBody(document.Body, maximumCharacters, _cancellationToken);
                if (text.Length != 0) {
                    document.Body.Text = text;
                    IcsCalendarCodec.RememberMeeting(document);
                }
            }
            decodedObjectBudget?.AddProjectedBodies(document);
        }
        return document;
    }

    /// <summary>Reads the body of an item that is read without it, because only the body tells which attachments it shows.</summary>
    private EmailBody? ReadBodyForPlacement(ulong dataBid, ulong subnodeBid, string location,
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes, long maximumDecodedBytes) {
        int reported = _diagnostics.Count;
        try {
            var source = new EmailDocument();
            source.MapiPropertyList.AddRange(ReadProperties(dataBid, subnodeBid, location, subnodes,
                includedPropertyIds: PlacementPropertyIds, maximumDecodedBytes: maximumDecodedBytes));
            ProjectItem(source, source.MapiPropertyList, location, maximumDecodedBytes);
            return source.Body;
        } catch (OfficeLimitExceededException) {
            // A read of the body reports its limit. The caller did not ask for it.
            return null;
        } finally {
            _diagnostics.RemoveRange(reported, _diagnostics.Count - reported);
        }
    }

    private long ResolveMaximumDecodedBytes(
        EmailStoreItemReadOptions options,
        PstDecodedObjectBudget? decodedObjectBudget) {
        long maximum = options.MaxDecodedPropertyBytes ?? _options.MaxDecodedPropertyBytes;
        return decodedObjectBudget == null ? maximum : Math.Min(maximum, decodedObjectBudget.RemainingBytes);
    }

    // Names the option behind ResolveMaximumDecodedBytes: the attachment limit once an embedded item has less than that left.
    private string GetDecodedLimitName(
        EmailStoreItemReadOptions options,
        PstDecodedObjectBudget? decodedObjectBudget) {
        long requested = options.MaxDecodedPropertyBytes ?? _options.MaxDecodedPropertyBytes;
        if (decodedObjectBudget != null && decodedObjectBudget.RemainingBytes < requested) {
            return nameof(EmailStoreReaderOptions.MaxAttachmentBytes);
        }
        return requested == _options.MaxDecodedPropertyBytes
            ? nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes)
            : options.DecodedPropertyLimitName;
    }

    private ISet<ushort>? GetIncludedItemPropertyIds(EmailStoreItemReadOptions options) {
        if (options.Includes(EmailStoreItemReadParts.ExtendedMapiProperties)) return null;
        ISet<ushort> result = options.Includes(EmailStoreItemReadParts.Bodies)
            ? new HashSet<ushort>(BodyPropertyIds)
            : options.Includes(EmailStoreItemReadParts.Metadata)
                ? new HashSet<ushort>(SummaryPropertyIds)
                : new HashSet<ushort>();
        if (_headerItemPropertyId.HasValue) result.Add(_headerItemPropertyId.Value);
        if (_globalObjectIdPropertyId.HasValue) result.Add(_globalObjectIdPropertyId.Value);
        if (_cleanGlobalObjectIdPropertyId.HasValue) result.Add(_cleanGlobalObjectIdPropertyId.Value);
        if (_taskGlobalIdPropertyId.HasValue) result.Add(_taskGlobalIdPropertyId.Value);
        return result;
    }

    private void ReadItemRecipients(EmailDocument document,
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes, string location,
        PstAttachmentAggregateBudget itemBudget,
        PstDecodedObjectBudget? decodedObjectBudget, int? messageCodePage) {
        foreach (PstSubnodeReference recipientTable in subnodes.Values
            .Where(item => item.Type == 0x12).OrderBy(item => item.Nid)) {
            IReadOnlyList<EmailRecipient> recipients;
            try {
                itemBudget.AddTable(Ndb.GetDataTreeLength(recipientTable.DataBid));
                long? maximumRecipientBytes = decodedObjectBudget == null
                    ? null
                    : GetEmbeddedMessageMaximumDecodedBytes(
                        _options.MaxDecodedPropertyBytes,
                        decodedObjectBudget,
                        _options.MaxAttachmentBytes);
                recipients = ReadRecipients(
                    recipientTable,
                    location,
                    maximumRecipientBytes,
                    messageCodePage,
                    maximumRecipientBytes < _options.MaxDecodedPropertyBytes
                        ? nameof(EmailStoreReaderOptions.MaxAttachmentBytes)
                        : nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes));
            } catch (OfficeLimitExceededException limitException) when (limitException.Owner == OfficeLimitOwners.EmailStore) {
                throw;
            } catch (InvalidDataException exception) {
                _diagnostics.Add(EmailDiagnostic.ForStore(
                    "EMAIL_STORE_PST_RECIPIENT_TABLE",
                    exception.Message,
                    OfficeDiagnosticSeverity.Error,
                    GetRecipientLocation(location, recipientTable)));
                continue;
            }
            itemBudget.AddStructures(recipients.Count);
            foreach (EmailRecipient recipient in recipients) {
                itemBudget.AddMetadata(recipient.MapiProperties);
                decodedObjectBudget?.AddProperties(recipient.MapiProperties);
                document.RecipientList.Add(recipient);
            }
        }
    }

    private void ReadItemAttachments(EmailDocument document,
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes, EmailStoreFormat format,
        string location, int nestedDepth, EmailStoreItemReadOptions readOptions,
        PstAttachmentAggregateBudget attachmentBudget,
        PstDecodedObjectBudget? decodedObjectBudget, int? messageCodePage) {
        int attachmentCount = 0;
        foreach (PstSubnodeReference attachmentNode in subnodes.Values
            .Where(item => item.Type == 0x05).OrderBy(item => item.Nid)) {
            attachmentCount++;
            if (attachmentCount > _options.MaxAttachments) {
                throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachments),
                    attachmentCount, _options.MaxAttachments);
            }

            string attachmentLocation = string.Concat(location, "/attachment/", FormatId(attachmentNode.Nid));
            IReadOnlyDictionary<uint, PstSubnodeReference> attachmentSubnodes =
                Ndb.ReadSubnodes(attachmentNode.SubnodeBid, _cancellationToken);
            attachmentBudget.AddStructures(attachmentSubnodes.Count);
            var sourceHnids = new Dictionary<ushort, uint>();
            ISet<ushort>? includedPropertyIds = readOptions.Includes(
                EmailStoreItemReadParts.ExtendedMapiProperties)
                ? null
                : _attachmentMetadataPropertyIds;
            long? maximumAttachmentMetadataBytes = decodedObjectBudget == null
                ? null
                : GetEmbeddedMessageMaximumDecodedBytes(
                    decodedObjectBudget.RemainingBytes,
                    decodedObjectBudget,
                    _options.MaxAttachmentBytes);
            string attachmentMetadataLimitName = maximumAttachmentMetadataBytes.HasValue
                ? nameof(EmailStoreReaderOptions.MaxAttachmentBytes)
                : nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes);
            PstHeap heap = CreateHeap(attachmentNode.DataBid, attachmentNode.SubnodeBid,
                attachmentSubnodes, maximumAttachmentMetadataBytes, attachmentMetadataLimitName);
            IReadOnlyList<MapiProperty> attachmentProperties = ReadProperties(
                heap, attachmentLocation, sourceHnids, includedPropertyIds,
                DeferredAttachmentPropertyIds,
                maximumDecodedBytes: maximumAttachmentMetadataBytes,
                fallbackCodePage: messageCodePage,
                limitName: attachmentMetadataLimitName);
            attachmentBudget.AddMetadata(attachmentProperties);
            decodedObjectBudget?.AddProperties(attachmentProperties);
            MapiProperty? attachData = attachmentProperties.GetMapiProperty(
                MapiKnownProperties.PidTag.AttachData);
            long contentLength = 0;
            if (attachData?.PropertyType == MapiPropertyType.Object) {
                if (attachData.RawData != null && attachData.RawData.Length >= 8) {
                    contentLength = EmailBinary.ReadUInt32(attachData.RawData, 4);
                }
            } else if (sourceHnids.TryGetValue(
                MapiKnownProperties.PidTag.AttachData.PropertyId!.Value, out uint lengthHnid)) {
                contentLength = heap.GetHnidLength(lengthHnid, _options.MaxAttachmentBytes);
            }
            EmailAttachment attachment = PstAttachmentProjection.Create(
                attachmentProperties, contentLength);

            if (attachment.MapiAttachMethod == 5 &&
                readOptions.Includes(EmailStoreItemReadParts.EmbeddedItems)) {
                ReserveEmbeddedAttachment(contentLength, attachmentBudget);
            }

            if (readOptions.Includes(EmailStoreItemReadParts.AttachmentContent) &&
                attachment.MapiAttachMethod != 5 &&
                sourceHnids.TryGetValue(MapiKnownProperties.PidTag.AttachData.PropertyId!.Value,
                    out uint contentHnid)) {
                ReadAttachmentContent(attachment, attachmentProperties, heap, contentHnid,
                    contentLength, readOptions.PreferStreamingAttachmentContent,
                    attachmentBudget, decodedObjectBudget);
            }
            if (readOptions.Includes(EmailStoreItemReadParts.EmbeddedItems)) {
                TryReadEmbeddedMessage(attachment, attachmentSubnodes, sourceHnids,
                    format, attachmentLocation, nestedDepth, readOptions,
                    attachmentBudget, decodedObjectBudget);
            }
            document.AttachmentList.Add(attachment);
        }
    }

    private void ReadAttachmentContent(EmailAttachment attachment,
        IReadOnlyList<MapiProperty> properties, PstHeap heap, uint contentHnid,
        long declaredLength, bool preferStreaming,
        PstAttachmentAggregateBudget attachmentBudget,
        PstDecodedObjectBudget? decodedObjectBudget) {
        if (declaredLength > _options.MaxAttachmentBytes) {
            throw EmailStoreLimit.Exceeded(nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                declaredLength, _options.MaxAttachmentBytes);
        }
        if (_options.RetainAttachmentContent && !preferStreaming) {
            if (declaredLength > 0) attachmentBudget.Add(declaredLength);
            long maximumContentBytes = decodedObjectBudget == null
                ? _options.MaxAttachmentBytes
                : Math.Min(_options.MaxAttachmentBytes, decodedObjectBudget.RemainingBytes);
            byte[] content = heap.ResolveHnid(contentHnid, maximumContentBytes,
                nameof(EmailStoreReaderOptions.MaxAttachmentBytes));
            if (content.LongLength > _options.MaxAttachmentBytes) {
                throw EmailStoreLimit.Exceeded(
                    nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                    content.LongLength, _options.MaxAttachmentBytes);
            }
            if (content.LongLength > declaredLength) {
                attachmentBudget.Add(content.LongLength - declaredLength);
            }
            attachment.Content = content;
            decodedObjectBudget?.Add(content.LongLength);
            attachment.Length = content.LongLength;
            MapiProperty? contentProperty = properties.GetMapiProperty(MapiKnownProperties.PidTag.AttachData);
            if (contentProperty != null) {
                contentProperty.Value = content;
                contentProperty.RawData = content;
            }
            return;
        }

        attachment.ContentSource = new PstAttachmentContentSource(
            heap, contentHnid, declaredLength > 0 ? (long?)declaredLength : null, reservedBytes: 0,
            _options.MaxAttachmentBytes, attachmentBudget, _lifetime);
    }

    private void ReserveEmbeddedAttachment(long declaredLength, PstAttachmentAggregateBudget attachmentBudget) {
        if (declaredLength > _options.MaxAttachmentBytes) {
            throw EmailStoreLimit.Exceeded(
                nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                declaredLength, _options.MaxAttachmentBytes);
        }
        if (declaredLength > 0) attachmentBudget.Add(declaredLength);
    }

    private void TryReadEmbeddedMessage(EmailAttachment attachment,
        IReadOnlyDictionary<uint, PstSubnodeReference> attachmentSubnodes,
        IReadOnlyDictionary<ushort, uint> sourceHnids, EmailStoreFormat format,
        string location, int nestedDepth, EmailStoreItemReadOptions readOptions,
        PstAttachmentAggregateBudget attachmentBudget,
        PstDecodedObjectBudget? parentDecodedObjectBudget) {
        if (attachment.MapiAttachMethod != 5 ||
            !sourceHnids.TryGetValue(MapiKnownProperties.PidTag.AttachData.GetStandardPropertyId(), out uint embeddedNid) ||
            (embeddedNid & 0x1F) == 0 ||
            !attachmentSubnodes.TryGetValue(embeddedNid, out PstSubnodeReference? embeddedNode)) return;

        if (nestedDepth >= _options.MaxNestedMessageDepth) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_EMBEDDED_DEPTH_LIMIT",
                "An embedded message was preserved as an attachment but not projected because the configured depth limit was reached.",
                OfficeDiagnosticSeverity.Warning,
                location));
            return;
        }

        string embeddedId = FormatId(embeddedNode.Nid);
        var decodedObjectBudget = parentDecodedObjectBudget ??
            new PstDecodedObjectBudget(_options.MaxAttachmentBytes);
        long bytesBefore = decodedObjectBudget.ConsumedBytes;
        long maximumDecodedBytes = GetEmbeddedMessageMaximumDecodedBytes(
            readOptions.MaxDecodedPropertyBytes ?? _options.MaxDecodedPropertyBytes,
            decodedObjectBudget,
            _options.MaxAttachmentBytes);
        string decodedLimitName = GetDecodedLimitName(readOptions, decodedObjectBudget);
        var embeddedReadOptions = new EmailStoreItemReadOptions {
            Parts = readOptions.Parts,
            MaxDecodedPropertyBytes = maximumDecodedBytes,
            DecodedPropertyLimitName = decodedLimitName,
            PreferStreamingAttachmentContent = readOptions.PreferStreamingAttachmentContent
        };
        EmailDocument embeddedDocument = ReadItemDocument(
            embeddedNode.DataBid, embeddedNode.SubnodeBid, embeddedId, folderId: null,
            format, string.Concat(location, "/embedded/", embeddedId), nestedDepth + 1,
            embeddedReadOptions, attachmentBudget, decodedObjectBudget);
        long observedBytes = decodedObjectBudget.ConsumedBytes - bytesBefore;
        if (observedBytes > attachment.Length) {
            attachmentBudget.Add(observedBytes - attachment.Length);
            attachment.Length = observedBytes;
        }
        attachment.EmbeddedDocument = embeddedDocument;
    }

    internal static long GetEmbeddedMessageMaximumDecodedBytes(
        long requestedMaximum,
        PstDecodedObjectBudget decodedObjectBudget,
        long maximumAttachmentBytes) {
        if (decodedObjectBudget.RemainingBytes <= 0) {
            long actual = decodedObjectBudget.ConsumedBytes == long.MaxValue
                ? long.MaxValue
                : decodedObjectBudget.ConsumedBytes + 1L;
            throw EmailStoreLimit.Exceeded(
                nameof(EmailStoreReaderOptions.MaxAttachmentBytes),
                actual,
                maximumAttachmentBytes);
        }
        return Math.Min(requestedMaximum, decodedObjectBudget.RemainingBytes);
    }

    private void ProjectItem(EmailDocument document, IReadOnlyList<MapiProperty> properties,
        string location, long? maximumDecodedBytes = null, bool includePropertyValues = true) {
        int? codePage = properties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageCodepage) ??
            properties.GetNullableMapiValue(MapiKnownProperties.PidTag.InternetCodepage) ??
            properties.GetNullableMapiValue(MapiKnownProperties.PidTag.CodePageId);
        IReadOnlyList<EmailDiagnostic> diagnostics = EmailMapiProjection.Project(document, codePage,
            GetProjectionOptions(maximumDecodedBytes ?? _options.MaxDecodedPropertyBytes), location,
            includePropertyValues, _cancellationToken);
        document.Subject = PstPropertyContextReader.DecodeMarkedSubject(properties) ?? document.Subject;
        foreach (EmailDiagnostic diagnostic in diagnostics) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                diagnostic.Code,
                diagnostic.Message,
                diagnostic.Severity == OfficeDiagnosticSeverity.Error
                    ? OfficeDiagnosticSeverity.Error
                    : diagnostic.Severity == OfficeDiagnosticSeverity.Information
                        ? OfficeDiagnosticSeverity.Information
                        : OfficeDiagnosticSeverity.Warning,
                diagnostic.Location));
        }
    }

    // Most items of a store are read with the same limits.
    private EmailLoadOptions GetProjectionOptions(long maximumDecodedBytes) {
        if (_projectionOptions == null || _projectionLimit != maximumDecodedBytes) {
            _projectionOptions = EmailStoreMessageReader.CreateOptions(_options,
                includeAttachmentContent: false, maxDecodedPropertyBytes: maximumDecodedBytes);
            _projectionLimit = maximumDecodedBytes;
        }
        return _projectionOptions;
    }

    private static string GetRecipientLocation(string itemLocation, PstSubnodeReference table) =>
        string.Concat(itemLocation, "/recipients/", FormatId(table.Nid));

    private IReadOnlyList<EmailRecipient> ReadRecipients(PstSubnodeReference table, string itemLocation,
        long? maximumDecodedBytes, int? messageCodePage, string limitName) {
        long effectiveMaximum = maximumDecodedBytes ?? _options.MaxDecodedPropertyBytes;
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes =
            Ndb.ReadSubnodes(table.SubnodeBid, _cancellationToken);
        PstHeap heap = CreateShortLivedHeap(table.DataBid, subnodes, effectiveMaximum, limitName);
        IReadOnlyList<IReadOnlyList<MapiProperty>> rows = new PstTableContextReader(
            heap, Ndb.IsUnicode, _options, _cancellationToken,
            message => AddTableCellDiagnostic(message, GetRecipientLocation(itemLocation, table)),
            effectiveMaximum, messageCodePage, limitName).ReadRows();
        heap.ReturnBlock();
        var recipients = new List<EmailRecipient>(rows.Count);
        foreach (IReadOnlyList<MapiProperty> row in rows) {
            _namedProperties.Apply(row);
            EmailRecipientKind kind = MsgAddressProjection.ReadRecipientKind(row,
                allowDisplayTypeToOverrideRecipientType: false);
            string? displayName = row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.DisplayName) ??
                row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.RecipientDisplayName);
            string? address = row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.SmtpAddress) ??
                row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.EmailAddress);
            var emailAddress = new EmailAddress(address, displayName) {
                AddressType = row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.AddressType)
            };
            var recipient = new EmailRecipient(kind, emailAddress) {
                MapiRowId = row.GetNullableMapiValue(MapiKnownProperties.PidTag.RowId) ??
                    row.GetNullableMapiValue(MapiKnownProperties.PidTag.LtpRowId),
                MapiObjectType = row.GetNullableMapiValue(MapiKnownProperties.PidTag.ObjectType),
                MapiDisplayType = row.GetNullableMapiValue(MapiKnownProperties.PidTag.DisplayType),
                MapiDisplayTypeEx = row.GetNullableMapiValue(MapiKnownProperties.PidTag.DisplayTypeEx)
            };
            recipient.MapiPropertyList.AddRange(row);
            recipients.Add(recipient);
        }
        return recipients;
    }

    private IReadOnlyList<MapiProperty> ReadProperties(ulong dataBid, ulong subnodeBid, string location,
        IReadOnlyDictionary<uint, PstSubnodeReference>? knownSubnodes = null,
        bool applyNamedProperties = true, IDictionary<ushort, uint>? sourceHnids = null,
        ISet<ushort>? includedPropertyIds = null,
        long? maximumDecodedBytes = null,
        string limitName = nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes)) {
        try {
            IReadOnlyDictionary<uint, PstSubnodeReference> subnodes = knownSubnodes ??
                Ndb.ReadSubnodes(subnodeBid, _cancellationToken);
            PstHeap heap = CreateShortLivedHeap(dataBid, subnodes,
                maximumDecodedBytes ?? _options.MaxDecodedPropertyBytes, limitName);
            IReadOnlyList<MapiProperty> properties = ReadProperties(heap, location, sourceHnids, includedPropertyIds,
                deferredPropertyIds: null, applyNamedProperties: applyNamedProperties,
                maximumDecodedBytes: maximumDecodedBytes, limitName: limitName);
            heap.ReturnBlock();
            return properties;
        } catch (OfficeLimitExceededException limitException) when (limitException.Owner == OfficeLimitOwners.EmailStore) {
            throw;
        } catch (Exception exception) when (exception is InvalidDataException || exception is NotSupportedException) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_PROPERTY_CONTEXT",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                location));
            return Array.Empty<MapiProperty>();
        }
    }

    // For a heap that is read at once and not kept, unlike one that streams attachment content later.
    private PstHeap CreateShortLivedHeap(ulong dataBid, IReadOnlyDictionary<uint, PstSubnodeReference> subnodes,
        long maximumBytes, string limitName) =>
        Ndb.TryReadHeapBlock(dataBid, maximumBytes, _cancellationToken, limitName, out ArraySegment<byte> block)
            ? new PstHeap(block, subnodes, Ndb, _options, _cancellationToken)
            : new PstHeap(Ndb.OpenDataTree(dataBid, maximumBytes, _cancellationToken, limitName),
                subnodes, Ndb, _options, _cancellationToken);

    private PstHeap CreateHeap(ulong dataBid, ulong subnodeBid,
        IReadOnlyDictionary<uint, PstSubnodeReference> subnodes,
        long? maximumDecodedBytes,
        string limitName) {
        PstDataTree data = Ndb.OpenDataTree(
            dataBid,
            maximumDecodedBytes ?? _options.MaxDecodedPropertyBytes,
            _cancellationToken, limitName);
        return new PstHeap(data, subnodes, Ndb, _options, _cancellationToken);
    }

    private IReadOnlyList<MapiProperty> ReadProperties(PstHeap heap, string location,
        IDictionary<ushort, uint>? sourceHnids, ISet<ushort>? includedPropertyIds,
        ISet<ushort>? deferredPropertyIds, bool applyNamedProperties = true,
        long? maximumDecodedBytes = null, int? fallbackCodePage = null,
        string limitName = nameof(EmailStoreReaderOptions.MaxDecodedPropertyBytes)) {
        try {
            IReadOnlyList<MapiProperty> properties =
                new PstPropertyContextReader(heap, _options, _cancellationToken)
                    .ReadProperties(sourceHnids, includedPropertyIds, deferredPropertyIds,
                        maximumDecodedBytes, fallbackCodePage, limitName);
            if (applyNamedProperties) _namedProperties.Apply(properties);
            return properties;
        } catch (OfficeLimitExceededException limitException) when (limitException.Owner == OfficeLimitOwners.EmailStore) {
            throw;
        } catch (Exception exception) when (
            exception is InvalidDataException || exception is NotSupportedException) {
            _diagnostics.Add(EmailDiagnostic.ForStore(
                "EMAIL_STORE_PST_PROPERTY_CONTEXT",
                exception.Message,
                OfficeDiagnosticSeverity.Error,
                location));
            return Array.Empty<MapiProperty>();
        }
    }
}
