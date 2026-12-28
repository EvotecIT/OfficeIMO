using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal static class MsgReader {
    internal static bool TryRead(byte[] data, EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, out EmailDocument document, EmailProcessingBudget? budget = null) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeCompoundReadOptions compoundOptions = EmailCompoundReadPolicy.Create(options);
        if (!options.IncludeAttachmentContent)
            compoundOptions.LeaveOutStream = (path, start) => EmailCompoundReadPolicy.IsAttachmentContent(path) &&
                !(options.IncludeEmbeddedMessages && IsTnef(start));
        OfficeCompoundFile? compound = null;
        string? error = null;
        bool read = false;
        try {
            read = OfficeCompoundFileReader.TryRead(data, compoundOptions, out compound, out error);
        } catch (OfficeCompoundStreamLimitExceededException exception) {
            if (EmailCompoundReadPolicy.CreateLimit(exception, options) is { } limit) throw limit;
        }
        if (!read || compound == null) {
            diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_COMPOUND_INVALID", error ?? "The MSG compound file is invalid.",
                OfficeDiagnosticSeverity.Error));
            document = new EmailDocument { Format = EmailFileFormat.Unknown, OutlookItemKind = OutlookItemKind.Unknown };
            return false;
        }
        if (!compound.Streams.ContainsKey("__properties_version1.0")) {
            document = new EmailDocument { Format = EmailFileFormat.Unknown, OutlookItemKind = OutlookItemKind.Unknown };
            return false;
        }

        return TryRead(compound, options, diagnostics, cancellationToken, null, out document, budget);
    }

    internal static bool TryRead(OfficeCompoundFile compound, EmailLoadOptions options,
        IList<EmailDiagnostic> diagnostics, CancellationToken cancellationToken,
        IReadOnlyDictionary<string, IEmailContentSource>? externalContent,
        out EmailDocument document, EmailProcessingBudget? budget = null) {
        if (!compound.Streams.ContainsKey("__properties_version1.0")) {
            document = new EmailDocument { Format = EmailFileFormat.Unknown, OutlookItemKind = OutlookItemKind.Unknown };
            return false;
        }

        MsgParserState state = new MsgParserState(options, diagnostics, cancellationToken, budget);
        MsgNamedPropertyMap names = MsgNamedPropertyMap.Read(compound, diagnostics, state);
        document = ReadMessage(compound, string.Empty, MsgPropertyStreamKind.TopLevel, names, state, 0, null,
            externalContent);
        return true;
    }

    private static EmailDocument ReadMessage(OfficeCompoundFile compound, string prefix, MsgPropertyStreamKind kind,
        MsgNamedPropertyMap names, MsgParserState state, int nestedDepth,
        MapiStringEncodingContext? inheritedEncoding,
        IReadOnlyDictionary<string, IEmailContentSource>? externalContent) {
        state.ThrowIfCancellationRequested();
        var document = new EmailDocument { Format = EmailFileFormat.OutlookMsg };
        List<MapiProperty> messageProperties = MsgPropertyReader.Read(
            compound, prefix, kind, names, state, inheritedEncoding, out MapiStringEncodingContext encoding);
        document.OutlookCodePage = encoding.PrimaryCodePage;
        foreach (MapiProperty property in messageProperties) {
            document.MapiPropertyList.Add(property);
        }
        MsgProjection.Apply(document, state, string.IsNullOrEmpty(prefix) ? "msg" : prefix, encoding);

        foreach (string recipientPath in GetDirectChildStorages(compound, state, prefix, "__recip_version1.0_#")) {
            state.ThrowIfCancellationRequested();
            ReadRecipient(compound, recipientPath, names, state, document, encoding);
        }
        MsgProjection.ApplyTransportHeaderRecipients(document, state,
            string.IsNullOrEmpty(prefix) ? "msg" : prefix);
        IcsCalendarCodec.ResolveSenders(document);
        foreach (string attachmentPath in GetDirectChildStorages(compound, state, prefix, "__attach_version1.0_#")) {
            state.ThrowIfCancellationRequested();
            ReadAttachment(compound, attachmentPath, names, state, document, nestedDepth, encoding,
                externalContent);
        }
        EmailAttachmentPlacement.Apply(document);
        MsgProjection.ApplyAttachmentSemantics(document);
        EmailProtectionProjection.Apply(document, state.Diagnostics,
            string.IsNullOrEmpty(prefix) ? "msg" : prefix);
        return document;
    }

    private static void ReadRecipient(OfficeCompoundFile compound, string path, MsgNamedPropertyMap names,
        MsgParserState state, EmailDocument document, MapiStringEncodingContext inheritedEncoding) {
        List<MapiProperty> properties = MsgPropertyReader.Read(
            compound, path, MsgPropertyStreamKind.ChildObject, names, state, inheritedEncoding, out _);
        document.RecipientList.Add(CreateRecipient(properties));
    }

    internal static EmailRecipient CreateRecipient(IList<MapiProperty> properties) {
        EmailAddress? address = MsgAddressProjection.ReadAddress(
            properties,
            displayNameKey: MapiKnownProperties.PidTag.DisplayName,
            smtpAddressKey: MapiKnownProperties.PidTag.SmtpAddress,
            emailAddressKey: MapiKnownProperties.PidTag.EmailAddress,
            addressTypeKey: MapiKnownProperties.PidTag.AddressType,
            originalAddressKey: MapiKnownProperties.PidTag.OriginatorEmailAddress);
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
        return recipient;
    }

    private static void ReadAttachment(OfficeCompoundFile compound, string path, MsgNamedPropertyMap names,
        MsgParserState state, EmailDocument document, int nestedDepth, MapiStringEncodingContext inheritedEncoding,
        IReadOnlyDictionary<string, IEmailContentSource>? externalContent) {
        List<MapiProperty> properties = MsgPropertyReader.Read(
            compound, path, MsgPropertyStreamKind.ChildObject, names, state, inheritedEncoding, out _,
            discardsAttachmentData: !state.Options.IncludeAttachmentContent);
        var mapi = new MapiPropertyBag(properties);
        int method = mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachMethod) ?? 1;
        MapiProperty? dataProperty = mapi.Find(MapiKnownProperties.PidTag.AttachData);
        byte[]? content = dataProperty?.PeekBinaryValue();
        string contentPath = EmailBinary.CombinePath(path, "__substg1.0_37010102");
        IEmailContentSource? externalSource = null;
        if (externalContent?.TryGetValue(contentPath, out externalSource) == true) content = null;
        // Without attachment content only the length of the data was read.
        long? contentLength = content == null ? null
            : compound.LeftOutLengths != null && compound.LeftOutLengths.TryGetValue(contentPath, out long leftOut) ? leftOut : content.LongLength;
        var attachment = new EmailAttachment {
            FileName = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachLongFilename) ??
                mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachFilename) ??
                mapi.GetValueOrDefault(MapiKnownProperties.PidTag.DisplayName),
            ContentType = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachMimeTag),
            ContentId = TrimAngle(mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentId)),
            ContentLocation = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentLocation),
            IsHidden = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachmentHidden),
            IsContactPhoto = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachmentContactPhoto),
            RenderingPosition = mapi.GetNullableValue(MapiKnownProperties.PidTag.RenderingPosition) ?? -1,
            CreatedDate = mapi.GetNullableValue(MapiKnownProperties.PidTag.CreationTime),
            ModifiedDate = mapi.GetNullableValue(MapiKnownProperties.PidTag.LastModificationTime),
            LinkedPath = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachLongPathname),
            MapiAttachMethod = method,
            Length = externalSource?.Length ?? contentLength ??
                Math.Max(0, mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachSize) ?? 0)
        };
        foreach (MapiProperty property in properties) attachment.MapiPropertyList.Add(property);
        EmailAttachmentPlacement.ReadProperties(attachment);
        if (externalSource != null) {
            foreach (MapiProperty property in attachment.MapiProperties.Where(
                MapiKnownProperties.PidTag.AttachData.MatchesIdentity)) {
                property.Value = null;
                property.RawData = null;
            }
        }

        string objectStorage = EmailBinary.CombinePath(path, "__substg1.0_3701000D");
        bool hasObjectStorage = method is 5 or 6 && state.HasStorage(compound, objectStorage);
        if (method == 5 && hasObjectStorage) {
            long total = state.GetStorageLength(compound, objectStorage);
            attachment.Length = total;
            state.CountAttachment(total);
            if (!state.Options.IncludeEmbeddedMessages) {
                RetainStorageStreams(compound, objectStorage, attachment, state);
            } else if (nestedDepth >= state.Options.MaxNestedMessageDepth) {
                RetainStorageStreams(compound, objectStorage, attachment, state);
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_NESTED_MESSAGE_LIMIT",
                    state.Options.IncludeAttachmentContent
                        ? "The embedded MSG was retained as opaque storage but not projected because the nested-message limit was reached."
                        : "The embedded MSG was not projected because the nested-message limit was reached and attachment content retention is disabled.",
                    OfficeDiagnosticSeverity.Warning, objectStorage));
            } else if (!compound.Streams.ContainsKey(
                EmailBinary.CombinePath(objectStorage, "__properties_version1.0"))) {
                RetainStorageStreams(compound, objectStorage, attachment, state);
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_MSG_EMBEDDED_STORAGE_INVALID",
                    state.Options.IncludeAttachmentContent
                        ? "The embedded MSG storage was retained but not projected because its property stream is missing."
                        : "The embedded MSG storage was not projected because its property stream is missing and attachment content retention is disabled.",
                    OfficeDiagnosticSeverity.Warning, objectStorage));
            } else {
                attachment.EmbeddedDocument = ReadMessage(compound, objectStorage, MsgPropertyStreamKind.EmbeddedMessage,
                    names, state, nestedDepth + 1, inheritedEncoding, externalContent);
            }
        } else if (method == 6 && hasObjectStorage) {
            long total = state.GetStorageLength(compound, objectStorage);
            string storagePrefix = string.Concat(objectStorage, "/");
            foreach (KeyValuePair<string, byte[]> stream in state.GetStreamsInside(compound, objectStorage)) {
                state.ThrowIfCancellationRequested();
                string relative = stream.Key.Substring(storagePrefix.Length);
                if (state.Options.IncludeAttachmentContent) {
                    attachment.StructuredStorageStreams[relative] = stream.Value;
                }
            }
            attachment.Length = total;
            state.CountAttachment(total);
        } else {
            state.CountAttachment(contentLength ?? attachment.Length);
            if (state.Options.IncludeAttachmentContent && content != null) {
                if (dataProperty!.ShareValue() is SharedBytes.Member shared) attachment.SetSharedContent(shared);
                else attachment.Content = (byte[])content.Clone();
            }
            attachment.ContentSource = state.Options.IncludeAttachmentContent ? externalSource : null;
            if (state.Options.IncludeEmbeddedMessages && content != null && IsTnef(content) && nestedDepth < state.Options.MaxNestedMessageDepth) {
                attachment.EmbeddedDocument = TnefReader.Read(content, state, nestedDepth + 1,
                    string.Concat(path, "/tnef"));
            } else if (state.Options.IncludeEmbeddedMessages && content != null && IsTnef(content)) {
                state.Diagnostics.Add(new EmailDiagnostic("EMAIL_TNEF_NESTED_MESSAGE_LIMIT",
                    "The encapsulated TNEF attachment was retained but not projected because the nested-message limit was reached.",
                    OfficeDiagnosticSeverity.Warning, path));
            }
        }

        if (!state.Options.IncludeAttachmentContent) {
            foreach (MapiProperty property in attachment.MapiProperties.Where(
                MapiKnownProperties.PidTag.AttachData.MatchesIdentity)) {
                property.Value = null;
                property.RawData = null;
            }
        }
        document.AttachmentList.Add(attachment);
    }

    private static void RetainStorageStreams(OfficeCompoundFile compound, string storagePath,
        EmailAttachment attachment, MsgParserState state) {
        if (!state.Options.IncludeAttachmentContent) return;
        string storagePrefix = string.Concat(storagePath, "/");
        foreach (KeyValuePair<string, byte[]> stream in state.GetStreamsInside(compound, storagePath)) {
            state.ThrowIfCancellationRequested();
            attachment.StructuredStorageStreams[stream.Key.Substring(storagePrefix.Length)] = stream.Value;
        }
    }

    private static List<string> GetDirectChildStorages(OfficeCompoundFile compound, MsgParserState state,
        string parentPath, string prefix) {
        string pathPrefix = string.IsNullOrEmpty(parentPath) ? string.Empty : string.Concat(parentPath, "/");
        var children = new List<string>();
        IReadOnlyList<string> names = state.GetChildStorageNames(compound, parentPath);
        for (int index = 0; index < names.Count; index++) {
            string name = names[index];
            if (name.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) {
                children.Add(string.Concat(pathPrefix, name));
            }
        }
        // Damaged files can name a storage twice; those keep their directory order.
        return children.Count < 2 ? children : children.OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToList();
    }

    private static string? TrimAngle(string? value) {
        return string.IsNullOrWhiteSpace(value) ? value : value!.Trim().Trim('<', '>');
    }

    private static bool IsTnef(ReadOnlySpan<byte> bytes) => bytes.Length >= 4 && System.Buffers.Binary.BinaryPrimitives.ReadUInt32LittleEndian(bytes) == 0x223E9F78;
}
