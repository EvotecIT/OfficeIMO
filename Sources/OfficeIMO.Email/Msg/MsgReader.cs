using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

internal static class MsgReader {
    internal static bool TryRead(byte[] data, EmailLoadOptions options, IList<EmailDiagnostic> diagnostics,
        CancellationToken cancellationToken, out EmailDocument document, EmailProcessingBudget? budget = null) {
        cancellationToken.ThrowIfCancellationRequested();
        OfficeCompoundReadOptions compoundOptions = EmailCompoundReadPolicy.Create(options);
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

        foreach (string recipientPath in GetDirectChildStorages(compound, prefix, "__recip_version1.0_#")) {
            state.ThrowIfCancellationRequested();
            ReadRecipient(compound, recipientPath, names, state, document, encoding);
        }
        MsgProjection.ApplyTransportHeaderRecipients(document, state,
            string.IsNullOrEmpty(prefix) ? "msg" : prefix);
        foreach (string attachmentPath in GetDirectChildStorages(compound, prefix, "__attach_version1.0_#")) {
            state.ThrowIfCancellationRequested();
            ReadAttachment(compound, attachmentPath, names, state, document, nestedDepth, encoding,
                externalContent);
        }
        MsgProjection.ApplyAttachmentSemantics(document);
        EmailProtectionProjection.Apply(document, state.Diagnostics,
            string.IsNullOrEmpty(prefix) ? "msg" : prefix);
        return document;
    }

    private static void ReadRecipient(OfficeCompoundFile compound, string path, MsgNamedPropertyMap names,
        MsgParserState state, EmailDocument document, MapiStringEncodingContext inheritedEncoding) {
        List<MapiProperty> properties = MsgPropertyReader.Read(
            compound, path, MsgPropertyStreamKind.ChildObject, names, state, inheritedEncoding, out _);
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
        document.RecipientList.Add(recipient);
    }

    private static void ReadAttachment(OfficeCompoundFile compound, string path, MsgNamedPropertyMap names,
        MsgParserState state, EmailDocument document, int nestedDepth, MapiStringEncodingContext inheritedEncoding,
        IReadOnlyDictionary<string, IEmailContentSource>? externalContent) {
        List<MapiProperty> properties = MsgPropertyReader.Read(
            compound, path, MsgPropertyStreamKind.ChildObject, names, state, inheritedEncoding, out _);
        var mapi = new MapiPropertyBag(properties);
        int method = mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachMethod) ?? 1;
        byte[]? content = mapi.Find(MapiKnownProperties.PidTag.AttachData)?.Value as byte[];
        string contentPath = MsgBinary.CombinePath(path, "__substg1.0_37010102");
        IEmailContentSource? externalSource = null;
        if (externalContent?.TryGetValue(contentPath, out externalSource) == true) content = null;
        var attachment = new EmailAttachment {
            FileName = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachLongFilename) ??
                mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachFilename) ??
                mapi.GetValueOrDefault(MapiKnownProperties.PidTag.DisplayName),
            ContentType = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachMimeTag),
            ContentId = TrimAngle(mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentId)),
            ContentLocation = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentLocation),
            IsInline = !string.IsNullOrWhiteSpace(mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachContentId)) ||
                ((mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachFlags) ?? 0) & 0x00000004) != 0,
            IsHidden = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachmentHidden),
            IsContactPhoto = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachmentContactPhoto),
            RenderingPosition = mapi.GetNullableValue(MapiKnownProperties.PidTag.RenderingPosition) ?? -1,
            CreatedDate = mapi.GetNullableValue(MapiKnownProperties.PidTag.CreationTime),
            ModifiedDate = mapi.GetNullableValue(MapiKnownProperties.PidTag.LastModificationTime),
            LinkedPath = mapi.GetValueOrDefault(MapiKnownProperties.PidTag.AttachLongPathname),
            MapiAttachMethod = method,
            Length = externalSource?.Length ?? content?.LongLength ??
                Math.Max(0, mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachSize) ?? 0)
        };
        foreach (MapiProperty property in properties) attachment.MapiPropertyList.Add(property);
        if (externalSource != null) {
            foreach (MapiProperty property in attachment.MapiProperties.Where(
                MapiKnownProperties.PidTag.AttachData.MatchesIdentity)) {
                property.Value = null;
                property.RawData = null;
            }
        }

        string objectStorage = MsgBinary.CombinePath(path, "__substg1.0_3701000D");
        bool hasObjectStorage = method is 5 or 6 && state.HasStorage(compound, objectStorage);
        if (method == 5 && hasObjectStorage) {
            long total = GetStorageLength(compound, objectStorage);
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
                MsgBinary.CombinePath(objectStorage, "__properties_version1.0"))) {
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
            long total = GetStorageLength(compound, objectStorage);
            string storagePrefix = string.Concat(objectStorage, "/");
            foreach (KeyValuePair<string, byte[]> stream in compound.Streams.Where(item =>
                item.Key.StartsWith(storagePrefix, StringComparison.OrdinalIgnoreCase))) {
                state.ThrowIfCancellationRequested();
                string relative = stream.Key.Substring(storagePrefix.Length);
                if (state.Options.IncludeAttachmentContent) {
                    attachment.StructuredStorageStreams[relative] = stream.Value;
                }
            }
            attachment.Length = total;
            state.CountAttachment(total);
        } else {
            long length = content?.LongLength ?? attachment.Length;
            state.CountAttachment(length);
            attachment.Content = state.Options.IncludeAttachmentContent && content != null ? (byte[])content.Clone() : null;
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
        foreach (KeyValuePair<string, byte[]> stream in compound.Streams.Where(item =>
            item.Key.StartsWith(storagePrefix, StringComparison.OrdinalIgnoreCase))) {
            state.ThrowIfCancellationRequested();
            attachment.StructuredStorageStreams[stream.Key.Substring(storagePrefix.Length)] = stream.Value;
        }
    }

    private static long GetStorageLength(OfficeCompoundFile compound, string storagePath) {
        string storagePrefix = string.Concat(storagePath, "/");
        long total = 0;
        foreach (KeyValuePair<string, byte[]> stream in compound.Streams.Where(item =>
            item.Key.StartsWith(storagePrefix, StringComparison.OrdinalIgnoreCase))) {
            total = checked(total + stream.Value.LongLength);
        }
        return total;
    }

    private static List<string> GetDirectChildStorages(OfficeCompoundFile compound, string parentPath, string prefix) {
        string pathPrefix = string.IsNullOrEmpty(parentPath) ? string.Empty : string.Concat(parentPath, "/");
        var children = new List<string>();
        IReadOnlyList<string> storages = compound.StoragePaths;
        for (int index = 0; index < storages.Count; index++) {
            string path = storages[index];
            if (path.StartsWith(pathPrefix, StringComparison.OrdinalIgnoreCase) &&
                string.Compare(path, pathPrefix.Length, prefix, 0, prefix.Length, StringComparison.OrdinalIgnoreCase) == 0 &&
                path.IndexOf('/', pathPrefix.Length) < 0) {
                children.Add(string.Concat(pathPrefix, path.Substring(pathPrefix.Length)));
            }
        }
        // Damaged files can name a storage twice; those keep their directory order.
        return children.Count < 2 ? children : children.OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToList();
    }

    private static string? TrimAngle(string? value) {
        return string.IsNullOrWhiteSpace(value) ? value : value!.Trim().Trim('<', '>');
    }

    private static bool IsTnef(byte[] bytes) => bytes.Length >= 4 && MsgBinary.ReadUInt32(bytes, 0) == 0x223E9F78;
}
