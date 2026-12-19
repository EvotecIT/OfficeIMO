using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

internal sealed partial class PstStoreWriterCore {
    private static readonly MapiPropertyKey[] RequiredFastTransferMessageProperties = {
        MapiKnownProperties.PidTag.MessageClass, MapiKnownProperties.PidTag.MessageStatus,
        MapiKnownProperties.PidTag.SearchKey, MapiKnownProperties.PidTag.CreationTime,
        MapiKnownProperties.PidTag.LastModificationTime
    };
    private static readonly MapiPropertyKey[] RequiredFastTransferAttachmentProperties = {
        MapiKnownProperties.PidTag.AttachMethod, MapiKnownProperties.PidTag.RenderingPosition
    };

    private void ValidateFastTransferItem(FastTransferMessage message, int depth, CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        if (depth > _options.MaxNestedMessageDepth) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.EmailStore, "MaxNestedMessageDepth", _options.MaxNestedMessageDepth, message: "The embedded-message depth exceeds the configured PST limit.");
        }
        ValidateFastTransferProperties(message.Properties);
        ValidateRequiredFastTransferTypes(message.Properties, RequiredFastTransferMessageProperties);
        var recipientTags = new HashSet<(ushort, MapiPropertyType, MapiNamedProperty?)>(
            RecipientColumns.Select(property => RecipientColumnIdentity(property, property.PropertyType)));
        foreach (IReadOnlyList<MapiProperty> row in message.Recipients) {
            ValidateFastTransferProperties(row);
            foreach (MapiProperty property in row) {
                if (property.PropertyId != MapiKnownProperties.PidTag.LtpRowId.PropertyId &&
                    property.PropertyId != MapiKnownProperties.PidTag.LtpRowVer.PropertyId) {
                    recipientTags.Add(RecipientColumnIdentity(property, FastTransferPstType(property.PropertyType)));
                }
            }
        }
        if (recipientTags.Count > PstTableContextWriter.MaxColumns - 2) {
            throw new InvalidDataException("FastTransfer recipient properties exceed the PST table column limit.");
        }
        foreach (FastTransferAttachment attachment in message.Attachments) {
            ValidateFastTransferProperties(attachment.Properties, allowEmbeddedObject: attachment.EmbeddedMessage != null);
            ValidateRequiredFastTransferTypes(attachment.Properties, RequiredFastTransferAttachmentProperties);
            int? method = attachment.Properties.GetNullableMapiValue(MapiKnownProperties.PidTag.AttachMethod);
            if (attachment.EmbeddedMessage != null) {
                if ((method.HasValue && method != 5) ||
                    attachment.Properties.Any(p => p.PropertyId == 0x3701 && p.Value is byte[] data && data.Length != 0)) {
                    throw new InvalidDataException("Conflicting FastTransfer embedded attachment content.");
                }
                ValidateFastTransferItem(attachment.EmbeddedMessage, depth + 1, cancellationToken);
            } else if (method is 5 or 6) {
                throw new NotSupportedException("The attachment requires an embedded message or structured storage.");
            }
        }
    }

    private static (ushort, MapiPropertyType, MapiNamedProperty?) RecipientColumnIdentity(MapiProperty property,
        MapiPropertyType type) => (property.Name == null ? property.PropertyId : (ushort)0, type, property.Name);

    private static MapiPropertyType FastTransferPstType(MapiPropertyType type) => type switch {
        MapiPropertyType.String8 => MapiPropertyType.Unicode,
        MapiPropertyType.MultipleString8 => MapiPropertyType.MultipleUnicode,
        _ => type
    };

    private static MapiProperty ToFastTransferPstProperty(MapiProperty property) {
        MapiPropertyType type = FastTransferPstType(property.PropertyType);
        // Transfer string encoding follows the connection, which can differ from the stored message code page.
        return type == property.PropertyType ? property :
            new MapiProperty(property.PropertyId, type, property.Value, property.Flags, property.Name);
    }

    private static void ValidateRequiredFastTransferTypes(IEnumerable<MapiProperty> properties,
        MapiPropertyKey[] required) {
        foreach (MapiProperty property in properties) {
            foreach (MapiPropertyKey key in required) {
                if (key.MatchesIdentity(property) && FastTransferPstType(property.PropertyType) != key.PreferredType) {
                    throw new InvalidDataException($"FastTransfer property 0x{property.PropertyTag:X8} has the wrong type for the PST field.");
                }
            }
        }
    }

    private static void ValidateFastTransferProperties(IReadOnlyList<MapiProperty> properties,
        bool allowEmbeddedObject = false) {
        var ids = new HashSet<ushort>();
        var names = new HashSet<MapiNamedProperty>();
        foreach (MapiProperty property in properties) {
            if (!(property.Name == null ? ids.Add(property.PropertyId) : names.Add(property.Name))) {
                throw new InvalidDataException("The PST property context cannot preserve multiple values for the same property identity.");
            }
            if ((ushort)property.PropertyType == 0x00FB ||
                (property.PropertyType == MapiPropertyType.Object &&
                    (!allowEmbeddedObject || property.PropertyId != 0x3701))) {
                throw new NotSupportedException($"FastTransfer property 0x{property.PropertyTag:X8} has no supported PST representation.");
            }
        }
    }

    private WrittenMessage WriteFastTransferMessage(FastTransferMessage message, uint messageNid, int depth,
        CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        string location = string.Concat("message/", FormatId(messageNid));
        var builder = new MsgPropertyBuilder(message.Properties.Select(ToFastTransferPstProperty));
        builder.Set(MapiKnownProperties.PidTag.MessageSize, 0);
        builder.SetDefault(MapiKnownProperties.PidTag.MessageClass, "IPM.Note");
        const int hasAttachment = 0x10;
        const int associated = 0x40;
        int flags = message.Properties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageFlags) ?? 0;
        flags &= ~(hasAttachment | associated);
        if (message.Attachments.Count > 0) flags |= hasAttachment;
        if (message.IsAssociated) flags |= associated;
        builder.Set(MapiKnownProperties.PidTag.MessageFlags, flags);
        builder.SetDefault(MapiKnownProperties.PidTag.MessageStatus, 0);
        builder.SetDefault(MapiKnownProperties.PidTag.SearchKey, CreateObjectKey(messageNid));
        DateTimeOffset created = message.Properties.GetNullableMapiValue(MapiKnownProperties.PidTag.CreationTime) ??
            message.Properties.GetNullableMapiValue(MapiKnownProperties.PidTag.ClientSubmitTime) ??
            message.Properties.GetNullableMapiValue(MapiKnownProperties.PidTag.MessageDeliveryTime) ??
            DateTimeOffset.FromUnixTimeSeconds(0);
        builder.SetDefault(MapiKnownProperties.PidTag.CreationTime, created);
        builder.SetDefault(MapiKnownProperties.PidTag.LastModificationTime, created);
        IReadOnlyList<MapiProperty> properties = _namedProperties.Map(builder.Properties, Report, location);
        var recipientRows = new List<PstWriterTableRow>(message.Recipients.Count);
        for (int i = 0; i < message.Recipients.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            recipientRows.Add(new PstWriterTableRow(checked((uint)i + 1),
                _namedProperties.Map(message.Recipients[i].Select(ToFastTransferPstProperty), Report, string.Concat(location, "/recipients"))));
        }

        var attachmentRows = new List<PstWriterTableRow>(message.Attachments.Count);
        var subnodes = new List<PstWriterSubnode> { WriteRecipientTable(messageNid, recipientRows, message.CodePage) };
        for (int i = 0; i < message.Attachments.Count; i++) {
            cancellationToken.ThrowIfCancellationRequested();
            uint nid = checked(((uint)(i + 0x10) << 5) | 0x05U);
            WrittenAttachment written = WriteFastTransferAttachment(message.Attachments[i], nid, message.CodePage,
                depth, cancellationToken);
            subnodes.Add(new PstWriterSubnode(nid, written.Context.DataBid, written.Context.SubnodeBid));
            attachmentRows.Add(new PstWriterTableRow(nid, SelectTableProperties(written.TableProperties, AttachmentColumns)));
        }

        return WriteMessageContext(messageNid, properties, message.CodePage, attachmentRows, subnodes);
    }

    private WrittenAttachment WriteFastTransferAttachment(FastTransferAttachment attachment, uint nid, int codePage,
        int depth, CancellationToken cancellationToken) {
        var builder = new MsgPropertyBuilder(attachment.Properties.Select(ToFastTransferPstProperty));
        builder.Set(MapiKnownProperties.PidTag.AttachNumber, checked((int)nid));
        builder.SetDefault(MapiKnownProperties.PidTag.RenderingPosition, -1);
        builder.SetDefault(MapiKnownProperties.PidTag.AttachMethod, attachment.EmbeddedMessage == null ? 1 : 5);
        var subnodes = new List<PstWriterSubnode>();
        var values = new Dictionary<ushort, PstWriterValueReference>();
        var objects = new Dictionary<ushort, PstWriterObjectReference>();
        ushort attachData = MapiKnownProperties.PidTag.AttachData.GetStandardPropertyId();
        long length = 0;

        if (attachment.EmbeddedMessage != null) {
            const uint embeddedNid = 0x224;
            WrittenMessage embedded = WriteFastTransferMessage(attachment.EmbeddedMessage, embeddedNid,
                depth + 1, cancellationToken);
            length = embedded.Context.SerializedDataLength;
            subnodes.Add(new PstWriterSubnode(embeddedNid, embedded.Context.DataBid, embedded.Context.SubnodeBid));
            objects.Add(attachData, new PstWriterObjectReference(embeddedNid, length));
            builder.Set(MapiKnownProperties.PidTag.AttachMethod, 5);
            builder.Set(MapiKnownProperties.PidTag.AttachData, MapiPropertyType.Object, null);
        } else if (attachment.Properties.GetMapiValueOrDefault(MapiKnownProperties.PidTag.AttachData) is byte[] content) {
            length = content.LongLength;
            values.Add(attachData, new PstWriterValueReference(0x3F, _file.WriteDataTree(content)));
        }

        // A placeholder of the final type, so the computed size counts the AttachSize property itself.
        builder.Set(MapiKnownProperties.PidTag.AttachSize, 0);
        string location = string.Concat("attachment/", FormatId(nid));
        IReadOnlyList<MapiProperty> properties = _namedProperties.Map(builder.Properties, Report, location);
        return WriteAttachmentContext(properties, codePage, length, subnodes, values, objects, location);
    }
}
