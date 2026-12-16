namespace OfficeIMO.Email;

/// <summary>A decoded MS-OXCFXICS message and its MAPI subobjects.</summary>
public sealed class FastTransferMessage {
    internal FastTransferMessage(bool isAssociated, List<MapiProperty> properties,
        List<IReadOnlyList<MapiProperty>> recipients, List<FastTransferAttachment> attachments, int codePage) {
        IsAssociated = isAssociated;
        Properties = properties.AsReadOnly();
        Recipients = recipients.AsReadOnly();
        Attachments = attachments.AsReadOnly();
        CodePage = codePage;
    }

    /// <summary>Whether the stream marked the message as a folder-associated item.</summary>
    public bool IsAssociated { get; }

    /// <summary>Properties on the message, including named property identities.</summary>
    public IReadOnlyList<MapiProperty> Properties { get; }

    /// <summary>MAPI properties for each recipient row.</summary>
    public IReadOnlyList<IReadOnlyList<MapiProperty>> Recipients { get; }

    /// <summary>Attachments in stream order.</summary>
    public IReadOnlyList<FastTransferAttachment> Attachments { get; }

    internal int CodePage { get; }

    /// <summary>Projects this message to the common email model and returns any projection diagnostics.</summary>
    public EmailReadResult ToEmailDocument(CancellationToken cancellationToken = default) {
        var diagnostics = new List<EmailDiagnostic>();
        var state = new MsgParserState(EmailLoadOptions.Defaults, diagnostics, cancellationToken);
        EmailDocument document = Project(state, "fast-transfer");
        return new EmailReadResult(document, diagnostics, 0);
    }

    private EmailDocument Project(MsgParserState state, string location) {
        state.ThrowIfCancellationRequested();
        var document = new EmailDocument();
        foreach (MapiProperty property in Properties) document.MapiPropertyList.Add(Store.MapiPropertySnapshot.Clone(property));
        foreach (IReadOnlyList<MapiProperty> row in Recipients) {
            var address = new EmailAddress(
                row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.SmtpAddress) ??
                row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.EmailAddress),
                row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.DisplayName) ??
                row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.RecipientDisplayName)) {
                AddressType = row.GetMapiValueOrDefault(MapiKnownProperties.PidTag.AddressType)
            };
            var recipient = new EmailRecipient(
                MsgAddressProjection.ReadRecipientKind(row, allowDisplayTypeToOverrideRecipientType: false), address);
            foreach (MapiProperty property in row) recipient.MapiProperties.Add(Store.MapiPropertySnapshot.Clone(property));
            document.RecipientList.Add(recipient);
        }
        for (int i = 0; i < Attachments.Count; i++) {
            state.ThrowIfCancellationRequested();
            FastTransferAttachment source = Attachments[i];
            MapiProperty[] properties = source.Properties.Select(Store.MapiPropertySnapshot.Clone).ToArray();
            var content = properties.GetMapiValueOrDefault(MapiKnownProperties.PidTag.AttachData) as byte[];
            EmailAttachment attachment = Store.PstAttachmentProjection.Create(properties, content?.LongLength ?? 0, content);
            attachment.IsInline = attachment.IsInline || !string.IsNullOrWhiteSpace(attachment.ContentId) ||
                ((properties.GetNullableMapiValue(MapiKnownProperties.PidTag.AttachFlags) ?? 0) & 0x4) != 0;
            attachment.IsContactPhoto = properties.GetMapiValueOrDefault(MapiKnownProperties.PidTag.AttachmentContactPhoto);
            attachment.EmbeddedDocument = source.EmbeddedMessage?.Project(state,
                string.Concat(location, "/attachment/", i.ToString(CultureInfo.InvariantCulture), "/message"));
            document.AttachmentList.Add(attachment);
        }

        EmailMapiProjection.Apply(document, state, CodePage, location);
        return document;
    }
}
