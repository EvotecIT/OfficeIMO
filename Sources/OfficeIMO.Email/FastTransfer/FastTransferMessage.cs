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

    /// <summary>Reads one framed MS-OXCFXICS FastTransfer message from concatenated transfer buffers, with all its subobjects.</summary>
    /// <param name="stream">Readable source stream, which stays open.</param>
    /// <param name="options">Limits and code page, or null for the bounded defaults.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <exception cref="InvalidDataException">The content is malformed or unsupported.</exception>
    public static FastTransferMessage Load(Stream stream, FastTransferLoadOptions? options = null,
        CancellationToken cancellationToken = default) => Core.Internal.OfficeReportDelivery.LoadValue("FastTransfer", options?.OnReport,
            () => FastTransferMessageReader.Read(stream, options, cancellationToken));

    /// <summary>Converts this message to the common email model.</summary>
    /// <param name="options">Property limits and the callback that receives the findings of the conversion, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    public EmailDocument ToEmailDocument(EmailLoadOptions? options = null, CancellationToken cancellationToken = default) {
        EmailLoadOptions effective = (options ?? EmailLoadOptions.Defaults).Validated();
        var diagnostics = new List<EmailDiagnostic>();
        var state = new MsgParserState(effective, diagnostics, cancellationToken);
        EmailDocument document = Project(state, "fast-transfer");
        effective.OnReport?.Invoke(new EmailLoadReport(document.Format, diagnostics.AsReadOnly(), 0, 1));
        return document;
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
