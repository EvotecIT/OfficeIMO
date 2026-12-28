namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
    /// <summary>Appends a header and returns it. Header order and duplicates are kept.</summary>
    public EmailHeader AddHeader(EmailHeader header) {
        ArgumentNullException.ThrowIfNull(header);
        _headers.Add(header);
        return header;
    }

    /// <summary>Appends a header with the given name and value and returns it.</summary>
    public EmailHeader AddHeader(string name, string value) => AddHeader(new EmailHeader(name, value));

    /// <summary>Removes one header. Returns false when it is not on this message.</summary>
    public bool RemoveHeader(EmailHeader header) => _headers.Remove(header);

    /// <summary>Appends a recipient and returns it.</summary>
    public EmailRecipient AddRecipient(EmailRecipient recipient) {
        ArgumentNullException.ThrowIfNull(recipient);
        _recipients.Add(recipient);
        return recipient;
    }

    /// <summary>Appends a recipient of the given kind and returns it.</summary>
    public EmailRecipient AddRecipient(EmailRecipientKind kind, EmailAddress address) => AddRecipient(new EmailRecipient(kind, address));

    /// <summary>Removes one recipient. Returns false when it is not on this message.</summary>
    public bool RemoveRecipient(EmailRecipient recipient) => _recipients.Remove(recipient);

    /// <summary>Appends an attachment or embedded item and returns it.</summary>
    public EmailAttachment AddAttachment(EmailAttachment attachment) {
        ArgumentNullException.ThrowIfNull(attachment);
        _attachments.Add(attachment);
        return attachment;
    }

    /// <summary>Attaches a copy of a file's bytes, named after the file, and returns the attachment.</summary>
    /// <param name="path">File to attach.</param>
    /// <param name="options">Content type, inline placement and Content-ID, or null to attach a regular file.</param>
    public EmailAttachment AddAttachment(string path, EmailAttachmentOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        byte[] content = File.ReadAllBytes(path);
        return AddAttachment(content, Path.GetFileName(path), options);
    }

    /// <summary>Attaches a copy of a stream's remaining bytes and returns the attachment. The stream stays open.</summary>
    /// <param name="stream">Readable content stream.</param>
    /// <param name="fileName">Attachment file name.</param>
    /// <param name="options">Content type, inline placement and Content-ID, or null to attach a regular file.</param>
    public EmailAttachment AddAttachment(Stream stream, string fileName, EmailAttachmentOptions? options = null) {
        ArgumentNullException.ThrowIfNull(stream);
        if (!stream.CanRead) throw new ArgumentException("The stream must be readable.", nameof(stream));
        using var copy = new MemoryStream();
        stream.CopyTo(copy);
        return AddAttachment(copy.ToArray(), fileName, options);
    }

    /// <summary>Attaches a copy of the bytes and returns the attachment.</summary>
    /// <param name="content">Attachment content.</param>
    /// <param name="fileName">Attachment file name.</param>
    /// <param name="options">Content type, inline placement and Content-ID, or null to attach a regular file.</param>
    public EmailAttachment AddAttachment(ReadOnlyMemory<byte> content, string fileName, EmailAttachmentOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(fileName);
        byte[] bytes = content.ToArray();
        return AddAttachment(new EmailAttachment {
            FileName = fileName,
            ContentType = options?.ContentType ?? EmailAttachmentContentTypes.FromFileName(fileName),
            ContentId = options?.ContentId,
            IsInline = options?.IsInline ?? false,
            Content = bytes,
            Length = bytes.LongLength
        });
    }

    /// <summary>Removes one attachment or embedded item. Returns false when it is not on this message.</summary>
    public bool RemoveAttachment(EmailAttachment attachment) {
        int index = _attachments.IndexOf(attachment);
        if (index < 0) return false;
        _attachments.RemoveAt(index);
        Body.MoveSequenceAfterRemoval(index);
        return true;
    }

    /// <summary>Appends a root MAPI property and returns it. <see cref="Mapi"/> sets typed values by key.</summary>
    public MapiProperty AddMapiProperty(MapiProperty property) {
        ArgumentNullException.ThrowIfNull(property);
        _mapiProperties.Add(property);
        return property;
    }

    /// <summary>Removes one root MAPI property. Returns false when it is not on this message.</summary>
    public bool RemoveMapiProperty(MapiProperty property) => _mapiProperties.Remove(property);

    /// <summary>Appends a raw message-level TNEF attribute and returns it.</summary>
    public TnefAttribute AddTnefAttribute(TnefAttribute attribute) {
        ArgumentNullException.ThrowIfNull(attribute);
        _tnefAttributes.Add(attribute);
        return attribute;
    }

    /// <summary>Removes one raw message-level TNEF attribute. Returns false when it is not on this message.</summary>
    public bool RemoveTnefAttribute(TnefAttribute attribute) => _tnefAttributes.Remove(attribute);
}
