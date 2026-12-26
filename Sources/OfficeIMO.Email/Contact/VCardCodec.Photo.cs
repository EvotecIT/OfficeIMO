namespace OfficeIMO.Email;

internal static partial class VCardCodec {
    // The name Outlook gives the picture attachment of a contact.
    private const string PhotoFileName = "ContactPicture";

    /// <summary>Returns the contact picture that the vCard carries as PHOTO, or null when there are no picture bytes to write.</summary>
    internal static EmailAttachment? FindPhoto(EmailDocument document) =>
        document.OutlookItemKind != OutlookItemKind.Contact || document.Contact == null
            ? null
            : document.Attachments.FirstOrDefault(attachment => attachment.IsContactPhoto && attachment.EmbeddedDocument == null &&
                (attachment.Content is { Length: > 0 } || attachment.ContentSource != null || EmailAttachmentStreamScope.HasStagedContent(attachment)));

    /// <summary>
    /// Returns the contact picture that the written card holds. A source card that is written as it is has only the picture
    /// that was read from it, and the contact can have its picture next to the card.
    /// </summary>
    internal static EmailAttachment? FindPhotoInCard(EmailDocument document, bool sourceReused) =>
        sourceReused && document.OutlookItemKind == OutlookItemKind.Contact
            ? document.Attachments.FirstOrDefault(attachment => attachment.IsContactPhoto && attachment.IsReadFromVCard)
            : FindPhoto(document);

    private static void WritePhoto(EmailContentLineOutput output, EmailDocument document, long maxOutputBytes,
        CancellationToken cancellationToken) {
        EmailAttachment? photo = FindPhoto(document);
        byte[]? content = photo == null ? null : EmailAttachmentContent.ReadOrNull(photo, maxOutputBytes, cancellationToken);
        if (content is not { Length: > 0 }) {
            // A picture that is not there is not announced either.
            if (document.Contact?.HasPicture == false) AppendLine(output, "X-OFFICEIMO-HAS-PICTURE:FALSE");
            return;
        }
        string? subtype = GetPhotoType(content, photo!.ContentType);
        output.Append(string.Concat("PHOTO;ENCODING=b", subtype == null ? null : ";TYPE=" + subtype.ToUpperInvariant(), ":\r\n"));
        // One continuation line holds a leading space and 74 Base64 characters. 54 bytes make 72 of them.
        const int bytesPerLine = 54;
        for (int offset = 0; offset < content.Length; offset += bytesPerLine) {
            output.Append(string.Concat(" ", Convert.ToBase64String(content, offset, Math.Min(bytesPerLine, content.Length - offset)), "\r\n"));
        }
    }

    /// <summary>Adds the embedded PHOTO as the contact picture. A linked or damaged picture is left to the source card.</summary>
    private static bool ApplyPhoto(IEnumerable<VCardProperty> properties, EmailDocument document, bool includeContent) {
        VCardProperty? property = properties.FirstOrDefault(item => item.Name == "PHOTO");
        if (property == null) return true;
        if (document.Attachments.Any(attachment => attachment.IsContactPhoto) ||
            !TryDecodePhoto(property, out byte[] content, out string? contentType)) return false;
        string? subtype = GetPhotoType(content, contentType);
        document.AttachmentList.Add(new EmailAttachment {
            FileName = PhotoFileName + (subtype == "jpeg" ? ".jpg" : subtype == null ? null : "." + subtype.Split('+')[0]),
            ContentType = subtype == null ? "application/octet-stream" : "image/" + subtype,
            Content = includeContent ? content : null,
            Length = content.LongLength,
            IsContactPhoto = true,
            IsReadFromVCard = true
        });
        document.Contact!.HasPicture = true;
        return true;
    }

    private static bool TryDecodePhoto(VCardProperty property, out byte[] content, out string? contentType) {
        content = Array.Empty<byte>();
        contentType = null;
        string value = property.Value.Trim();
        if (value.StartsWith("data:", StringComparison.OrdinalIgnoreCase)) {
            int comma = value.IndexOf(',');
            if (comma < 0) return false;
            string[] header = value.Substring(5, comma - 5).Replace("\\", string.Empty).Split(';');
            if (!header.Skip(1).Any(part => part.Trim().Equals("base64", StringComparison.OrdinalIgnoreCase))) return false;
            contentType = header[0].Trim();
            value = value.Substring(comma + 1);
        } else {
            if (!property.Parameters.TryGetValue("ENCODING", out string? encoding) ||
                !(encoding.Equals("b", StringComparison.OrdinalIgnoreCase) || encoding.Equals("BASE64", StringComparison.OrdinalIgnoreCase))) return false;
            if (property.Parameters.TryGetValue("TYPE", out string? type)) contentType = type.IndexOf('/') < 0 ? "image/" + type.Trim() : type.Trim();
        }
        try {
            content = Convert.FromBase64String(value);
        } catch (FormatException) {
            return false;
        }
        return content.Length > 0;
    }

    /// <summary>
    /// Returns the image subtype. The picture bytes decide, and the declared type covers formats without a known signature.
    /// Null means that neither says what the picture is.
    /// </summary>
    private static string? GetPhotoType(byte[] content, string? contentType) {
        if (StartsWith(0xFF, 0xD8, 0xFF)) return "jpeg";
        if (StartsWith(0x89, 0x50, 0x4E, 0x47)) return "png";
        if (StartsWith(0x47, 0x49, 0x46, 0x38)) return "gif";
        if (StartsWith(0x42, 0x4D)) return "bmp";
        string declared = (contentType ?? string.Empty).Trim().ToLowerInvariant();
        if (!declared.StartsWith("image/", StringComparison.Ordinal)) return null;
        declared = declared.Substring(6);
        if (declared == "jpg") return "jpeg";
        return declared.Length is > 0 and <= 64 && declared.All(static character =>
            character is >= 'a' and <= 'z' or >= '0' and <= '9' or '+' or '-' or '.') ? declared : null;

        bool StartsWith(params byte[] signature) => content.Length >= signature.Length &&
            content.Take(signature.Length).SequenceEqual(signature);
    }

    private static bool IsPhotoAddress(string? value) => value != null &&
        Uri.TryCreate(Unescape(value).Trim(), UriKind.Absolute, out Uri? address) && address.Scheme is "http" or "https";
}
