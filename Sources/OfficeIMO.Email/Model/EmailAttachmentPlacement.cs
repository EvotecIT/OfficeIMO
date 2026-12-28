namespace OfficeIMO.Email;

/// <summary>
/// Decides whether an attachment is part of the message body, in the same way for every format. An attachment that the
/// sender declared as a file is one, even when the body also shows it. Any other is inline when the source says so, when
/// it is a resource of a related set, when the HTML body refers to it, or when it is a picture or an object that a
/// rich-text body places in its text. An identifier alone says nothing: many mailers give one to every file.
/// </summary>
internal static class EmailAttachmentPlacement {
    /// <summary>PidTagAttachFlags value of an attachment that the HTML body shows.</summary>
    private const int RenderedInBody = 0x00000004;
    /// <summary>PidTagAttachMethod value of an OLE object.</summary>
    private const int OleObject = 6;

    // Outlook has no place for the MIME fields of an attachment. They are kept under the names that mail headers have there.
    internal static readonly MapiPropertyKey<string> ContentTypeField = CreateHeaderKey("content-type");
    internal static readonly MapiPropertyKey<string> ContentDispositionField = CreateHeaderKey("content-disposition");

    /// <summary>Completes <see cref="EmailAttachment.IsInline"/> once the body and all attachments of a message were read.</summary>
    /// <param name="document">Message with its attachments.</param>
    /// <param name="body">Body of the message, when the document itself does not get it.</param>
    internal static void Apply(EmailDocument document, EmailBody? body = null) {
        body ??= document.Body;
        MimeRelatedResourceReferences? references = null;
        foreach (EmailAttachment attachment in document.Attachments) {
            if (attachment.IsMimeAttachment) attachment.IsInline = false;
            if (attachment.IsMimeAttachment || attachment.IsInline) continue;
            if (IsPlacedInRichText(body, attachment)) attachment.IsInline = true;
            else if (HasIdentity(attachment)) attachment.IsInline = attachment.IsMimeRelated || attachment.IsHidden ||
                (references ??= new MimeRelatedResourceReferences(body.Html)).Contains(attachment);
        }
    }

    /// <summary>Whether only the body tells the role of an attachment.</summary>
    internal static bool DependsOnBody(EmailAttachment attachment) => !attachment.IsMimeAttachment && !attachment.IsInline &&
        (attachment.RenderingPosition >= 0 || HasIdentity(attachment) && !attachment.IsHidden && !attachment.IsMimeRelated);

    /// <summary>
    /// A rich-text body shows a picture or an object at its rendering position. Of any other file it shows only the icon, and a
    /// position says nothing for other bodies.
    /// </summary>
    private static bool IsPlacedInRichText(EmailBody body, EmailAttachment attachment) =>
        attachment.RenderingPosition >= 0 && body.Rtf != null && body.Html == null && !attachment.IsContactPhoto &&
        (attachment.MapiAttachMethod == OleObject || IsPicture(attachment.ContentType) ||
            !string.IsNullOrEmpty(attachment.FileName) && IsPicture(EmailAttachmentContentTypes.FromFileName(attachment.FileName!)));

    private static bool IsPicture(string? contentType) =>
        contentType?.TrimStart().StartsWith("image/", StringComparison.OrdinalIgnoreCase) == true;

    /// <summary>Reads what the MAPI properties of an attachment say on their own.</summary>
    internal static void ReadProperties(EmailAttachment attachment) {
        MapiPropertyBag mapi = attachment.Mapi;
        attachment.IsInline |= ((mapi.GetNullableValue(MapiKnownProperties.PidTag.AttachFlags) ?? 0) & RenderedInBody) != 0;
        attachment.IsMimeAttachment = "attachment".Equals(
            mapi.GetValueOrDefault(ContentDispositionField)?.Trim(), StringComparison.OrdinalIgnoreCase);
        if (mapi.GetValueOrDefault(ContentTypeField) is not { Length: > 0 } field) return;
        MimeValue contentType = ParseField(field);
        // Another program can have changed the type alone. Parameters of the former type no longer belong to it.
        if (!IsTypeOf(attachment, contentType)) return;
        foreach (KeyValuePair<string, string> parameter in contentType.Parameters) {
            if (!parameter.Key.Equals("name", StringComparison.OrdinalIgnoreCase)) {
                attachment.ContentTypeParameters[parameter.Key] = parameter.Value;
            }
        }
    }

    /// <summary>Whether the MIME part of an attachment says the same as one of the mail fields that Outlook kept for it.</summary>
    internal static bool IsCarriedByPart(EmailAttachment attachment, MapiNamedProperty name, object? value) {
        if (value is not string field) return false;
        if (ContentTypeField.Name!.Equals(name)) return IsTypeOf(attachment, ParseField(field));
        return ContentDispositionField.Name!.Equals(name) &&
            ParseField(field).Value.Equals(attachment.IsInline ? "inline" : "attachment", StringComparison.OrdinalIgnoreCase);
    }

    private static MimeValue ParseField(string field) =>
        MimeValueParser.Parse(field, string.Empty, new List<EmailDiagnostic>(), "attachment");

    private static bool IsTypeOf(EmailAttachment attachment, MimeValue contentType) =>
        contentType.Value.Equals(attachment.ContentType?.Trim(), StringComparison.OrdinalIgnoreCase);

    internal static void WriteProperties(EmailAttachment attachment, MsgPropertyBuilder properties) {
        properties.Set(MapiKnownProperties.PidTag.AttachFlags, attachment.IsInline ? RenderedInBody : 0);
        // Outlook shows a hidden attachment only through the body, which can refer to it by one of its identifiers.
        properties.Set(MapiKnownProperties.PidTag.AttachmentHidden,
            attachment.IsHidden || attachment.IsInline && HasIdentity(attachment));
        // Only an attachment that a reader could take for a body resource needs its declared role.
        properties.Set(ContentDispositionField,
            attachment.IsMimeAttachment && !attachment.IsInline && (HasIdentity(attachment) || attachment.RenderingPosition >= 0) ? "attachment" : null);
        properties.Set(ContentTypeField, FormatContentType(attachment));
    }

    internal static bool HasIdentity(EmailAttachment attachment) =>
        !string.IsNullOrWhiteSpace(attachment.ContentId) || !string.IsNullOrWhiteSpace(attachment.ContentLocation);

    private static string? FormatContentType(EmailAttachment attachment) {
        if (attachment.ContentTypeParameters.Count == 0 || string.IsNullOrWhiteSpace(attachment.ContentType)) return null;
        var result = new StringBuilder(attachment.ContentType!.Trim());
        foreach (KeyValuePair<string, string> parameter in attachment.ContentTypeParameters) {
            result.Append("; ").Append(parameter.Key).Append("=\"")
                .Append(MimeHeaderSafety.SanitizeValue(parameter.Value).Replace("\\", "\\\\").Replace("\"", "\\\"")).Append('"');
        }
        return result.ToString();
    }

    private static MapiPropertyKey<string> CreateHeaderKey(string name) =>
        new MapiPropertyKey<string>(name, MapiPropertySets.InternetHeaders, name, MapiPropertyType.Unicode, MapiPropertyType.String8);
}
