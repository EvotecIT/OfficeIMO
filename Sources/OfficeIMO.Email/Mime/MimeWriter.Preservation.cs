namespace OfficeIMO.Email;

internal static partial class MimeWriter {
    internal static bool CanPreservePartHeaders(EmailAttachment attachment) =>
        attachment.PreserveMimeHeadersOnWrite && attachment.MimeHeaders.Count > 0 &&
        (attachment.EmbeddedDocument == null || attachment.Content != null || attachment.ContentSource != null ||
         EmailAttachmentStreamScope.HasStagedContent(attachment));

    /// <summary>True when the part is written from its retained payload, so an embedded message is not regenerated.</summary>
    internal static bool WritesRetainedPart(EmailAttachment attachment) =>
        CanPreservePartHeaders(attachment) || WritesUndecodedContent(attachment) || attachment.WritesOriginalMessage;

    /// <summary>An unchanged part that could not be decoded is written back in its original transfer encoding.</summary>
    internal static bool WritesUndecodedContent(EmailAttachment attachment) =>
        !CanPreservePartHeaders(attachment) && !string.IsNullOrWhiteSpace(attachment.MimeTransferEncoding) &&
        attachment.HasUndecodedContent && attachment.HasUneditedUndecodedMessage;
}
