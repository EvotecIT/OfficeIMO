namespace OfficeIMO.Email;

/// <summary>Settings for an attachment added to a message.</summary>
public sealed class EmailAttachmentOptions {
    /// <summary>Declared MIME content type, or null to take it from the file name.</summary>
    public string? ContentType { get; set; }

    /// <summary>Whether the attachment is shown inline, for example an image the HTML body references.</summary>
    public bool IsInline { get; set; }

    /// <summary>Content-ID the HTML body uses to reference the attachment, such as <c>logo</c> for <c>cid:logo</c>.</summary>
    public string? ContentId { get; set; }
}
