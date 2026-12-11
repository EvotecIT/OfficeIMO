using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Email;

/// <summary>Settings for rendering one email message as a styled PDF.</summary>
/// <remarks>
/// Inline MIME resources share the limits on <see cref="Pdf"/> (<c>MaxResourceCount</c>, <c>MaxResourceBytes</c> and
/// <c>MaxTotalResourceBytes</c>). Network references in the body are kept only when <see cref="Pdf"/> has a
/// <c>ResourceResolver</c>; without one they are removed.
/// </remarks>
public sealed class EmailPdfExportOptions {
    private HtmlPdfExportOptions _pdf = new();

    /// <summary>Renders subject, sender, recipients, and date above the message body.</summary>
    public bool IncludeMessageHeaders { get; set; } = true;

    /// <summary>Lists file attachments with their content type and size below the message body. Inline body images are not listed.</summary>
    public bool IncludeAttachmentList { get; set; } = true;

    /// <summary>Uses the HTML body when available before falling back to RTF or plain text.</summary>
    public bool PreferHtmlBody { get; set; } = true;

    /// <summary>Allows MIME related attachments to satisfy content-id and content-location image references.</summary>
    public bool IncludeInlineResources { get; set; } = true;

    /// <summary>Page, font, resource and PDF document settings for the HTML-to-PDF renderer.</summary>
    public HtmlPdfExportOptions Pdf {
        get => _pdf;
        set => _pdf = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent options snapshot.</summary>
    public EmailPdfExportOptions Clone() => new() {
        IncludeMessageHeaders = IncludeMessageHeaders,
        IncludeAttachmentList = IncludeAttachmentList,
        PreferHtmlBody = PreferHtmlBody,
        IncludeInlineResources = IncludeInlineResources,
        Pdf = Pdf.Clone()
    };
}
