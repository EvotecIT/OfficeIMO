using OfficeIMO.Html.Pdf;

namespace OfficeIMO.Email;

/// <summary>Settings for rendering one email message as a styled PDF.</summary>
/// <remarks>
/// Inline MIME resources share the limits on <see cref="HtmlPdfOptions"/> (<c>MaxResourceCount</c>, <c>MaxResourceBytes</c>
/// and <c>MaxTotalResourceBytes</c>). Network references in the body are kept only when <see cref="HtmlPdfOptions"/> has a
/// <c>ResourceResolver</c>; without one they are removed. <see cref="OfficeOutputOptions.LossPolicy"/> defaults to
/// <see cref="OfficeLossPolicy.Report"/> and is the one loss switch for the call; it covers the body projection as well as
/// the HTML-to-PDF rendering. <see cref="OfficeOutputOptions.Culture"/>
/// formats the message date, in the time zone it was sent from, and the attachment sizes; null writes them invariantly with
/// the date in UTC. Email to PDF reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailPdfExportOptions : OfficeOutputOptions {
    private HtmlPdfExportOptions _htmlPdfOptions = new();

    /// <summary>Renders subject, sender, recipients, and date above the message body.</summary>
    public bool IncludeMessageHeaders { get; set; } = true;

    /// <summary>Lists file attachments with their content type and size below the message body. Inline body images are not listed.</summary>
    public bool IncludeAttachmentList { get; set; } = true;

    /// <summary>Uses the HTML body when available before falling back to RTF or plain text.</summary>
    public bool PreferHtmlBody { get; set; } = true;

    /// <summary>Allows MIME related attachments to satisfy content-id and content-location image references.</summary>
    public bool IncludeInlineResources { get; set; } = true;

    /// <summary>
    /// Page, font, resource and PDF document settings for the HTML-to-PDF renderer. The loss policy, file conflict, culture,
    /// progress and output byte limit of these email options apply to the whole call and replace the values set here.
    /// </summary>
    public HtmlPdfExportOptions HtmlPdfOptions {
        get => _htmlPdfOptions;
        set => _htmlPdfOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Creates an independent copy of these settings.</summary>
    public EmailPdfExportOptions Clone() => (EmailPdfExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailPdfExportOptions {
            IncludeMessageHeaders = IncludeMessageHeaders,
            IncludeAttachmentList = IncludeAttachmentList,
            PreferHtmlBody = PreferHtmlBody,
            IncludeInlineResources = IncludeInlineResources,
            HtmlPdfOptions = HtmlPdfOptions.Clone()
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Email to PDF reports no progress, so Progress must stay null.", nameof(Progress));
        HtmlPdfOptions.Validate();
    }

    /// <summary>The validated copy one conversion works on, with this call's shared settings on the rendering options.</summary>
    internal static EmailPdfExportOptions CreateEffective(EmailPdfExportOptions? options) {
        EmailPdfExportOptions effective = (options ?? new EmailPdfExportOptions()).Clone();
        effective.CopyOutputOptionsTo(effective.HtmlPdfOptions);
        // The message header and attachment list are written here; the HTML renderer has no values to format.
        effective.HtmlPdfOptions.Culture = null;
        effective.Validate();
        return effective;
    }
}
