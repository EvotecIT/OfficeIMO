using OfficeIMO.Html;

namespace OfficeIMO.Email;

/// <summary>HTML-backed email image-export options.</summary>
/// <remarks>
/// Inline MIME resources share the HTML renderer's limits: <see cref="HtmlRenderOptions.MaxResourceCount"/>,
/// <see cref="HtmlRenderOptions.MaxResourceBytes"/> and <see cref="HtmlRenderOptions.MaxTotalResourceBytes"/>. Network
/// references in the body are kept only when <see cref="HtmlRenderOptions.ResourceResolver"/> is set, and then only those that
/// <see cref="HtmlRenderOptions.ResourceUrlPolicy"/> admits are passed to it; without a resolver they are removed.
/// <see cref="OfficeOutputOptions.Culture"/> formats the message date, in the time zone it was sent from; null writes it in UTC.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailImageExportOptions : HtmlRenderOptions {
    /// <summary>Creates a continuous message preview; paged output remains available through the shared mode setting.</summary>
    public EmailImageExportOptions() => Mode = HtmlRenderMode.Continuous;

    /// <summary>Renders subject, sender, recipients, and date above the message body.</summary>
    public bool IncludeMessageHeaders { get; set; } = true;

    /// <summary>Uses the HTML body when available before falling back to RTF or plain text.</summary>
    public bool PreferHtmlBody { get; set; } = true;

    /// <summary>Allows MIME related attachments to satisfy content-id and content-location image references.</summary>
    public bool IncludeInlineResources { get; set; } = true;

    /// <inheritdoc />
    internal override bool FormatsCultureValues => true;

    /// <summary>Creates an independent copy of these settings, including nested options. Values are validated when an export uses them.</summary>
    public new EmailImageExportOptions Clone() => (EmailImageExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        EmailImageExportOptions clone = CopyTo(new EmailImageExportOptions());
        clone.IncludeMessageHeaders = IncludeMessageHeaders;
        clone.PreferHtmlBody = PreferHtmlBody;
        clone.IncludeInlineResources = IncludeInlineResources;
        return clone;
    }
}
