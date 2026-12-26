using OfficeIMO.Core.Internal;

namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
    private EmailDocumentSecurity? _security;

    /// <summary>Signing, encryption, decryption and signature checks for this message.</summary>
    public EmailDocumentSecurity Security => Volatile.Read(ref _security) ??
        LazyInitializer.EnsureInitialized(ref _security, () => new EmailDocumentSecurity(this))!;

    /// <summary>
    /// Creates a reply to the Reply-To recipients, or to the sender when there are none. It quotes the plain-text body; the
    /// OfficeIMO.Email.Html package has <c>ReplyAsHtml</c>. The diagnostics name what could not be used, such as an address
    /// without an SMTP form.
    /// </summary>
    /// <param name="from">Who replies. This address is left out of the recipients.</param>
    /// <param name="text">The text of the reply.</param>
    /// <param name="options">Quotation, own addresses and date, or null for the defaults.</param>
    public EmailCompositionResult Reply(EmailAddress from, string text, EmailCompositionOptions? options = null) =>
        EmailComposer.Reply(this, from, text, options);

    /// <summary>Creates a reply to the sender and all To and Cc recipients, without your own addresses and without duplicates.</summary>
    /// <inheritdoc cref="Reply" path="/param"/>
    public EmailCompositionResult ReplyAll(EmailAddress from, string text, EmailCompositionOptions? options = null) =>
        EmailComposer.ReplyAll(this, from, text, options);

    /// <summary>
    /// Creates a forward without recipients. Add them before saving, and set
    /// <see cref="EmailCompositionOptions.IncludeAttachments"/> to take the attachments along.
    /// </summary>
    /// <param name="from">Who forwards.</param>
    /// <param name="text">The text above the quoted message.</param>
    /// <param name="options">Quotation, attachments and date, or null for the defaults.</param>
    public EmailCompositionResult Forward(EmailAddress from, string text, EmailCompositionOptions? options = null) =>
        EmailComposer.Forward(this, from, text, options);

    /// <summary>
    /// Explains this message or store item offline: how it travelled, what authenticates it, and what stands out about its
    /// sender, links, hidden text and attachments. The message is not changed and nothing is opened, run or downloaded.
    /// Attached messages are not explained; call this on their <see cref="EmailAttachment.EmbeddedDocument"/> instead.
    /// </summary>
    /// <param name="options">Keys and an HTML inspector that enable further checks, and limits; or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the checks.</param>
    public Task<EmailExplanation> ExplainAsync(EmailExplanationOptions? options = null, CancellationToken cancellationToken = default) =>
        EmailExplainer.ExplainAsync(this, options, cancellationToken);

    /// <summary>
    /// Creates an independent message to share, with only the selected metadata and attachments, a plain-text body and a list
    /// of what was left out. Review the kept body and attachments before sharing them.
    /// </summary>
    /// <param name="options">Fields to keep and replacements, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the copy.</param>
    public EmailShareCopyResult CreateShareCopy(EmailShareCopyOptions? options = null, CancellationToken cancellationToken = default) =>
        EmailShareCopy.Create(this, options, cancellationToken);

    /// <summary>
    /// Exports this appointment, meeting or task as an iCalendar document. An item read from a calendar and not changed gives
    /// that calendar again. The report goes to <see cref="OfficeOutputOptions.OnReport"/>.
    /// </summary>
    /// <param name="options">Limits and loss policy, or null for the defaults, which refuse to lose content.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <exception cref="ArgumentException">This message is not an appointment, meeting or task.</exception>
    /// <exception cref="OfficeConversionException">iCalendar cannot hold all of the content and the loss policy is Fail.</exception>
    public IcsDocument ToCalendar(EmailPortableContentOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            EmailPortableContentExportResult<IcsDocument> result = EmailPortableContentExport.ToCalendar(this, options, cancellationToken);
            report = result.Report;
            return result.Document;
        });

    /// <summary>
    /// Exports this contact as a vCard document. A contact read from a vCard and not changed gives that card again. The report
    /// goes to <see cref="OfficeOutputOptions.OnReport"/>.
    /// </summary>
    /// <param name="options">Limits and loss policy, or null for the defaults, which refuse to lose content.</param>
    /// <param name="cancellationToken">Cancels the export.</param>
    /// <exception cref="ArgumentException">This message is not a contact, or it is a distribution list.</exception>
    /// <exception cref="OfficeConversionException">A vCard cannot hold all of the content and the loss policy is Fail.</exception>
    public VCardDocument ToVCard(EmailPortableContentOptions? options = null, CancellationToken cancellationToken = default) =>
        OfficeReportDelivery.Run(options, (out OfficeConversionReport report) => {
            EmailPortableContentExportResult<VCardDocument> result = EmailPortableContentExport.ToVCard(this, options, cancellationToken);
            report = result.Report;
            return result.Document;
        });
}
