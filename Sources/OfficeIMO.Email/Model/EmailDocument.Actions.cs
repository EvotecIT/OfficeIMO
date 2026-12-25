namespace OfficeIMO.Email;

public sealed partial class EmailDocument {
    private EmailDocumentSecurity? _security;

    /// <summary>Signing, encryption, decryption and signature checks for this message.</summary>
    public EmailDocumentSecurity Security => Volatile.Read(ref _security) ??
        LazyInitializer.EnsureInitialized(ref _security, () => new EmailDocumentSecurity(this))!;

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
}
