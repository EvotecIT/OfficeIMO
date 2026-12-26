namespace OfficeIMO.Email;

/// <summary>Settings for a reply or forward draft. Nothing is sent.</summary>
[PowerForge.Fluent.Fluent]
public class EmailCompositionOptions {
    /// <summary>Additional SMTP addresses to exclude from replies, alongside the composing sender.</summary>
    public IList<string> OwnAddresses { get; } = new List<string>();
    /// <summary>Whether to quote the original below the text.</summary>
    public bool QuoteOriginal { get; set; } = true;
    /// <summary>What stands above the quotation: by default who wrote a message and when in a reply, and its details in a forward.</summary>
    public EmailQuoteHeader QuoteHeader { get; set; }
    /// <summary>The words added to the subject and above the quotation, such as "Re:" and "From:". Change them for another language.</summary>
    public EmailQuoteWording Wording { get; set; } = new EmailQuoteWording();
    /// <summary>
    /// Whether a forward takes the attachments of the original with it. Replies never do. Inline pictures become ordinary
    /// attachments, because the quotation does not show them. Content is shared, so keep the original open until the draft is saved.
    /// </summary>
    public bool IncludeAttachments { get; set; }
    /// <summary>Maximum quoted UTF-16 code units; truncation preserves Unicode scalar boundaries.</summary>
    public int MaxQuoteCharacters { get; set; } = 256 * 1024;
    /// <summary>Maximum threading identifiers retained. The first one and the most recent ones stay, including the immediate parent.</summary>
    public int MaxReferences { get; set; } = 100;
    /// <summary>Optional draft timestamp; UTC now is used when omitted.</summary>
    public DateTimeOffset? Date { get; set; }
}

/// <summary>A new independent draft and evidence about recipient or quotation choices.</summary>
public sealed class EmailCompositionResult {
    internal EmailCompositionResult(EmailDocument document, IReadOnlyList<EmailDiagnostic> diagnostics) {
        Document = document; Diagnostics = diagnostics;
    }
    /// <summary>Composed draft. Source headers, signatures and MAPI metadata are not copied. Attachments go
    /// into a meeting update, and into a forward with <see cref="EmailCompositionOptions.IncludeAttachments"/>.</summary>
    public EmailDocument Document { get; }
    /// <summary>Unresolved recipients, missing plain text, omitted attachments, and bounded quotation/threading decisions.</summary>
    public IReadOnlyList<EmailDiagnostic> Diagnostics { get; }
}
