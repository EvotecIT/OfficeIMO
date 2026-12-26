using OfficeIMO.Security;

namespace OfficeIMO.Email;

/// <summary>Optional inputs and limits of <see cref="EmailDocument.ExplainAsync"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailExplanationOptions {
    /// <summary>
    /// Supplies DKIM and ARC public keys. Set it together with <see cref="SignatureVerifier"/> to verify signatures; without
    /// them only the results stated by header fields are reported. OfficeIMO makes no network requests of its own.
    /// </summary>
    public IEmailDkimKeyResolver? KeyResolver { get; set; }

    /// <summary>Checks signatures, for example <c>OfficeIMO.Security.OfficeSecurityProvider.Default</c>.</summary>
    public IOfficePublicKeySignatureVerifier? SignatureVerifier { get; set; }

    /// <summary>Policy and limits of the DKIM and ARC verification.</summary>
    public EmailAuthenticationOptions Authentication { get; set; } = new EmailAuthenticationOptions();

    /// <summary>
    /// Reads links and hidden text from the HTML body, for example <c>EmailHtmlInspector</c> from OfficeIMO.Email.Html.
    /// Without one, only links in the plain-text body are checked.
    /// </summary>
    public IEmailHtmlInspector? HtmlInspector { get; set; }

    /// <summary>Delay between two servers from which a hop is reported as slow. The default is one hour.</summary>
    public TimeSpan SlowHopThreshold { get; set; } = TimeSpan.FromHours(1);

    /// <summary>Maximum Received header fields read, newest first.</summary>
    public int MaxDeliveryHops { get; set; } = 100;

    /// <summary>Maximum Authentication-Results and ARC-Authentication-Results header fields read, newest first.</summary>
    public int MaxAuthenticationHeaders { get; set; } = 50;

    /// <summary>Maximum characters of an HTML or plain-text body checked. A longer body is not checked.</summary>
    public int MaxBodyCharacters { get; set; } = 1000000;

    /// <summary>Maximum links checked in each body.</summary>
    public int MaxLinks { get; set; } = 1000;

    /// <summary>Maximum attachments checked.</summary>
    public int MaxAttachments { get; set; } = 200;

    /// <summary>Maximum size of an Office file or archive searched for macros. Larger ones are only recognized by their first bytes.</summary>
    public long MaxAttachmentBytes { get; set; } = 32L * 1024 * 1024;

    /// <summary>Maximum findings reported for each area.</summary>
    public int MaxFindingsPerArea { get; set; } = 200;

    internal void Validate() {
        ArgumentNullException.ThrowIfNull(Authentication);
        Authentication.Validate();
        if ((KeyResolver == null) != (SignatureVerifier == null)) {
            throw new ArgumentException("Set KeyResolver and SignatureVerifier together to verify signatures.");
        }
        if (SlowHopThreshold <= TimeSpan.Zero) throw new ArgumentOutOfRangeException(nameof(SlowHopThreshold));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDeliveryHops);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAuthenticationHeaders);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxBodyCharacters);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxLinks);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachments);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachmentBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxFindingsPerArea);
    }
}
