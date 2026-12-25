namespace OfficeIMO.Email;

/// <summary>What the HTML package adds to a message: its body as text or safe HTML, and copies made from either.</summary>
public static class EmailHtmlExtensions {
    /// <summary>
    /// Turns the HTML, RTF or plain-text body into one safe HTML document and lists the resources it uses. Nothing is downloaded.
    /// </summary>
    /// <param name="document">The message to read. It is not changed.</param>
    /// <param name="options">Which body to prefer, resource rules and limits, or null for the defaults.</param>
    public static EmailBodyProjectionResult ProjectBody(this EmailDocument document, EmailBodyProjectionOptions? options = null) =>
        EmailBodyProjection.Create(document, options);

    /// <summary>
    /// Creates text for a search index, with the quoted and signature regions marked. Text over the limit is cut off and
    /// reported. The regions are a careful guess, not proof of who wrote what.
    /// </summary>
    /// <param name="document">The message to read. It is not changed.</param>
    /// <param name="options">Limits and what to leave out, or null for the defaults.</param>
    public static EmailIndexTextResult CreateIndexText(this EmailDocument document, EmailIndexTextOptions? options = null) =>
        EmailIndexText.Create(document, options);

    /// <summary>
    /// Creates a copy to share like <see cref="EmailDocument.CreateShareCopy"/>, taking the text from the HTML or RTF body when
    /// there is no plain one. No markup or resource address is kept. Review the text before sharing it.
    /// </summary>
    /// <param name="document">The message to copy. It is not changed.</param>
    /// <param name="options">Fields to keep and replacements, or null for the defaults.</param>
    /// <param name="bodyOptions">Limits for reading the body, or null for the defaults.</param>
    /// <param name="cleanupSelection">Findings of a content safety check to remove from the HTML body first.</param>
    /// <param name="cancellationToken">Cancels the copy.</param>
    public static EmailHtmlShareCopyResult CreateHtmlShareCopy(this EmailDocument document, EmailShareCopyOptions? options = null,
        EmailIndexTextOptions? bodyOptions = null, ContentSafety.OfficeContentCleanupSelection? cleanupSelection = null,
        CancellationToken cancellationToken = default) =>
        EmailHtmlShareCopy.Create(document, options, bodyOptions, cleanupSelection, cancellationToken);

    /// <summary>
    /// Gets the plain-text body, or the text of the HTML or RTF body when there is none. Returns an empty string for a message
    /// without a body. Lines end with a line feed, links keep their text but not their address, and nothing is downloaded.
    /// </summary>
    /// <param name="document">The message to read. It is not changed.</param>
    /// <param name="options">
    /// Limits and what to leave out, such as quoted replies and signatures. Without options only the shared limit for untrusted
    /// HTML applies.
    /// </param>
    /// <remarks>Use <see cref="CreateIndexText"/> to cut long text off instead, or to get the quoted and signature regions.</remarks>
    /// <exception cref="OfficeLimitExceededException">The body is larger than a limit allows. The text is never cut off silently.</exception>
    public static string ToPlainText(this EmailDocument document, EmailIndexTextOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        if (options == null) {
            int maximum = HtmlLoadOptions.UntrustedDefaults.Limits.MaxInputCharacters ?? int.MaxValue;
            options = new EmailIndexTextOptions { MaxSourceCharacters = maximum, MaxProjectionCharacters = maximum, MaxTextCharacters = maximum };
        }
        EmailIndexTextResult result = EmailIndexText.Create(document, options);
        if (result.Truncated) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, nameof(EmailIndexTextOptions.MaxTextCharacters), options.MaxTextCharacters,
                message: "The plain text of the email body exceeds MaxTextCharacters.");
        }
        return result.SelectedText;
    }
}
