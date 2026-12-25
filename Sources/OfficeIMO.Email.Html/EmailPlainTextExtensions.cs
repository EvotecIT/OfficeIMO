namespace OfficeIMO.Email;

/// <summary>Returns the message body as plain text, whichever form the message has it in.</summary>
public static class EmailPlainTextExtensions {
    /// <summary>
    /// Gets the plain-text body, or the text of the HTML or RTF body when there is none. Returns an empty string for a message
    /// without a body. Lines end with a line feed, links keep their text but not their address, and nothing is downloaded.
    /// </summary>
    /// <param name="document">The message to read. It is not changed.</param>
    /// <param name="options">
    /// Limits and what to leave out, such as quoted replies and signatures. Without options only the shared limit for untrusted
    /// HTML applies.
    /// </param>
    /// <remarks>Use <see cref="EmailIndexText.Create"/> to cut long text off instead, or to get the quoted and signature regions.</remarks>
    /// <exception cref="OfficeLimitExceededException">The body is larger than a limit allows. The text is never cut off silently.</exception>
    public static string ToPlainText(this EmailDocument document, EmailIndexTextOptions? options = null) {
        ArgumentNullException.ThrowIfNull(document);
        if (options == null) {
            int maximum = HtmlLoadOptions.UntrustedDefaults.Limits.MaxInputCharacters ?? int.MaxValue;
            options = new EmailIndexTextOptions { MaxSourceCharsacters = maximum, MaxProjectionCharsacters = maximum, MaxTextCharacters = maximum };
        }
        EmailIndexTextResult result = EmailIndexText.Create(document, options);
        if (result.Truncated) {
            throw new OfficeLimitExceededException(OfficeLimitOwners.Email, nameof(EmailIndexTextOptions.MaxTextCharacters), options.MaxTextCharacters,
                message: "The plain text of the email body exceeds MaxTextCharacters.");
        }
        return result.SelectedText;
    }
}
