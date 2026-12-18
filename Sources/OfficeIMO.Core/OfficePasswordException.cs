namespace OfficeIMO;

/// <summary>Why a protected file could not be opened.</summary>
public enum OfficePasswordFailureReason {
    /// <summary>The file or the part being read is encrypted and no password was supplied.</summary>
    Required = 0,
    /// <summary>The supplied password does not open the file or the part being read.</summary>
    Incorrect = 1,
    /// <summary>The file is encrypted for certificate recipients and no recipient certificate was supplied.</summary>
    CertificateRequired = 2,
    /// <summary>None of the supplied certificates is a recipient of the file.</summary>
    CertificateNotRecipient = 3,
    /// <summary>A supplied certificate matches a recipient but could not decrypt it, for example because its private key is missing.</summary>
    CertificateRejected = 4
}

/// <summary>
/// Thrown by every format when a file needs a password or recipient certificate to open, or when the supplied one does not open it.
/// <see cref="Reason"/> says which credential is missing or wrong; supply it and load again. An encryption method the library does
/// not support throws <see cref="NotSupportedException"/> instead.
/// </summary>
public sealed class OfficePasswordException : IOException {
    /// <summary>Creates a password failure.</summary>
    /// <param name="owner">The component that read the file, such as <c>pdf</c>, <c>word</c> or <c>archives</c>.</param>
    /// <param name="reason">Which credential is missing or wrong.</param>
    /// <param name="message">The message. <see langword="null"/> uses a message for the reason.</param>
    /// <param name="innerException">The failure this one translates, if any.</param>
    /// <param name="item">The protected item inside the file, such as an archive member, when the whole file is not protected.</param>
    public OfficePasswordException(string owner, OfficePasswordFailureReason reason, string? message = null,
        Exception? innerException = null, string? item = null)
        : base(message ?? DefaultMessage(reason), innerException) {
        ArgumentException.ThrowIfNullOrWhiteSpace(owner);
        Owner = owner;
        Reason = reason;
        Item = item;
    }

    /// <summary>Gets the component that read the file. It uses the same names as <see cref="OfficeLimitExceededException.Owner"/>.</summary>
    public string Owner { get; }

    /// <summary>Gets which credential is missing or wrong.</summary>
    /// <remarks>
    /// Some formats cannot tell a wrong password from damaged encrypted content: ZIP files with ZipCrypto, and 7z files. They
    /// report <see cref="OfficePasswordFailureReason.Incorrect"/> for both.
    /// </remarks>
    public OfficePasswordFailureReason Reason { get; }

    /// <summary>Gets the protected item inside the file, such as an archive member, or <see langword="null"/> for the file itself.</summary>
    public string? Item { get; }

    /// <summary>Gets whether a password, rather than a recipient certificate, would open the file.</summary>
    public bool IsPasswordFailure => Reason is OfficePasswordFailureReason.Required or OfficePasswordFailureReason.Incorrect;

    private static string DefaultMessage(OfficePasswordFailureReason reason) => reason switch {
        OfficePasswordFailureReason.Required => "The file is encrypted. Supply its password to open it.",
        OfficePasswordFailureReason.Incorrect => "The password is incorrect.",
        OfficePasswordFailureReason.CertificateRequired => "The file is encrypted for certificate recipients. Supply a recipient certificate to open it.",
        OfficePasswordFailureReason.CertificateNotRecipient => "None of the supplied certificates is a recipient of the file.",
        _ => "A supplied recipient certificate could not open the file."
    };
}
