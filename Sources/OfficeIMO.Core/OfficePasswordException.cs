namespace OfficeIMO;

/// <summary>Why a protected file could not be opened.</summary>
public enum OfficePasswordFailureReason {
    /// <summary>The file or the part being read is encrypted and no password was supplied.</summary>
    Required = 0,
    /// <summary>The supplied password does not open the file or the part being read.</summary>
    Incorrect = 1
}

/// <summary>
/// Thrown by every format when a file needs a password to open, or when the supplied password is wrong. Ask for a password and
/// load again. An encryption method the library does not support throws <see cref="NotSupportedException"/> instead.
/// </summary>
public sealed class OfficePasswordException : IOException {
    /// <summary>Creates a password failure.</summary>
    /// <param name="owner">The component that read the file, such as <c>pdf</c>, <c>word</c> or <c>archives</c>.</param>
    /// <param name="reason">Whether a password is missing or wrong.</param>
    /// <param name="message">The message. <see langword="null"/> uses a message for the reason.</param>
    /// <param name="innerException">The failure this one translates, if any.</param>
    /// <param name="item">The protected item inside the file, such as an archive member, when the whole file is not protected.</param>
    public OfficePasswordException(string owner, OfficePasswordFailureReason reason, string? message = null,
        Exception? innerException = null, string? item = null)
        : base(message ?? (reason == OfficePasswordFailureReason.Required
            ? "The file is encrypted. Supply its password to open it." : "The password is incorrect."), innerException) {
        ArgumentException.ThrowIfNullOrWhiteSpace(owner);
        Owner = owner;
        Reason = reason;
        Item = item;
    }

    /// <summary>Gets the component that read the file. It uses the same names as <see cref="OfficeLimitExceededException.Owner"/>.</summary>
    public string Owner { get; }

    /// <summary>Gets whether a password is missing or wrong.</summary>
    /// <remarks>
    /// Some formats cannot tell a wrong password from damaged encrypted content: ZIP files with ZipCrypto, and 7z files. They
    /// report <see cref="OfficePasswordFailureReason.Incorrect"/> for both.
    /// </remarks>
    public OfficePasswordFailureReason Reason { get; }

    /// <summary>Gets the protected item inside the file, such as an archive member, or <see langword="null"/> for the file itself.</summary>
    public string? Item { get; }
}
