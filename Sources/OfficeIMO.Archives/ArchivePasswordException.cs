namespace OfficeIMO.Archives;

/// <summary>An encrypted archive or member could not be opened because its password was missing or rejected.</summary>
/// <remarks>Derives from <see cref="IOException"/>, like <see cref="ArchiveCorruptionException"/>. Traditional ZipCrypto
/// carries only a one-byte password check, so a wrong password can also surface after decoding, as a checksum
/// mismatch. 7z AES also uses unkeyed CRCs. In both formats a decoded integrity failure can be caused by either
/// an incorrect password or damaged encrypted content.</remarks>
public sealed class ArchivePasswordException : IOException {
    /// <summary>Creates the exception for <paramref name="entryName"/>.</summary>
    /// <param name="entryName">The member name as stored in the archive.</param>
    /// <param name="passwordSupplied">Whether a password was supplied.</param>
    /// <param name="message">The error message.</param>
    public ArchivePasswordException(string entryName, bool passwordSupplied, string message)
        : this(entryName, passwordSupplied, message, null) {
    }

    /// <summary>Creates the exception with the error that caused it.</summary>
    /// <param name="entryName">The member name as stored in the archive.</param>
    /// <param name="passwordSupplied">Whether a password was supplied.</param>
    /// <param name="message">The error message.</param>
    /// <param name="innerException">The error that caused this one, or null.</param>
    public ArchivePasswordException(string entryName, bool passwordSupplied, string message, Exception? innerException)
        : base(message, innerException) {
        EntryName = entryName ?? throw new ArgumentNullException(nameof(entryName));
        PasswordSupplied = passwordSupplied;
    }

    /// <summary>The stored member name, or an empty string when the archive headers require a password.</summary>
    public string EntryName { get; }

    /// <summary>True when the supplied password was rejected. False when no password was supplied.</summary>
    public bool PasswordSupplied { get; }
}
