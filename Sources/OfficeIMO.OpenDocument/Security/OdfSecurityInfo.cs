namespace OfficeIMO.OpenDocument;

/// <summary>Describes password protection associated with the current OpenDocument package.</summary>
public sealed class OdfSecurityInfo {
    internal OdfSecurityInfo(bool sourceIsEncrypted) {
        SourceIsEncrypted = sourceIsEncrypted;
    }

    /// <summary>Whether the current package is encrypted. Independent copies, byte serialization and flat XML output leave this state unchanged.</summary>
    public bool SourceIsEncrypted { get; }

    /// <summary>Encryption profile implemented for password-protected ODF packages.</summary>
    public string SupportedProfile => "AES-256-CBC / PBKDF2-HMAC-SHA1 / SHA-256 start key / SHA-256-1K checksum";
}
