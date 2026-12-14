namespace OfficeIMO.OpenDocument;

/// <summary>Classifies why an encrypted OpenDocument package could not be processed.</summary>
public enum OdfEncryptionFailureReason {
    /// <summary>The package uses an encryption profile that this version does not implement.</summary>
    UnsupportedProfile,
    /// <summary>The encryption metadata or encrypted payload is malformed.</summary>
    InvalidEncryptedPackage,
    /// <summary>Saving would remove source encryption without explicit authorization.</summary>
    PreservationRequired
}
