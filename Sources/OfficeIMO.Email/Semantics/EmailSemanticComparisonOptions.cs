namespace OfficeIMO.Email;

/// <summary>Limits and policies for semantic fingerprinting and comparison.</summary>
public sealed class EmailSemanticComparisonOptions {
    private byte[]? _digestKey;

    internal static EmailSemanticComparisonOptions Defaults { get; } = new EmailSemanticComparisonOptions();


    /// <summary>Representation profile being compared.</summary>
    public EmailSemanticComparisonProfile Profile { get; set; } = EmailSemanticComparisonProfile.Migration;

    /// <summary>
    /// Optional HMAC key of at least 16 bytes. Supply a caller-owned random secret before persisting fingerprints of private
    /// content. The key is copied on set and on get, and is never exposed by the resulting fingerprint.
    /// </summary>
    public byte[]? DigestKey {
        get => _digestKey == null ? null : (byte[])_digestKey.Clone();
        set => _digestKey = value == null ? null : (byte[])value.Clone();
    }

    /// <summary>True when fingerprints use HMAC-SHA-256 rather than unkeyed SHA-256.</summary>
    public bool UsesKeyedDigest => _digestKey != null;

    /// <summary>Whether decoded attachment content participates in comparison.</summary>
    public bool IncludeAttachmentContent { get; set; } = true;
    /// <summary>Whether loaded embedded documents participate in comparison.</summary>
    public bool IncludeEmbeddedMessageContent { get; set; } = true;

    /// <summary>Maximum decoded bytes hashed for one attachment.</summary>
    public long MaxAttachmentBytes { get; set; } = 8L * 1024 * 1024 * 1024;

    /// <summary>Maximum decoded attachment bytes hashed across one root document.</summary>
    public long MaxTotalAttachmentBytes { get; set; } = 64L * 1024 * 1024 * 1024;

    /// <summary>Maximum embedded-message recursion depth.</summary>
    public int MaxEmbeddedMessageDepth { get; set; } = 32;

    /// <summary>Maximum detailed differences retained by one comparison report.</summary>
    public int MaxDifferences { get; set; } = 10_000;

    internal byte[]? CopyDigestKey() => _digestKey == null ? null : (byte[])_digestKey.Clone();

    internal EmailSemanticComparisonOptions Copy() {
        var copy = (EmailSemanticComparisonOptions)MemberwiseClone();
        copy._digestKey = CopyDigestKey();
        return copy;
    }

    internal EmailSemanticComparisonOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxAttachmentBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalAttachmentBytes);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxEmbeddedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxDifferences);
        if (_digestKey != null && _digestKey.Length < 16) {
            throw new ArgumentException("A semantic HMAC key must contain at least 16 bytes.", nameof(DigestKey));
        }
        return this;
    }

}
