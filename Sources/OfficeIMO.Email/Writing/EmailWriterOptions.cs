namespace OfficeIMO.Email;

/// <summary>Immutable policy for deterministic email serialization.</summary>
public sealed class EmailWriterOptions {
    /// <summary>Default deterministic writer policy.</summary>
    public static EmailWriterOptions Default { get; } = new EmailWriterOptions();

    /// <summary>Creates writer options.</summary>
    public EmailWriterOptions(bool usePreservedRawSource = false, bool includeBccHeader = false,
        int base64LineLength = 76, int maxNestedMessageDepth = 16,
        long maxOutputBytes = 512L * 1024L * 1024L)
        : this(EmailConversionLossPolicy.Block, usePreservedRawSource, includeBccHeader, base64LineLength,
            maxNestedMessageDepth, maxOutputBytes) { }

    /// <summary>Creates writer options with an explicit semantic-loss policy.</summary>
    public EmailWriterOptions(EmailConversionLossPolicy conversionLossPolicy,
        bool usePreservedRawSource = false, bool includeBccHeader = false,
        int base64LineLength = 76, int maxNestedMessageDepth = 16,
        long maxOutputBytes = 512L * 1024L * 1024L)
        : this(OfficeSignatureMutationPolicy.BlockSave, conversionLossPolicy, usePreservedRawSource,
            includeBccHeader, base64LineLength, maxNestedMessageDepth, maxOutputBytes) { }

    /// <summary>Creates writer options with an explicit policy for transport signatures invalidated by regeneration.</summary>
    public EmailWriterOptions(OfficeSignatureMutationPolicy signatureMutationPolicy,
        EmailConversionLossPolicy conversionLossPolicy = EmailConversionLossPolicy.Block,
        bool usePreservedRawSource = false, bool includeBccHeader = false,
        int base64LineLength = 76, int maxNestedMessageDepth = 16,
        long maxOutputBytes = 512L * 1024L * 1024L) {
        if (!Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), signatureMutationPolicy))
            throw new ArgumentOutOfRangeException(nameof(signatureMutationPolicy));
        if (base64LineLength < 4 || base64LineLength > 998 || base64LineLength % 4 != 0) {
            throw new ArgumentOutOfRangeException(nameof(base64LineLength), "Base64 line length must be a multiple of four from 4 through 996.");
        }
        ArgumentOutOfRangeException.ThrowIfNegative(maxNestedMessageDepth);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxOutputBytes);
        UsePreservedRawSource = usePreservedRawSource;
        IncludeBccHeader = includeBccHeader;
        Base64LineLength = base64LineLength;
        MaxNestedMessageDepth = maxNestedMessageDepth;
        MaxOutputBytes = maxOutputBytes;
        ConversionLossPolicy = conversionLossPolicy;
        SignatureMutationPolicy = signatureMutationPolicy;
    }

    /// <summary>Whether to reuse the preserved source for unchanged artifacts and eligible EML subject-only edits.</summary>
    public bool UsePreservedRawSource { get; }

    /// <summary>Whether Bcc recipients are written into the message header.</summary>
    public bool IncludeBccHeader { get; }

    /// <summary>Maximum encoded characters on one Base64 body line.</summary>
    public int Base64LineLength { get; }

    /// <summary>Maximum embedded-message write depth.</summary>
    public int MaxNestedMessageDepth { get; }

    /// <summary>Maximum serialized artifact size.</summary>
    public long MaxOutputBytes { get; }

    /// <summary>Policy applied when the requested format cannot preserve known message semantics.</summary>
    public EmailConversionLossPolicy ConversionLossPolicy { get; }

    /// <summary>
    /// Policy for DKIM, DomainKey, and ARC headers when serializing regenerated content. Defaults to blocking.
    /// This does not verify signatures or authorize rewriting a protected S/MIME wrapper.
    /// </summary>
    public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; }

    // Archive migration can keep readable content when an envelope field has no SMTP representation.
    internal bool RequirePortableMailboxAddresses { get; init; }
}
