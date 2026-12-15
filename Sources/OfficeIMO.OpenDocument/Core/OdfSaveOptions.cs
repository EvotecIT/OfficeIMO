namespace OfficeIMO.OpenDocument;

/// <summary>Controls OpenDocument serialization.</summary>
/// <remarks>
/// A package save keeps or rewrites every source entry. Entries it removes come from the caller's own edits or from an explicit
/// <see cref="SignatureHandling"/> or <see cref="EncryptionHandling"/> choice and are listed in the save report, so
/// <see cref="OfficeOutputOptions.LossPolicy"/> (default <see cref="OfficeLossPolicy.Fail"/>) has nothing to block. A flat XML save
/// can't carry entries such as thumbnails, signatures or embedded objects; <see cref="OfficeLossPolicy.Fail"/> refuses it before
/// anything is written, and <see cref="OfficeLossPolicy.Report"/> writes it and lists them in the report.
/// <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves and <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits
/// the written package. OpenDocument saves report no progress and format no culture-dependent values, so
/// <see cref="OfficeOutputOptions.Progress"/> and <see cref="OfficeOutputOptions.Culture"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class OdfSaveOptions : OfficeOutputOptions {
    /// <summary>Creates save options that refuse loss.</summary>
    public OdfSaveOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>
    /// The form written to a stream or returned as bytes: a ZIP package (the default) or flat XML. A path save follows the path's
    /// extension instead: .fodt, .fods, .fodp and .fodg write flat XML, every other OpenDocument extension writes a package.
    /// </summary>
    public OdfFileFormat Format { get; set; } = OdfFileFormat.Package;

    /// <summary>Compatibility profile used for versioned output.</summary>
    public OdfCompatibilityProfile CompatibilityProfile { get; set; } = OdfCompatibilityProfile.Odf14;

    /// <summary>Controls changed signed-document behavior.</summary>
    public OdfSignatureHandling SignatureHandling { get; set; } = OdfSignatureHandling.RejectInvalidation;

    /// <summary>Encryption settings for the output package. Null writes an unencrypted package.</summary>
    /// <remarks>
    /// Supplying these settings writes the interoperable ODF AES-256-CBC/PBKDF2 profile. An encrypted source
    /// requires either these settings or an explicit <see cref="EncryptionHandling"/> value of
    /// <see cref="OdfEncryptionHandling.Remove"/> so protection cannot be removed accidentally.
    /// </remarks>
    public OdfEncryptionOptions? Encryption { get; set; }

    /// <summary>Controls whether encryption may be removed from a package that was encrypted when loaded.</summary>
    public OdfEncryptionHandling EncryptionHandling { get; set; } = OdfEncryptionHandling.Preserve;

    /// <summary>Use stable timestamps and ordinal entry ordering after preserved source entries.</summary>
    public bool Deterministic { get; set; } = true;

    /// <summary>Creates an independent copy, including the encryption settings.</summary>
    public OdfSaveOptions Clone() => (OdfSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (OdfSaveOptions)MemberwiseClone();
        copy.Encryption = Encryption == null ? null : new OdfEncryptionOptions { Password = Encryption.Password, IterationCount = Encryption.IterationCount };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("OpenDocument");
        if (Progress != null) throw new ArgumentException("OpenDocument saves report no progress, so Progress must stay null.", nameof(Progress));
        if (!Enum.IsDefined(typeof(OdfFileFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
        if (!Enum.IsDefined(typeof(OdfCompatibilityProfile), CompatibilityProfile)) throw new ArgumentOutOfRangeException(nameof(CompatibilityProfile));
        if (!Enum.IsDefined(typeof(OdfSignatureHandling), SignatureHandling)) throw new ArgumentOutOfRangeException(nameof(SignatureHandling));
        if (!Enum.IsDefined(typeof(OdfEncryptionHandling), EncryptionHandling)) throw new ArgumentOutOfRangeException(nameof(EncryptionHandling));
        if (Encryption == null) return;
        if (EncryptionHandling == OdfEncryptionHandling.Remove)
            throw new ArgumentException("Encryption and EncryptionHandling.Remove cannot be requested together.", nameof(Encryption));
        byte[] startKey = OdfPasswordEncryption.CreateStartKey(Encryption.Password);
        Array.Clear(startKey, 0, startKey.Length);
        OdfPasswordEncryption.ValidateIterationCount(Encryption.IterationCount);
    }

    /// <summary>The validated copy one save works on.</summary>
    internal static OdfSaveOptions Snapshot(OdfSaveOptions? options) {
        OdfSaveOptions copy = options?.Clone() ?? new OdfSaveOptions();
        copy.Validate();
        return copy;
    }
}
