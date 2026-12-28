namespace OfficeIMO.Email;

/// <summary>Settings for writing one message as EML, MSG, OFT, TNEF or Apple Mail EMLX.</summary>
/// <remarks>
/// Known semantic loss blocks the output by default. With <see cref="OfficeLossPolicy.Report"/> the message is written and each
/// loss is a warning in the result. Writers that return an <see cref="EmailSaveReport"/> report a blocked message there instead
/// of throwing; <see cref="EmailDocument"/> saves throw. A writer works on its own validated copy of these settings.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailSaveOptions : OfficeOutputOptions {
    /// <summary>Creates writer options with the defaults.</summary>
    public EmailSaveOptions() => UseDefaultLossPolicy(OfficeLossPolicy.Fail);

    /// <summary>
    /// Gets or sets the format to write, or null to take it from the file extension and write EML to streams and bytes.
    /// </summary>
    public EmailFileFormat? Format { get; set; }

    /// <summary>
    /// Whether to reuse the preserved source for unchanged artifacts and eligible EML subject-only edits. An unchanged signed or
    /// encrypted message uses the source it was loaded with in any case, because writing it again breaks its signature.
    /// </summary>
    public bool PreserveRawSource { get; set; }

    /// <summary>Whether Bcc recipients are written into the message header.</summary>
    public bool IncludeBccHeader { get; set; }

    /// <summary>Maximum encoded characters on one Base64 body line: a multiple of four from 4 through 996. Defaults to 76.</summary>
    public int Base64LineLength { get; set; } = 76;

    /// <summary>Maximum embedded-message write depth. Defaults to 16.</summary>
    public int MaxNestedMessageDepth { get; set; } = 16;

    /// <summary>
    /// What happens to DKIM, DomainKeys and ARC signatures that no longer match the written message. With null, the default, they are
    /// removed with a warning, unless you set <see cref="OfficeOutputOptions.LossPolicy"/> to <see cref="OfficeLossPolicy.Fail"/>,
    /// which refuses the message. A policy set here counts under every loss policy.
    /// </summary>
    /// <remarks>
    /// MSG, OFT and TNEF files keep the signatures as a record of the received header, unless you choose
    /// <see cref="OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures"/>. This setting does not verify signatures, and it
    /// does not allow writing an S/MIME or PGP message in a way that breaks its signature.
    /// </remarks>
    public OfficeSignatureMutationPolicy? SignatureMutationPolicy { get; set; }

    /// <summary>The policy for one output, which is the only place that decides what an unset policy means.</summary>
    internal OfficeSignatureMutationPolicy GetSignaturePolicy(bool writesMime) => SignatureMutationPolicy ??
        (!writesMime || HasLossPolicy && LossPolicy == OfficeLossPolicy.Fail
            ? OfficeSignatureMutationPolicy.BlockSave
            : OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures);

    /// <summary>Whether an EMLX file gets its Apple property-list metadata trailer. Defaults to true. Other formats ignore it.</summary>
    public bool IncludeEmlxMetadata { get; set; } = true;

    /// <summary>Maximum nesting depth of the EMLX metadata trailer, counted from its root dictionary. Defaults to 32.</summary>
    public int MaxEmlxMetadataDepth { get; set; } = 32;

    /// <summary>Maximum dictionary entries and array elements in the EMLX metadata trailer. Defaults to 16,384.</summary>
    public int MaxEmlxMetadataProperties { get; set; } = 16_384;

    // Archive migration can keep readable content when an envelope field has no SMTP representation.
    internal bool RequirePortableMailboxAddresses { get; set; }

    // A container that would change the received bytes needs the message written again.
    internal bool IgnoresSource { get; set; }

    // An mboxo or mboxcl reader takes the ">" of a ">From " line for an escape, so an attached message with one has to be encoded.
    internal bool EncodesQuotedFromLines { get; set; }

    // A mailbox file ends every line with LF, so text with other line ends has to be encoded.
    internal bool EncodesLineEnds { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public EmailSaveOptions Clone() => (EmailSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailSaveOptions {
            Format = Format,
            PreserveRawSource = PreserveRawSource,
            IncludeBccHeader = IncludeBccHeader,
            Base64LineLength = Base64LineLength,
            MaxNestedMessageDepth = MaxNestedMessageDepth,
            SignatureMutationPolicy = SignatureMutationPolicy,
            IncludeEmlxMetadata = IncludeEmlxMetadata,
            MaxEmlxMetadataDepth = MaxEmlxMetadataDepth,
            MaxEmlxMetadataProperties = MaxEmlxMetadataProperties,
            RequirePortableMailboxAddresses = RequirePortableMailboxAddresses,
            IgnoresSource = IgnoresSource,
            EncodesQuotedFromLines = EncodesQuotedFromLines,
            EncodesLineEnds = EncodesLineEnds
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Email");
        if (Format is not null and not (EmailFileFormat.Eml or EmailFileFormat.OutlookMsg or EmailFileFormat.OutlookTemplate or EmailFileFormat.Tnef or EmailFileFormat.Emlx))
            throw new ArgumentOutOfRangeException(nameof(Format), Format, "A message can be saved as EML, MSG, OFT, TNEF or EMLX.");
        if (SignatureMutationPolicy is { } policy && !Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), policy))
            throw new ArgumentOutOfRangeException(nameof(SignatureMutationPolicy));
        if (Base64LineLength < 4 || Base64LineLength > 996 || Base64LineLength % 4 != 0)
            throw new ArgumentOutOfRangeException(nameof(Base64LineLength), "Base64 line length must be a multiple of four from 4 through 996.");
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEmlxMetadataDepth, nameof(MaxEmlxMetadataDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEmlxMetadataProperties, nameof(MaxEmlxMetadataProperties));
    }

    /// <summary>The validated copy one writer works with.</summary>
    internal static EmailSaveOptions Snapshot(EmailSaveOptions? options) {
        EmailSaveOptions copy = options?.Clone() ?? new EmailSaveOptions();
        copy.Validate();
        return copy;
    }

    /// <summary>
    /// Takes the loss policy of the container the message goes into, which also owns the file and the progress. When that is only the
    /// default <see cref="OfficeLossPolicy.Fail"/>, the same policy that the caller chose for the messages still counts as chosen.
    /// </summary>
    internal void UseContainer(OfficeOutputOptions container) {
        bool keepsChoice = HasLossPolicy && !container.HasLossPolicy && LossPolicy == OfficeLossPolicy.Fail && container.LossPolicy == OfficeLossPolicy.Fail;
        if (!keepsChoice) container.CopyLossPolicyTo(this);
        FileConflict = OfficeFileConflictPolicy.Replace;
        Progress = null;
    }
}
