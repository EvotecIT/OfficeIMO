namespace OfficeIMO.Email;

/// <summary>Settings for writing one message as EML, MSG, OFT or TNEF.</summary>
/// <remarks>
/// Known semantic loss blocks the output by default. With <see cref="OfficeLossPolicy.Report"/> the message is written and each
/// loss is a warning in the result. Writers that return an <see cref="EmailWriteResult"/> report a blocked message there instead
/// of throwing; <see cref="EmailDocument"/> saves throw. A writer works on its own validated copy of these settings.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailWriterOptions : OfficeOutputOptions {
    /// <summary>Creates writer options with the defaults.</summary>
    public EmailWriterOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>Whether to reuse the preserved source for unchanged artifacts and eligible EML subject-only edits.</summary>
    public bool PreserveRawSource { get; set; }

    /// <summary>Whether Bcc recipients are written into the message header.</summary>
    public bool IncludeBccHeader { get; set; }

    /// <summary>Maximum encoded characters on one Base64 body line: a multiple of four from 4 through 996. Defaults to 76.</summary>
    public int Base64LineLength { get; set; } = 76;

    /// <summary>Maximum embedded-message write depth. Defaults to 16.</summary>
    public int MaxNestedMessageDepth { get; set; } = 16;

    /// <summary>
    /// Policy for DKIM, DomainKey, and ARC headers when serializing regenerated content. Defaults to blocking.
    /// This does not verify signatures or authorize rewriting a protected S/MIME wrapper.
    /// </summary>
    public OfficeSignatureMutationPolicy SignatureMutationPolicy { get; set; } = OfficeSignatureMutationPolicy.BlockSave;

    // Archive migration can keep readable content when an envelope field has no SMTP representation.
    internal bool RequirePortableMailboxAddresses { get; set; }

    /// <summary>Creates an independent copy.</summary>
    public EmailWriterOptions Clone() => (EmailWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailWriterOptions {
            PreserveRawSource = PreserveRawSource,
            IncludeBccHeader = IncludeBccHeader,
            Base64LineLength = Base64LineLength,
            MaxNestedMessageDepth = MaxNestedMessageDepth,
            SignatureMutationPolicy = SignatureMutationPolicy,
            RequirePortableMailboxAddresses = RequirePortableMailboxAddresses
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Email");
        if (!Enum.IsDefined(typeof(OfficeSignatureMutationPolicy), SignatureMutationPolicy))
            throw new ArgumentOutOfRangeException(nameof(SignatureMutationPolicy));
        if (Base64LineLength < 4 || Base64LineLength > 996 || Base64LineLength % 4 != 0)
            throw new ArgumentOutOfRangeException(nameof(Base64LineLength), "Base64 line length must be a multiple of four from 4 through 996.");
        ArgumentOutOfRangeException.ThrowIfNegative(MaxNestedMessageDepth, nameof(MaxNestedMessageDepth));
    }

    /// <summary>The validated copy one writer works with.</summary>
    internal static EmailWriterOptions Snapshot(EmailWriterOptions? options) {
        EmailWriterOptions copy = options?.Clone() ?? new EmailWriterOptions();
        copy.Validate();
        return copy;
    }

    /// <summary>Takes the loss policy of the container the message goes into, which also owns the file and the progress.</summary>
    internal void UseContainer(OfficeOutputOptions container) {
        LossPolicy = container.LossPolicy;
        FileConflict = OfficeFileConflictPolicy.Replace;
        Progress = null;
    }
}
