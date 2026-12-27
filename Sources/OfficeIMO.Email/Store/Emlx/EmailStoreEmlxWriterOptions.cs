using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for writing Apple Mail EMLX files.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> covers the message and its metadata trailer, and
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> the complete file. Of the shared settings on <see cref="MessageOptions"/>, only
/// its <see cref="OfficeOutputOptions.MaxOutputBytes"/> counts here: it limits the message inside the file.
/// </remarks>
internal sealed class EmailStoreEmlxWriterOptions : OfficeOutputOptions {
    /// <summary>Creates EMLX writer options with the defaults.</summary>
    public EmailStoreEmlxWriterOptions() => UseDefaultLossPolicy(OfficeLossPolicy.Fail);

    /// <summary>EML settings for the message inside the file.</summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Whether an Apple property-list metadata trailer is written. Defaults to true.</summary>
    public bool IncludeMetadata { get; set; } = true;

    /// <summary>
    /// Maximum retained property-list value depth, measured from the root dictionary at depth zero.
    /// The default matches <see cref="EmailStoreReaderOptions.MaxBTreeDepth"/>.
    /// </summary>
    public int MaxMetadataDepth { get; set; } = 32;

    /// <summary>
    /// Maximum dictionary entries and array elements written in the property-list metadata trailer.
    /// The default matches <see cref="EmailStoreReaderOptions.MaxPropertiesPerItem"/>.
    /// </summary>
    public int MaxMetadataProperties { get; set; } = 16_384;

    /// <summary>Creates an independent copy, including the message settings.</summary>
    public EmailStoreEmlxWriterOptions Clone() => (EmailStoreEmlxWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreEmlxWriterOptions {
            MessageOptions = MessageOptions?.Clone()!,
            IncludeMetadata = IncludeMetadata,
            MaxMetadataDepth = MaxMetadataDepth,
            MaxMetadataProperties = MaxMetadataProperties
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("EMLX");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMetadataDepth, nameof(MaxMetadataDepth));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMetadataProperties, nameof(MaxMetadataProperties));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The EMLX writer settings for a message save.</summary>
    internal static EmailStoreEmlxWriterOptions From(EmailSaveOptions save) {
        EmailSaveOptions message = save.Clone();
        message.Format = null;
        message.OnReport = null;
        message.Progress = null;
        var options = new EmailStoreEmlxWriterOptions {
            FileConflict = save.FileConflict,
            MaxOutputBytes = save.MaxOutputBytes,
            MessageOptions = message,
            IncludeMetadata = save.IncludeEmlxMetadata,
            MaxMetadataDepth = save.MaxEmlxMetadataDepth,
            MaxMetadataProperties = save.MaxEmlxMetadataProperties
        };
        save.CopyLossPolicyTo(options);
        return options;
    }

    /// <summary>The validated copy one writer works with.</summary>
    internal static EmailStoreEmlxWriterOptions Snapshot(EmailStoreEmlxWriterOptions? options) {
        EmailStoreEmlxWriterOptions copy = options?.Clone() ?? new EmailStoreEmlxWriterOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
