using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Output, limit, and scope policy for recovering items from a damaged DBX or OLM source.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreSalvageOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreSalvageOptions() {
        FileConflict = OfficeFileConflictPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Requested output format, or null for the source's native preservation format.</summary>
    public EmailFileFormat? Format { get; set; }
    /// <summary>Whether a provenance manifest is written.</summary>
    public bool WriteManifest { get; set; } = true;
    /// <summary>Maximum item outcomes produced before recovery stops.</summary>
    public int MaxRecoveredItems { get; set; } = 10_000;
    /// <summary>Whether unreferenced DBX fragment chains that start with a message header are recovered.</summary>
    public bool IncludeUnindexedFragmentChains { get; set; } = true;
    /// <summary>Source bounds applied while scanning, decoding, and projecting recovered data.</summary>
    public EmailStoreReaderOptions ReaderOptions { get; set; } = new EmailStoreReaderOptions();
    /// <summary>
    /// Settings for each message. The salvage's own loss policy, file conflict and progress settings replace the ones here, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> here limits one message.
    /// </summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreSalvageOptions Clone() => (EmailStoreSalvageOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EmailStoreSalvageOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        copy.ReaderOptions = ReaderOptions?.Clone()!;
        copy.MessageOptions = MessageOptions?.Clone()!;
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Salvage");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        if (Format.HasValue) EmailStoreExportOptions.ValidateFormat(Format.Value, nameof(Format));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxRecoveredItems, nameof(MaxRecoveredItems));
        ArgumentNullException.ThrowIfNull(ReaderOptions, nameof(ReaderOptions));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The validated copy one operation works with.</summary>
    internal static EmailStoreSalvageOptions Snapshot(EmailStoreSalvageOptions? options) {
        EmailStoreSalvageOptions copy = options?.Clone() ?? new EmailStoreSalvageOptions();
        copy.Validate();
        copy.ReaderOptions = copy.ReaderOptions.Validated();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
