using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for exporting selected items into one mbox file.</summary>
/// <remarks>
/// By default every message is written and the report lists what mbox could not hold. Under <see cref="OfficeLossPolicy.Fail"/> any
/// loss throws an <see cref="OfficeConversionException"/> that carries the report, and the destination stays as it was.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole export and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreMboxExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreMboxExportOptions() {
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Items to export. Defaults to the normal items of every folder.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope();

    /// <summary>Maximum items attempted. There is no limit by default; an export that stops at the limit reports that it was truncated.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Escaping convention to write. Defaults to <see cref="MboxVariant.Mboxrd"/>.</summary>
    public MboxVariant MboxVariant { get; set; } = MboxVariant.Mboxrd;

    /// <summary>Whether later items are attempted after one fails to read or convert. Defaults to true.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>
    /// Settings for each message. The export's own loss policy, file conflict and progress settings replace the ones here, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> here limits one message.
    /// </summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreMboxExportOptions Clone() => (EmailStoreMboxExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreMboxExportOptions {
            Scope = Scope?.Clone()!,
            MaxItems = MaxItems,
            MboxVariant = MboxVariant,
            ContinueOnError = ContinueOnError,
            MessageOptions = MessageOptions?.Clone()!
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Mailbox");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        EmailMailboxSaveOptions.ValidateVariant(MboxVariant, nameof(MboxVariant));
        EmailStoreScope.Require(Scope, "Store export");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreMboxExportOptions Snapshot(EmailStoreMboxExportOptions? options) {
        EmailStoreMboxExportOptions copy = options?.Clone() ?? new EmailStoreMboxExportOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
