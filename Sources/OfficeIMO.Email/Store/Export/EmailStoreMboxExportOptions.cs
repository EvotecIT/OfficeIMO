using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for exporting selected items into one mbox file.</summary>
/// <remarks>
/// Under <see cref="OfficeLossPolicy.Fail"/> a mailbox with any reported loss is not committed; the report lists each loss.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole export and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreMboxExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreMboxExportOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Which source items are exported.</summary>
    public EmailStoreSelection Selection { get; set; } = new EmailStoreSelection();

    /// <summary>Escaping convention to write. Defaults to <see cref="MboxVariant.Mboxrd"/>.</summary>
    public MboxVariant Variant { get; set; } = MboxVariant.Mboxrd;

    /// <summary>Whether later items are attempted after one fails to read or convert. Defaults to true.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>
    /// Settings for each message. The export's own loss policy, file conflict and progress settings replace the ones here, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> here limits one message.
    /// </summary>
    public EmailWriterOptions MessageOptions { get; set; } = new EmailWriterOptions();

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreMboxExportOptions Clone() => (EmailStoreMboxExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreMboxExportOptions {
            Selection = Selection?.Clone()!,
            Variant = Variant,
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
        EmailMailboxWriterOptions.ValidateVariant(Variant, nameof(Variant));
        ArgumentNullException.ThrowIfNull(Selection, nameof(Selection));
        Selection.Validate();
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
