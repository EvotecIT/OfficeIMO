using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for exporting items that are only recoverable from source indexes.</summary>
/// <remarks>
/// By default every readable message is written and the report lists what its format could not hold. Under <see cref="OfficeLossPolicy.Fail"/>
/// a message that would lose content is not written, and the export ends with an <see cref="OfficeConversionException"/> that carries the report.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole export and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreRecoveryExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreRecoveryExportOptions() {
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Bounds and folder scope used to discover indexed orphans.</summary>
    public EmailStoreRecoveryOptions DiscoveryOptions { get; set; } = new EmailStoreRecoveryOptions();

    /// <summary>Destination format: EML, MSG, OFT or TNEF. MSG is the default because it keeps Outlook and MAPI semantics.</summary>
    public EmailFileFormat Format { get; set; } = EmailFileFormat.OutlookMsg;

    /// <summary>Directory layout, manifest and failure handling.</summary>
    public EmailStoreOutput Output { get; set; } = new EmailStoreOutput();

    /// <summary>
    /// Settings for each message. The export's own loss policy, file conflict and progress settings replace the ones here, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> here limits one message.
    /// </summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreRecoveryExportOptions Clone() => (EmailStoreRecoveryExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreRecoveryExportOptions {
            DiscoveryOptions = DiscoveryOptions?.Clone()!,
            Format = Format,
            Output = Output?.Clone()!,
            MessageOptions = MessageOptions?.Clone()!
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Email store");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        EmailStoreExportOptions.ValidateFormat(Format, nameof(Format));
        ArgumentNullException.ThrowIfNull(DiscoveryOptions, nameof(DiscoveryOptions));
        ArgumentNullException.ThrowIfNull(Output, nameof(Output));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreRecoveryExportOptions Snapshot(EmailStoreRecoveryExportOptions? options) {
        EmailStoreRecoveryExportOptions copy = options?.Clone() ?? new EmailStoreRecoveryExportOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
