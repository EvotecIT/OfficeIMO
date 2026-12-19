using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Settings for exporting each selected item to its own EML, MSG, OFT or TNEF file.</summary>
/// <remarks>
/// By default every message is written and the report lists what its format could not hold. Under <see cref="OfficeLossPolicy.Fail"/>
/// a message that would lose content is not written, and the export ends with an <see cref="OfficeConversionException"/> that carries the report.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole export and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreExportOptions() {
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Destination format: EML (the default), MSG, OFT or TNEF.</summary>
    public EmailFileFormat Format { get; set; } = EmailFileFormat.Eml;

    /// <summary>Which source items are exported.</summary>
    public EmailStoreSelection Selection { get; set; } = new EmailStoreSelection();

    /// <summary>Directory layout, manifest and failure handling.</summary>
    public EmailStoreOutput Output { get; set; } = new EmailStoreOutput();

    /// <summary>
    /// Settings for each message. The export's own loss policy, file conflict and progress settings replace the ones here, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> here limits one message.
    /// </summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreExportOptions Clone() => (EmailStoreExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreExportOptions {
            Format = Format,
            Selection = Selection?.Clone()!,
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
        ValidateFormat(Format, nameof(Format));
        ArgumentNullException.ThrowIfNull(Selection, nameof(Selection));
        Selection.Validate();
        ArgumentNullException.ThrowIfNull(Output, nameof(Output));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The message format check shared by the directory exports.</summary>
    internal static void ValidateFormat(EmailFileFormat format, string name) {
        if (format != EmailFileFormat.Eml && format != EmailFileFormat.OutlookMsg &&
            format != EmailFileFormat.OutlookTemplate && format != EmailFileFormat.Tnef)
            throw new ArgumentException("Store directory export supports EML, MSG, OFT, or TNEF output.", name);
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreExportOptions Snapshot(EmailStoreExportOptions? options) {
        EmailStoreExportOptions copy = options?.Clone() ?? new EmailStoreExportOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
