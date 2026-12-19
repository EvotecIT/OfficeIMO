using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Native directory layout produced by a store export.</summary>
public enum EmailStoreNativeDirectoryFormat {
    /// <summary>Maildir folders containing tmp, new, and cur directories.</summary>
    Maildir = 0,
    /// <summary>Apple Mail EMLX files arranged by source folder.</summary>
    Emlx = 1
}

/// <summary>Settings for exporting selected items to a Maildir or EMLX directory tree.</summary>
/// <remarks>
/// By default every message is written and the report lists what its format could not hold. Under <see cref="OfficeLossPolicy.Fail"/>
/// a message that would lose content is not written, and the export ends with an <see cref="OfficeConversionException"/> that carries the report.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole export and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreNativeDirectoryExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreNativeDirectoryExportOptions() {
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Destination directory format. Defaults to <see cref="EmailStoreNativeDirectoryFormat.Maildir"/>.</summary>
    public EmailStoreNativeDirectoryFormat Format { get; set; }

    /// <summary>Which source items are exported.</summary>
    public EmailStoreSelection Selection { get; set; } = new EmailStoreSelection();

    /// <summary>Directory layout, manifest and failure handling.</summary>
    public EmailStoreOutput Output { get; set; } = new EmailStoreOutput();

    /// <summary>
    /// Settings for each message. The export's own loss policy, file conflict and progress settings replace the ones here, and
    /// <see cref="OfficeOutputOptions.MaxOutputBytes"/> here limits one message.
    /// </summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Whether EMLX files carry an Apple property-list metadata trailer. Defaults to true; Maildir has no such trailer.</summary>
    public bool IncludeEmlxMetadata { get; set; } = true;

    /// <summary>Skips items listed under search folders, which only reference messages stored elsewhere.</summary>
    internal bool SkipSearchFolders { get; set; }

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreNativeDirectoryExportOptions Clone() => (EmailStoreNativeDirectoryExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreNativeDirectoryExportOptions {
            Format = Format,
            Selection = Selection?.Clone()!,
            Output = Output?.Clone()!,
            MessageOptions = MessageOptions?.Clone()!,
            IncludeEmlxMetadata = IncludeEmlxMetadata,
            SkipSearchFolders = SkipSearchFolders
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Email store");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        if (!Enum.IsDefined(typeof(EmailStoreNativeDirectoryFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
        ArgumentNullException.ThrowIfNull(Selection, nameof(Selection));
        Selection.Validate();
        ArgumentNullException.ThrowIfNull(Output, nameof(Output));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreNativeDirectoryExportOptions Snapshot(EmailStoreNativeDirectoryExportOptions? options) {
        EmailStoreNativeDirectoryExportOptions copy = options?.Clone() ?? new EmailStoreNativeDirectoryExportOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
