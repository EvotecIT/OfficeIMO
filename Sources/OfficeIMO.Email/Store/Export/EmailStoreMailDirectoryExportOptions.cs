using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Native directory layout produced by a store export.</summary>
public enum EmailStoreMailDirectoryFormat {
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
public sealed class EmailStoreMailDirectoryExportOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreMailDirectoryExportOptions() {
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Destination directory format. Defaults to <see cref="EmailStoreMailDirectoryFormat.Maildir"/>.</summary>
    public EmailStoreMailDirectoryFormat Format { get; set; }

    /// <summary>Items to export. Defaults to the normal items of every folder.</summary>
    public EmailStoreScope Scope { get; set; } = new EmailStoreScope();

    /// <summary>Maximum items attempted. There is no limit by default; an export that stops at the limit reports that it was truncated.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Whether the source folder hierarchy is represented in destination directories. Defaults to true.</summary>
    public bool PreserveFolderHierarchy { get; set; } = true;

    /// <summary>Whether a tab-separated preservation manifest is written after the export. Defaults to true.</summary>
    public bool WriteManifest { get; set; } = true;

    /// <summary>Whether later items are attempted after one fails to read or write. Defaults to true.</summary>
    public bool ContinueOnError { get; set; } = true;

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
    public EmailStoreMailDirectoryExportOptions Clone() => (EmailStoreMailDirectoryExportOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreMailDirectoryExportOptions {
            Format = Format,
            Scope = Scope?.Clone()!,
            MaxItems = MaxItems,
            PreserveFolderHierarchy = PreserveFolderHierarchy,
            WriteManifest = WriteManifest,
            ContinueOnError = ContinueOnError,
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
        if (!Enum.IsDefined(typeof(EmailStoreMailDirectoryFormat), Format)) throw new ArgumentOutOfRangeException(nameof(Format));
        EmailStoreScope.Require(Scope, "Store export");
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreMailDirectoryExportOptions Snapshot(EmailStoreMailDirectoryExportOptions? options) {
        EmailStoreMailDirectoryExportOptions copy = options?.Clone() ?? new EmailStoreMailDirectoryExportOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
