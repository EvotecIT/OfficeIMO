using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Destination layout for a whole-mailbox conversion.</summary>
public enum EmailStoreMailboxFormat {
    /// <summary>
    /// One mbox file per source folder, laid out as nested <c>Name.mbox/mbox</c> directories so the folder tree
    /// stays visible and the result can be reopened as a mailbox directory.
    /// </summary>
    Mbox = 0,
    /// <summary>Maildir folders (<c>cur</c>, <c>new</c>, <c>tmp</c>) that follow the source folder tree.</summary>
    Maildir = 1
}

/// <summary>Settings for <see cref="EmailStoreConverter.ConvertMailbox(string, string, EmailStoreMailboxFormat, EmailStoreReaderOptions?, EmailStoreMailboxConversionOptions?, CancellationToken)"/>.</summary>
/// <remarks>
/// <see cref="OfficeLossPolicy.Fail"/> refuses messages that would lose content and discards the staged output when any loss is
/// reported. <see cref="OfficeLossPolicy.Report"/> writes what the destination can hold, removes DKIM and ARC signatures that the
/// regenerated message would invalidate, commits the output and keeps every loss in the report. The destination directory must be
/// new or empty whatever <see cref="OfficeOutputOptions.FileConflict"/> says.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole conversion and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreMailboxConversionOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreMailboxConversionOptions() {
        LossPolicy = OfficeLossPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Whether later messages are attempted after one fails to convert. Defaults to true.</summary>
    public bool ContinueOnError { get; set; } = true;

    /// <summary>Maximum messages attempted across all folders. There is no limit by default.</summary>
    public int MaxItems { get; set; } = int.MaxValue;

    /// <summary>Whether Maildir output carries the preservation manifest with received times and flags. Mbox output keeps them in message headers instead.</summary>
    public bool WriteMaildirManifest { get; set; } = true;

    /// <summary>Escaping convention for mbox output. Defaults to <see cref="MboxVariant.Mboxrd"/>.</summary>
    public MboxVariant MboxVariant { get; set; } = MboxVariant.Mboxrd;

    internal EmailWriterOptions CreateMessageOptions() => new EmailWriterOptions {
        LossPolicy = LossPolicy,
        SignatureMutationPolicy = LossPolicy == OfficeLossPolicy.Fail
            ? OfficeSignatureMutationPolicy.BlockSave
            : OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures,
        // An archive keeps Bcc recipients (sent items carry them); dropping them is a transport default.
        IncludeBccHeader = true
    };

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreMailboxConversionOptions Clone() => (EmailStoreMailboxConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailStoreMailboxConversionOptions {
            ContinueOnError = ContinueOnError,
            MaxItems = MaxItems,
            WriteMaildirManifest = WriteMaildirManifest,
            MboxVariant = MboxVariant
        };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Mailbox");
        OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        EmailMailboxWriterOptions.ValidateVariant(MboxVariant, nameof(MboxVariant));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreMailboxConversionOptions Snapshot(EmailStoreMailboxConversionOptions? options) {
        EmailStoreMailboxConversionOptions copy = options?.Clone() ?? new EmailStoreMailboxConversionOptions();
        copy.Validate();
        return copy;
    }
}
