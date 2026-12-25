using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Destination layout of a whole-store export.</summary>
internal enum EmailStoreMailboxFormat {
    Mbox,
    Maildir,
    ZimbraTgz
}

/// <summary>Settings for <see cref="EmailStore.SaveAsMboxTree"/>, <see cref="EmailStore.SaveAsMaildirTree"/> and <see cref="EmailStore.SaveAsZimbraArchive"/>.</summary>
/// <remarks>
/// <see cref="OfficeLossPolicy.Report"/>, the default, writes what the destination can hold, removes DKIM and ARC signatures that the
/// regenerated message would invalidate and keeps every loss in the report. Under <see cref="OfficeLossPolicy.Fail"/> any loss throws
/// an <see cref="OfficeConversionException"/> that carries the report, and nothing is written. The destination directory must be
/// new or empty, and a destination file must not exist, whatever <see cref="OfficeOutputOptions.FileConflict"/> says.
/// <see cref="OfficeOutputOptions.MaxOutputBytes"/> covers the whole conversion and has no limit by default.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreMailboxConversionOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreMailboxConversionOptions() {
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

    internal EmailSaveOptions CreateMessageOptions() => new EmailSaveOptions {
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
        EmailMailboxSaveOptions.ValidateVariant(MboxVariant, nameof(MboxVariant));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
    }

    /// <summary>The validated copy one export works with.</summary>
    internal static EmailStoreMailboxConversionOptions Snapshot(EmailStoreMailboxConversionOptions? options) {
        EmailStoreMailboxConversionOptions copy = options?.Clone() ?? new EmailStoreMailboxConversionOptions();
        copy.Validate();
        return copy;
    }
}
