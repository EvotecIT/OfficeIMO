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

/// <summary>Selection, bounds and loss policy for <see cref="EmailStoreConverter.ConvertMailbox(string, string, EmailStoreMailboxFormat, EmailStoreReaderOptions?, EmailStoreMailboxConversionOptions?, CancellationToken)"/>.</summary>
public sealed class EmailStoreMailboxConversionOptions {
    /// <summary>Creates whole-mailbox conversion options.</summary>
    /// <param name="lossPolicy">
    /// <see cref="EmailConversionLossPolicy.Block"/> refuses messages that would lose content and discards the staged
    /// output when any loss is reported. <see cref="EmailConversionLossPolicy.Warn"/> and
    /// <see cref="EmailConversionLossPolicy.Allow"/> write what the destination can hold, remove DKIM and ARC
    /// signatures that the regenerated message would invalidate, commit the output and keep every loss in the report.
    /// </param>
    /// <param name="continueOnError">Whether later messages are attempted after one fails to convert.</param>
    /// <param name="maxItems">Maximum number of messages attempted across all folders.</param>
    /// <param name="writeManifest">Whether Maildir output carries the preservation manifest with received times and flags.</param>
    /// <param name="mboxVariant">Escaping convention for mbox output.</param>
    public EmailStoreMailboxConversionOptions(
        EmailConversionLossPolicy lossPolicy = EmailConversionLossPolicy.Warn,
        bool continueOnError = true,
        int maxItems = 1_000_000,
        bool writeManifest = true,
        MboxVariant mboxVariant = MboxVariant.Mboxrd) {
        if (!Enum.IsDefined(typeof(EmailConversionLossPolicy), lossPolicy)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        if (!Enum.IsDefined(typeof(MboxVariant), mboxVariant) || mboxVariant == MboxVariant.Auto) {
            throw new ArgumentOutOfRangeException(nameof(mboxVariant));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxItems);
        LossPolicy = lossPolicy;
        ContinueOnError = continueOnError;
        MaxItems = maxItems;
        WriteManifest = writeManifest;
        MboxVariant = mboxVariant;
        MessageOptions = new EmailWriterOptions(
            lossPolicy == EmailConversionLossPolicy.Block
                ? OfficeSignatureMutationPolicy.BlockSave
                : OfficeSignatureMutationPolicy.RemoveInvalidatedSignatures,
            lossPolicy,
            // An archive keeps Bcc recipients (sent items carry them); dropping them is a transport default.
            includeBccHeader: true);
    }

    /// <summary>What happens to lossy messages and to the staged output when a loss is reported.</summary>
    public EmailConversionLossPolicy LossPolicy { get; }

    /// <summary>Whether later messages are attempted after one fails to convert.</summary>
    public bool ContinueOnError { get; }

    /// <summary>Maximum number of messages attempted across all folders.</summary>
    public int MaxItems { get; }

    /// <summary>Whether Maildir output carries the preservation manifest.</summary>
    public bool WriteManifest { get; }

    /// <summary>Escaping convention for mbox output.</summary>
    public MboxVariant MboxVariant { get; }

    internal EmailWriterOptions MessageOptions { get; }
}
