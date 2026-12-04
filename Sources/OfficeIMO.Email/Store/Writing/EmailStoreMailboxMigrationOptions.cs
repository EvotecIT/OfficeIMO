using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Loss, item-budget, and durable checkpoint policy for Thunderbird mailbox migration.</summary>
public sealed class EmailStoreMailboxMigrationOptions {
    /// <summary>Creates a migration policy. Resuming requires the same source, destination, and loss and item-budget settings.</summary>
    public EmailStoreMailboxMigrationOptions(EmailConversionLossPolicy lossPolicy = EmailConversionLossPolicy.Block,
        int maxItems = 1_000_000, bool resume = false, int checkpointInterval = 128) {
        if (!Enum.IsDefined(typeof(EmailConversionLossPolicy), lossPolicy)) {
            throw new ArgumentOutOfRangeException(nameof(lossPolicy));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(checkpointInterval);
        LossPolicy = lossPolicy;
        MaxItems = maxItems;
        Resume = resume;
        CheckpointInterval = checkpointInterval;
    }

    /// <summary>Whether reported conversion losses block publication.</summary>
    public EmailConversionLossPolicy LossPolicy { get; }

    /// <summary>Maximum number of source items to inspect across all selected folders.</summary>
    public int MaxItems { get; }

    /// <summary>Continue an existing checkpoint, or validate an already published result for this migration.</summary>
    public bool Resume { get; }

    /// <summary>Maximum number of inspected items between durable checkpoints within a folder.</summary>
    public int CheckpointInterval { get; }
}
