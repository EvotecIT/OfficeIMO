using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Loss, item-budget, and durable checkpoint policy for Thunderbird mailbox migration.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreMailboxMigrationOptions {

    /// <summary>Whether reported conversion losses block publication.</summary>
    public OfficeLossPolicy LossPolicy { get; set; } = OfficeLossPolicy.Fail;

    /// <summary>Maximum number of source items to inspect across all selected folders.</summary>
    public int MaxItems { get; set; } = 1_000_000;

    /// <summary>Continue an existing checkpoint, or validate an already published result for this migration.</summary>
    public bool Resume { get; set; }

    /// <summary>Maximum number of inspected items between durable checkpoints within a folder.</summary>
    public int CheckpointInterval { get; set; } = 128;

    internal EmailStoreMailboxMigrationOptions Validated() {
        if (!Enum.IsDefined(typeof(OfficeLossPolicy), LossPolicy)) {
            throw new ArgumentOutOfRangeException(nameof(LossPolicy));
        }
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(CheckpointInterval);
        return this;
    }

}
