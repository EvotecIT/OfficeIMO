using OfficeIMO.Core.Internal;
using OfficeIMO.Email;

namespace OfficeIMO.Email.Store;

/// <summary>Loss, item-budget, and durable checkpoint policy for Thunderbird mailbox migration.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailStoreThunderbirdMigrationOptions : OfficeOutputOptions {
    /// <summary>Creates options with the defaults.</summary>
    public EmailStoreThunderbirdMigrationOptions() {
        UseDefaultLossPolicy(OfficeLossPolicy.Fail);
        FileConflict = OfficeFileConflictPolicy.Fail;
        MaxOutputBytes = long.MaxValue;
    }

    /// <summary>Maximum number of source items to inspect across all selected folders.</summary>
    public int MaxItems { get; set; } = 1_000_000;

    /// <summary>Continue an existing checkpoint, or validate an already published result for this migration.</summary>
    public bool Resume { get; set; }

    /// <summary>Maximum number of inspected items between durable checkpoints within a folder.</summary>
    public int CheckpointInterval { get; set; } = 128;

    /// <summary>Creates an independent copy, including nested settings.</summary>
    public EmailStoreThunderbirdMigrationOptions Clone() => (EmailStoreThunderbirdMigrationOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = (EmailStoreThunderbirdMigrationOptions)MemberwiseClone();
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Mailbox");
        if (FileConflict != OfficeFileConflictPolicy.Fail)
            throw new ArgumentException("A Thunderbird migration never replaces an existing directory, so FileConflict must stay Fail.", nameof(FileConflict));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxItems, nameof(MaxItems));
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(CheckpointInterval, nameof(CheckpointInterval));
    }

    /// <summary>The validated copy one operation works with.</summary>
    internal static EmailStoreThunderbirdMigrationOptions Snapshot(EmailStoreThunderbirdMigrationOptions? options) {
        EmailStoreThunderbirdMigrationOptions copy = options?.Clone() ?? new EmailStoreThunderbirdMigrationOptions();
        copy.Validate();
        return copy;
    }
}
