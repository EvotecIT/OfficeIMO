namespace OfficeIMO.Email;

/// <summary>Immutable policy for bounded mbox reading.</summary>
public sealed class EmailMailboxLoadOptions {
    /// <summary>Default mailbox reader policy.</summary>
    public static EmailMailboxLoadOptions Default { get; } = new EmailMailboxLoadOptions();

    /// <summary>Creates mailbox reader options.</summary>
    public EmailMailboxLoadOptions(EmailLoadOptions? messageOptions = null, MboxVariant variant = MboxVariant.Auto,
        int maxMessageCount = 100000)
        : this(512L * 1024L * 1024L, messageOptions, variant, maxMessageCount) { }

    /// <summary>Creates mailbox reader options with an explicit aggregate byte limit.</summary>
    public EmailMailboxLoadOptions(long maxMailboxBytes, EmailLoadOptions? messageOptions = null,
        MboxVariant variant = MboxVariant.Auto, int maxMessageCount = 100000) {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxMessageCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(maxMailboxBytes);
        MessageOptions = messageOptions ?? EmailLoadOptions.Default;
        Variant = variant;
        MaxMessageCount = maxMessageCount;
        MaxMailboxBytes = maxMailboxBytes;
    }

    /// <summary>Bounded policy applied independently to each message.</summary>
    public EmailLoadOptions MessageOptions { get; }
    /// <summary>Escaping convention to decode.</summary>
    public MboxVariant Variant { get; }
    /// <summary>Maximum messages in one mailbox.</summary>
    public int MaxMessageCount { get; }
    /// <summary>Maximum aggregate source bytes consumed from one mailbox.</summary>
    public long MaxMailboxBytes { get; }
}
