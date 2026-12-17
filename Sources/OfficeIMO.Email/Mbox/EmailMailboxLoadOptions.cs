namespace OfficeIMO.Email;

/// <summary>Limits and decoding settings for loading an mbox mailbox.</summary>
[PowerForge.Fluent.Fluent]
public sealed class EmailMailboxLoadOptions {
    internal static EmailMailboxLoadOptions Defaults { get; } = new EmailMailboxLoadOptions();

    private EmailLoadOptions _messageOptions = new EmailLoadOptions();

    /// <summary>Limits applied independently to each message.</summary>
    public EmailLoadOptions MessageOptions {
        get => _messageOptions;
        set => _messageOptions = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>Escaping convention to decode. Detected by default.</summary>
    public MboxVariant Variant { get; set; } = MboxVariant.Auto;

    /// <summary>Maximum messages in one mailbox. Defaults to 100,000.</summary>
    public int MaxMessageCount { get; set; } = 100000;

    /// <summary>Maximum source bytes consumed from one mailbox. Defaults to 512 MiB.</summary>
    public long MaxInputBytes { get; set; } = 512L * 1024L * 1024L;

    /// <summary>
    /// Receives the load report: the findings of every message and the number of bytes read. It runs once for each load, also
    /// when nothing was found, and before a load that failed throws.
    /// </summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    /// <summary>Creates an independent copy, including the message options.</summary>
    public EmailMailboxLoadOptions Clone() {
        var copy = (EmailMailboxLoadOptions)MemberwiseClone();
        copy._messageOptions = _messageOptions.Clone();
        return copy;
    }

    internal EmailMailboxLoadOptions Validated() {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxMessageCount);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        _messageOptions.Validated();
        return this;
    }
}
