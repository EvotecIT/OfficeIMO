namespace OfficeIMO.Email;

/// <summary>Settings for writing an mbox mailbox.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> applies to every message and <see cref="OfficeOutputOptions.MaxOutputBytes"/> to the
/// whole mailbox. Of the shared settings on <see cref="MessageOptions"/>, only its <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// counts here: it limits one message.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailMailboxWriterOptions : OfficeOutputOptions {
    /// <summary>Creates mailbox writer options with the defaults.</summary>
    public EmailMailboxWriterOptions() => LossPolicy = OfficeLossPolicy.Fail;

    /// <summary>EML settings for each message.</summary>
    public EmailWriterOptions MessageOptions { get; set; } = new EmailWriterOptions();

    /// <summary>Escaping convention to write. Defaults to <see cref="MboxVariant.Mboxrd"/>; <see cref="MboxVariant.Auto"/> is for reading only.</summary>
    public MboxVariant Variant { get; set; } = MboxVariant.Mboxrd;

    /// <summary>Creates an independent copy, including the message settings.</summary>
    public EmailMailboxWriterOptions Clone() => (EmailMailboxWriterOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailMailboxWriterOptions { MessageOptions = MessageOptions?.Clone()!, Variant = Variant };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Mailbox");
        ValidateVariant(Variant, nameof(Variant));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    internal static void ValidateVariant(MboxVariant variant, string name) {
        if (!Enum.IsDefined(typeof(MboxVariant), variant)) throw new ArgumentOutOfRangeException(name);
        if (variant == MboxVariant.Auto) throw new ArgumentException("A concrete mbox variant is required for writing.", name);
    }

    /// <summary>The validated copy one writer works with.</summary>
    internal static EmailMailboxWriterOptions Snapshot(EmailMailboxWriterOptions? options) {
        EmailMailboxWriterOptions copy = options?.Clone() ?? new EmailMailboxWriterOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
