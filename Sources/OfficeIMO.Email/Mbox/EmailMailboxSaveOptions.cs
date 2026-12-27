namespace OfficeIMO.Email;

/// <summary>Settings for writing an mbox mailbox.</summary>
/// <remarks>
/// <see cref="OfficeOutputOptions.LossPolicy"/> applies to every message and <see cref="OfficeOutputOptions.MaxOutputBytes"/> to the
/// whole mailbox. Of the shared settings on <see cref="MessageOptions"/>, only its <see cref="OfficeOutputOptions.MaxOutputBytes"/>
/// counts here: it limits one message.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailMailboxSaveOptions : OfficeOutputOptions {
    /// <summary>Creates mailbox writer options with the defaults.</summary>
    public EmailMailboxSaveOptions() => UseDefaultLossPolicy(OfficeLossPolicy.Fail);

    /// <summary>EML settings for each message.</summary>
    public EmailSaveOptions MessageOptions { get; set; } = new EmailSaveOptions();

    /// <summary>Escaping convention to write. Defaults to <see cref="MboxVariant.Mboxrd"/>; <see cref="MboxVariant.Auto"/> is for reading only.</summary>
    public MboxVariant MboxVariant { get; set; } = MboxVariant.Mboxrd;

    /// <summary>Creates an independent copy, including the message settings.</summary>
    public EmailMailboxSaveOptions Clone() => (EmailMailboxSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new EmailMailboxSaveOptions { MessageOptions = MessageOptions?.Clone()!, MboxVariant = MboxVariant };
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        RejectCulture("Mailbox");
        ValidateVariant(MboxVariant, nameof(MboxVariant));
        ArgumentNullException.ThrowIfNull(MessageOptions, nameof(MessageOptions));
        MessageOptions.Validate();
    }

    internal static void ValidateVariant(MboxVariant variant, string name) {
        if (!Enum.IsDefined(typeof(MboxVariant), variant)) throw new ArgumentOutOfRangeException(name);
        if (variant == MboxVariant.Auto) throw new ArgumentException("A concrete mbox variant is required for writing.", name);
    }

    /// <summary>The validated copy one writer works with.</summary>
    internal static EmailMailboxSaveOptions Snapshot(EmailMailboxSaveOptions? options) {
        EmailMailboxSaveOptions copy = options?.Clone() ?? new EmailMailboxSaveOptions();
        copy.Validate();
        copy.MessageOptions.UseContainer(copy);
        return copy;
    }
}
