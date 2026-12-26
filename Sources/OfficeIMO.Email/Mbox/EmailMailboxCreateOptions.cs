namespace OfficeIMO.Email;

/// <summary>Options for <see cref="EmailMailbox.Create(EmailMailboxCreateOptions?)"/>.</summary>
/// <remarks>A new mailbox has nothing to choose yet; the type gives <c>Create</c> the same shape as every other format. The
/// escaping convention is chosen when saving, with <see cref="EmailMailboxSaveOptions.MboxVariant"/>.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailMailboxCreateOptions {
}
