namespace OfficeIMO.Email;

/// <summary>Options for <see cref="EmailDocument.Create(EmailCreateOptions?)"/>.</summary>
/// <remarks>A new message has nothing to choose yet; the type gives <c>Create</c> the same shape as every other format. Headers,
/// body and attachments are content set on the document; the file format is chosen when saving.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class EmailCreateOptions {
}
