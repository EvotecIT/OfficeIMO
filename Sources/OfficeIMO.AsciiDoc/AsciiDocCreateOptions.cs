namespace OfficeIMO.AsciiDoc;

/// <summary>Options for <see cref="AsciiDocDocument.Create(AsciiDocCreateOptions?)"/>.</summary>
/// <remarks>A new AsciiDoc document has nothing to choose yet; the type gives <c>Create</c> the same shape as every other format.
/// Header attributes are content: add them with <see cref="AsciiDocDocument.Add(string, AsciiDocLoadOptions?, int?)"/>.</remarks>
[PowerForge.Fluent.Fluent]
public sealed class AsciiDocCreateOptions {
}
