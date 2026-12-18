namespace OfficeIMO.OneNote;

/// <summary>
/// Options for <see cref="OneNoteNotebook.Create(OneNoteCreateOptions?)"/> and <see cref="OneNoteSection.Create(OneNoteCreateOptions?)"/>.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class OneNoteCreateOptions {
    /// <summary>
    /// The notebook or section name, or <see langword="null"/> for the default: the file name for a notebook created at a path,
    /// otherwise empty.
    /// </summary>
    public string? Name { get; set; }
}
