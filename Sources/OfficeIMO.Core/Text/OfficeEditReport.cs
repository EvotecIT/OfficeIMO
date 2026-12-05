namespace OfficeIMO;

/// <summary>
/// What a merge, JSON Patch or JSON Merge Patch changed in a structured document such as YAML or TOML, as paths in the
/// grammar that document's <c>Select</c> reads, plus the findings the edits recorded.
/// </summary>
public sealed class OfficeEditReport {
    internal OfficeEditReport(IReadOnlyList<string> added, IReadOnlyList<string> replaced, IReadOnlyList<string> removed,
        IReadOnlyList<OfficeDiagnostic> diagnostics) {
        Added = added;
        Replaced = replaced;
        Removed = removed;
        Diagnostics = diagnostics;
    }

    /// <summary>
    /// Gets the paths of entries, items and documents the edit added, in the order they were added: new keys of a merge
    /// or merge patch, and <c>add</c>, <c>copy</c> and the target of <c>move</c> where nothing was.
    /// </summary>
    public IReadOnlyList<string> Added { get; }

    /// <summary>
    /// Gets the paths whose value the edit changed: values with a different value, values of another kind and
    /// collections replaced with different items, and <c>add</c>, <c>copy</c> or <c>move</c> onto an existing key.
    /// Values restated unchanged are not listed.
    /// </summary>
    public IReadOnlyList<string> Replaced { get; }

    /// <summary>
    /// Gets the paths the edit removed: <c>remove</c>, the source of <c>move</c>, merge patch nulls, and keys a merge
    /// null removed where the format supports it.
    /// </summary>
    public IReadOnlyList<string> Removed { get; }

    /// <summary>
    /// Gets the findings the edit recorded, such as kind conflicts or edits of nodes that aliases share. They are also
    /// added to the document's <c>Diagnostics</c>.
    /// </summary>
    public IReadOnlyList<OfficeDiagnostic> Diagnostics { get; }
}
