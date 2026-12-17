namespace OfficeIMO.Yaml;

/// <summary>Settings for <see cref="YamlDocument.Merge"/> and <see cref="YamlMapping.Merge"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class YamlMergeOptions {
    private OfficeListMerge _lists = OfficeListMerge.Replace;

    internal static YamlMergeOptions Default { get; } = new YamlMergeOptions();

    /// <summary>Gets or sets how sequences at the same path combine. Defaults to <see cref="OfficeListMerge.Replace"/>.</summary>
    /// <exception cref="ArgumentNullException">The value is null.</exception>
    public OfficeListMerge Lists {
        get => _lists;
        set => _lists = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Gets or sets whether an explicit null in the overlay removes the base key, Helm's convention for deleting a chart
    /// default. Off by default, so a null is an ordinary value that replaces. A null for a key the base does not have adds
    /// nothing when this is on.
    /// </summary>
    public bool NullRemovesKey { get; set; }

    /// <summary>
    /// Merges as an RFC 7386 merge patch, for <see cref="YamlDocument.ApplyMergePatch(YamlDocument)"/>: a mapping copied
    /// from the patch leaves out its null entries, a change of kind is not a conflict, and an edit the merge cannot make
    /// fails instead of being reported.
    /// </summary>
    internal bool MergePatch { get; set; }
}
