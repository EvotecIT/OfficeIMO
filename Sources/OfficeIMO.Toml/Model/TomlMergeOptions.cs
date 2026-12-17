namespace OfficeIMO.Toml;

/// <summary>Settings for <see cref="TomlDocument.Merge"/>.</summary>
[PowerForge.Fluent.Fluent]
public sealed class TomlMergeOptions {
    private OfficeListMerge _lists = OfficeListMerge.Replace;

    internal static TomlMergeOptions Default { get; } = new TomlMergeOptions();

    /// <summary>
    /// Gets or sets how arrays and arrays of tables at the same path combine. Defaults to <see cref="OfficeListMerge.Replace"/>.
    /// </summary>
    /// <exception cref="ArgumentNullException">The value is null.</exception>
    public OfficeListMerge Lists {
        get => _lists;
        set => _lists = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Merges the null-free part of an RFC 7386 merge patch, for <see cref="TomlDocument.ApplyMergePatch(string)"/>: a
    /// change of kind is what the patch asks for, not a conflict to report.
    /// </summary>
    internal bool MergePatch { get; set; }
}
