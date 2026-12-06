namespace OfficeIMO;

/// <summary>
/// How a structured-document merge, such as YAML or TOML, combines an overlay list (a YAML sequence, a TOML array or
/// array of tables) with the base list at the same path: <see cref="Replace"/> (the default), <see cref="Append"/> or
/// <see cref="MergeByKey"/>.
/// </summary>
public sealed class OfficeListMerge {
    private OfficeListMerge(OfficeListMergeMode mode, string? key) {
        Mode = mode;
        Key = key;
    }

    /// <summary>
    /// The overlay's items replace the base items. Items whose values already match keep their text and comments; only
    /// the items that differ change.
    /// </summary>
    public static OfficeListMerge Replace { get; } = new OfficeListMerge(OfficeListMergeMode.Replace, null);

    /// <summary>The overlay's items are appended after the base items.</summary>
    public static OfficeListMerge Append { get; } = new OfficeListMerge(OfficeListMergeMode.Append, null);

    /// <summary>
    /// Mapping or table items are matched by the value of a key, for example containers by <c>name</c>: an overlay item
    /// merges into the first base item with an equal value under that key that no earlier overlay item matched, and items
    /// without a match are appended. A list whose overlay items are not all mappings with a value under the key is
    /// replaced as with <see cref="Replace"/>.
    /// </summary>
    /// <param name="keyName">The key whose value identifies an item.</param>
    /// <exception cref="ArgumentException"><paramref name="keyName"/> is null or empty.</exception>
    public static OfficeListMerge MergeByKey(string keyName) {
        if (string.IsNullOrEmpty(keyName)) throw new ArgumentException("A key name is required to match list items.", nameof(keyName));
        return new OfficeListMerge(OfficeListMergeMode.MergeByKey, keyName);
    }

    internal OfficeListMergeMode Mode { get; }

    internal string? Key { get; }
}

internal enum OfficeListMergeMode : byte {
    Replace,
    Append,
    MergeByKey
}
