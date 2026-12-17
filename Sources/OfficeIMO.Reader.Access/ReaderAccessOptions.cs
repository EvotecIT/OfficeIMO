namespace OfficeIMO.Reader.Access;

/// <summary>Access inventory and extraction policy. The default projects names and object kinds only.</summary>
[PowerForge.Fluent.Fluent]
public sealed class ReaderAccessOptions {
    /// <summary>Local tables whose scalar rows to extract. Empty selects no rows.</summary>
    public IReadOnlyCollection<string> TableNames { get; set; } = Array.Empty<string>();

    /// <summary>Object names to inventory. With both selections empty the entire inert inventory is returned.</summary>
    public IReadOnlyCollection<string> ObjectNames { get; set; } = Array.Empty<string>();

    /// <summary>Maximum total rows extracted across selected tables.</summary>
    public int MaxRows { get; set; } = 10000;

    /// <summary>Maximum projected text length including column names and separators.</summary>
    public int MaxCharacters { get; set; } = 4 * 1024 * 1024;

    internal ReaderAccessOptions Snapshot() {
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxRows, 1);
        ArgumentOutOfRangeException.ThrowIfLessThan(MaxCharacters, 1);
        return new ReaderAccessOptions {
            TableNames = Names(TableNames), ObjectNames = Names(ObjectNames),
            MaxRows = MaxRows, MaxCharacters = MaxCharacters
        };
    }

    private static string[] Names(IReadOnlyCollection<string> names) {
        ArgumentNullException.ThrowIfNull(names);
        if (names.Count > 4096 || names.Any(n => string.IsNullOrWhiteSpace(n) || n.Length > 255 || n.IndexOf('\0') >= 0))
            throw new ArgumentException("Expected up to 4096 nonempty Access object names.", nameof(names));
        return names.Distinct(StringComparer.OrdinalIgnoreCase).ToArray();
    }
}
