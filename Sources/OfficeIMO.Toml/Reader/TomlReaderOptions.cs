namespace OfficeIMO.Toml;

/// <summary>
/// Settings for <see cref="TomlReader"/>. The defaults follow TOML 1.1 and bound resource use. An instance can be shared
/// by readers on several threads as long as it is not modified while they run.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class TomlReaderOptions {
    private int _maxDepth = 256;
    private int _maxNodes = 1_000_000;
    private int _maxScalarLength = 16 * 1024 * 1024;

    /// <summary>Gets the default options. The returned instance is shared and must not be modified.</summary>
    internal static TomlReaderOptions Default { get; } = new TomlReaderOptions();

    /// <summary>
    /// Gets new options with tighter limits for input from outside: 16 MiB of input, nesting depth 64, 200,000 nodes and
    /// 1 MiB per string. Each call returns a new instance that can be adjusted.
    /// </summary>
    public static TomlReaderOptions UntrustedDefaults => new TomlReaderOptions {
        MaxInputBytes = 16L * 1024 * 1024,
        MaxDepth = 64,
        MaxNodes = 200_000,
        MaxScalarLength = 1024 * 1024
    };

    /// <summary>Gets or sets whether <see cref="TomlReader.Read"/> stops on comments. Defaults to <see langword="false"/>.</summary>
    public bool IncludeComments { get; set; }

    /// <summary>Gets or sets the maximum nesting of arrays and inline tables. Defaults to 256.</summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int MaxDepth {
        get => _maxDepth;
        set => _maxDepth = value >= 1 ? value : throw new ArgumentOutOfRangeException(nameof(MaxDepth), value, "The limit must be positive.");
    }

    /// <summary>
    /// Gets or sets the maximum number of tables, arrays and values a document load or deserialization builds. The pull
    /// reader itself does not count them. Defaults to 1,000,000.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int MaxNodes {
        get => _maxNodes;
        set => _maxNodes = value >= 1 ? value : throw new ArgumentOutOfRangeException(nameof(MaxNodes), value, "The limit must be positive.");
    }

    /// <summary>
    /// Gets or sets the maximum length of one string or key token's source text in UTF-16 code units, including its
    /// quotes. Defaults to 16 MiB of characters.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int MaxScalarLength {
        get => _maxScalarLength;
        set => _maxScalarLength = value >= 1 ? value : throw new ArgumentOutOfRangeException(nameof(MaxScalarLength), value, "The limit must be positive.");
    }

    /// <summary>
    /// Gets or sets the maximum input size, or <see langword="null"/> (the default) for no limit. Stream input counts
    /// bytes; text and <see cref="TextReader"/> input count UTF-16 code units.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is zero or negative.</exception>
    public long? MaxInputBytes {
        get => _maxInputBytes;
        set => _maxInputBytes = value is null or > 0 ? value : throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), value, "The limit must be positive.");
    }

    private long? _maxInputBytes;

    /// <summary>Returns an independent copy.</summary>
    public TomlReaderOptions Clone() => (TomlReaderOptions)MemberwiseClone();
}
