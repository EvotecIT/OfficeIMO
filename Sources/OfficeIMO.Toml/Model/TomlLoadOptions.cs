namespace OfficeIMO.Toml;

/// <summary>
/// Settings for loading a <see cref="TomlDocument"/>. The defaults follow TOML 1.1 and bound resource use; use
/// <see cref="UntrustedDefaults"/> for files from outside. An instance can be shared by loads on several threads as long
/// as it is not modified while they run.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed class TomlLoadOptions {
    /// <summary>Receives the report once when a load completes, including when there are no diagnostics.</summary>
    public Action<OfficeConversionReport>? OnReport { get; set; }

    private readonly TomlReaderOptions _reader;

    /// <summary>Creates options with the default limits.</summary>
    public TomlLoadOptions() : this(new TomlReaderOptions { MaxInputBytes = DefaultMaxInputBytes }) {
    }

    /// <summary>Wraps reader options, sharing their limits.</summary>
    internal TomlLoadOptions(TomlReaderOptions reader) => _reader = reader;

    /// <summary>Gets the default options. The returned instance is shared and must not be modified.</summary>
    internal static TomlLoadOptions Default { get; } = new TomlLoadOptions();

    /// <summary>
    /// Gets new options with tighter limits for input from outside: 16 MiB of input, nesting depth 64, 200,000 nodes and
    /// 1 MiB per string. Each call returns a new instance that can be adjusted.
    /// </summary>
    public static TomlLoadOptions UntrustedDefaults => new TomlLoadOptions {
        MaxInputBytes = 16L * 1024 * 1024,
        MaxDepth = 64,
        MaxNodes = 200_000,
        MaxScalarLength = 1024 * 1024
    };

    internal TomlReaderOptions ReaderOptions => _reader;

    /// <summary>
    /// Gets or sets the maximum nesting of tables, arrays and inline tables, counting each key of a dotted key or header.
    /// Defaults to 256.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int MaxDepth {
        get => _reader.MaxDepth;
        set => _reader.MaxDepth = value;
    }

    /// <summary>Gets or sets the maximum number of tables, arrays and values in the document. Defaults to 1,000,000.</summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int MaxNodes {
        get => _reader.MaxNodes;
        set => _reader.MaxNodes = value;
    }

    /// <summary>
    /// Gets or sets the maximum length of one string or key's source text in UTF-16 code units, including its quotes.
    /// Defaults to 16 MiB of characters.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is less than 1.</exception>
    public int MaxScalarLength {
        get => _reader.MaxScalarLength;
        set => _reader.MaxScalarLength = value;
    }

    /// <summary>
    /// Gets or sets the maximum input size. Defaults to 256 MiB. File and stream input counts bytes;
    /// <see cref="TomlDocument.Parse(string, TomlLoadOptions?, CancellationToken)"/> counts UTF-16 code units.
    /// </summary>
    /// <exception cref="ArgumentOutOfRangeException">The value is zero or negative.</exception>
    public long MaxInputBytes {
        get => _reader.MaxInputBytes ?? long.MaxValue;
        set => _reader.MaxInputBytes = value > 0 ? value : throw new ArgumentOutOfRangeException(nameof(MaxInputBytes), value, "The limit must be positive.");
    }

    internal const long DefaultMaxInputBytes = 256L * 1024 * 1024;
}
