namespace OfficeIMO.Reader.Toml;

/// <summary>
/// Adds TOML support to <see cref="OfficeDocumentReaderBuilder"/>.
/// </summary>
public static class OfficeDocumentReaderBuilderTomlExtensions {
    /// <summary>
    /// Stable handler identifier for TOML adapter registration.
    /// </summary>
    public const string HandlerId = "officeimo.reader.toml";

    /// <summary>
    /// Adds TOML ingestion to an isolated reader builder.
    /// </summary>
    public static OfficeDocumentReaderBuilder AddTomlHandler(
        this OfficeDocumentReaderBuilder builder,
        ReaderTomlOptions? options = null,
        bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        ReaderTomlOptions? registered = Clone(options);
        long? limit = (registered?.LoadOptions ?? OfficeIMO.Toml.TomlLoadOptions.UntrustedDefaults).MaxInputBytes;
        return builder.AddHandler(new ReaderHandlerRegistration {
            MaxInputBytesCeiling = limit,
            DefaultMaxInputBytes = limit,
            Origin = ReaderHandlerOrigin.OfficeIMO,
            Id = HandlerId,
            DisplayName = "TOML Reader Adapter",
            Description = "TOML 1.1 configuration parser with path/type/value chunk output.",
            Kind = ReaderInputKind.Toml,
            Extensions = new[] { ".toml" },
            ReadPath = (path, readerOptions, ct) => TomlReaderAdapter.Read(path, readerOptions, Clone(registered), ct),
            ReadStream = (stream, sourceName, readerOptions, ct) => TomlReaderAdapter.Read(stream, sourceName, readerOptions, Clone(registered), ct)
        }, replaceExisting);
    }

    private static ReaderTomlOptions? Clone(ReaderTomlOptions? options) {
        if (options == null) return null;
        return new ReaderTomlOptions {
            ChunkRows = options.ChunkRows,
            IncludeMarkdown = options.IncludeMarkdown,
            MaxDepth = options.MaxDepth,
            MaxNodes = options.MaxNodes,
            MaxScalarLength = options.MaxScalarLength,
            LoadOptions = TomlReaderAdapter.CopyLoadOptions(options.LoadOptions)
        };
    }
}
