namespace OfficeIMO.Reader.Yaml;

/// <summary>
/// Adds YAML support to <see cref="OfficeDocumentReaderBuilder"/>.
/// </summary>
public static class OfficeDocumentReaderBuilderYamlExtensions {
    /// <summary>
    /// Stable handler identifier for YAML adapter registration.
    /// </summary>
    public const string HandlerId = "officeimo.reader.yaml";

    /// <summary>
    /// Adds YAML ingestion to an isolated reader builder.
    /// </summary>
    public static OfficeDocumentReaderBuilder AddYamlHandler(
        this OfficeDocumentReaderBuilder builder,
        YamlReadOptions? yamlOptions = null,
        bool replaceExisting = true) {
        ArgumentNullException.ThrowIfNull(builder);
        ReaderHandlerRegistration registration = CreateRegistration(yamlOptions);
        return builder.AddHandler(registration, replaceExisting);
    }

    private static ReaderHandlerRegistration CreateRegistration(YamlReadOptions? yamlOptions) {
        YamlReadOptions? registered = Clone(yamlOptions);
        long? limit = registered?.LoadOptions?.MaxInputBytes;
        return new ReaderHandlerRegistration {
            MaxInputBytesCeiling = limit,
            DefaultMaxInputBytes = limit,
            Origin = ReaderHandlerOrigin.OfficeIMO,
            Id = HandlerId,
            DisplayName = "YAML Reader Adapter",
            Description = "Modular YAML parser with path/type/value chunk output.",
            Kind = ReaderInputKind.Yaml,
            Extensions = new[] { ".yaml", ".yml" },
            ReadPath = (path, readerOptions, ct) => YamlReaderAdapter.Read(
                path: path,
                readerOptions: readerOptions,
                yamlOptions: Clone(registered),
                cancellationToken: ct),
            ReadStream = (stream, sourceName, readerOptions, ct) => YamlReaderAdapter.Read(
                stream: stream,
                sourceName: sourceName,
                readerOptions: readerOptions,
                yamlOptions: Clone(registered),
                cancellationToken: ct)
        };
    }

    private static YamlReadOptions? Clone(YamlReadOptions? options) {
        if (options == null) return null;

        return new YamlReadOptions {
            ChunkRows = options.ChunkRows,
            IncludeMarkdown = options.IncludeMarkdown,
            LoadOptions = YamlReaderAdapter.CopyLoadOptions(options.LoadOptions)
        };
    }
}
