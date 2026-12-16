namespace OfficeIMO.Reader.Xml;

/// <summary>
/// Adds XML support to <see cref="OfficeDocumentReaderBuilder"/>.
/// </summary>
public static class OfficeDocumentReaderBuilderXmlExtensions {
    /// <summary>
    /// Stable handler identifier for XML adapter registration.
    /// </summary>
    public const string HandlerId = "officeimo.reader.xml";

    /// <summary>
    /// Adds XML ingestion to an isolated reader builder.
    /// </summary>
    public static OfficeDocumentReaderBuilder AddXmlHandler(
        this OfficeDocumentReaderBuilder builder,
        ReaderXmlOptions? options = null,
        bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        ReaderHandlerRegistration registration = CreateRegistration(options);
        return builder.AddHandler(registration, replaceExisting);
    }

    private static ReaderHandlerRegistration CreateRegistration(ReaderXmlOptions? xmlOptions) {
        ReaderXmlOptions? registered = Clone(xmlOptions);
        return new ReaderHandlerRegistration {
            Origin = ReaderHandlerOrigin.OfficeIMO,
            Id = HandlerId,
            DisplayName = "XML Reader Adapter",
            Description = "Modular XML tree parser with path/type/value chunk output.",
            Kind = ReaderInputKind.Xml,
            Extensions = new[] { ".xml" },
            ReadPath = (path, readerOptions, ct) => XmlReaderAdapter.Read(
                path: path,
                readerOptions: readerOptions,
                xmlOptions: Clone(registered),
                cancellationToken: ct),
            ReadStream = (stream, sourceName, readerOptions, ct) => XmlReaderAdapter.Read(
                stream: stream,
                sourceName: sourceName,
                readerOptions: readerOptions,
                xmlOptions: Clone(registered),
                cancellationToken: ct)
        };
    }

    private static ReaderXmlOptions? Clone(ReaderXmlOptions? options) {
        if (options == null) return null;

        return new ReaderXmlOptions {
            ChunkRows = options.ChunkRows,
            MaxDepth = options.MaxDepth,
            MaxNodes = options.MaxNodes,
            MaxScalarLength = options.MaxScalarLength,
            IncludeMarkdown = options.IncludeMarkdown
        };
    }
}
