namespace OfficeIMO.Reader.Markdown;

/// <summary>Adds Markdown support to a modular Reader builder.</summary>
public static class OfficeDocumentReaderBuilderMarkdownExtensions {
    /// <summary>Stable Markdown handler identifier.</summary>
    public const string HandlerId = "officeimo.reader.markdown";

    /// <summary>Default maximum Markdown input size. Default: 64 MiB.</summary>
    public static long DefaultMaxInputBytes => 64L * 1024L * 1024L;

    /// <summary>Adds Markdown and MDX text ingestion.</summary>
    public static OfficeDocumentReaderBuilder AddMarkdownHandler(
        this OfficeDocumentReaderBuilder builder,
        ReaderMarkdownOptions? options = null,
        bool replaceExisting = false) {
        ArgumentNullException.ThrowIfNull(builder);
        ReaderMarkdownOptions configured = MarkdownReaderAdapter.Clone(options);
        return builder.AddHandler(new ReaderHandlerRegistration {
            Origin = ReaderHandlerOrigin.OfficeIMO,
            AcceptsOwnedSnapshot = true,
            Id = HandlerId,
            DisplayName = "Markdown Reader",
            Description = "OfficeIMO.Markdown AST projection with headings, tables, visuals, and source spans.",
            Kind = ReaderInputKind.Markdown,
            Extensions = new[] { ".md", ".markdown", ".mdown", ".mkd", ".mdx" },
            DefaultMaxInputBytes = DefaultMaxInputBytes,
            ReadPath = (path, readerOptions, token) => MarkdownReaderAdapter.Read(path, readerOptions, configured, token),
            ReadStream = (stream, sourceName, readerOptions, token) => MarkdownReaderAdapter.Read(stream, sourceName, readerOptions, configured, token),
            ReadDocumentPath = (path, readerOptions, token) => MarkdownReaderAdapter.ReadDocument(path, readerOptions, configured, token),
            ReadDocumentStream = (stream, sourceName, readerOptions, token) => MarkdownReaderAdapter.ReadDocument(stream, sourceName, readerOptions, configured, token),
            WarningBehavior = ReaderWarningBehavior.Mixed,
            DeterministicOutput = true
        }, replaceExisting);
    }
}
