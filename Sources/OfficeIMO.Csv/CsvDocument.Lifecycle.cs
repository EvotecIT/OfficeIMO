namespace OfficeIMO.Csv;

public sealed partial class CsvDocument {
    /// <summary>Gets the path used by parameterless saves; stream and text loads have no associated path.</summary>
    public string? FilePath { get; private set; }

    /// <summary>
    /// Gets the malformed records skipped while loading with <see cref="CsvParseErrorAction.SkipRow"/>, in input order.
    /// Empty when nothing was skipped or errors throw. In stream mode the latest full pass over the rows replaces the list;
    /// a reader from <see cref="CreateDataReader"/> reports its own skipped records in <see cref="CsvDataReader.ParseErrors"/>.
    /// </summary>
    public IReadOnlyList<CsvParseError> ParseErrors { get; private set; } = Array.Empty<CsvParseError>();

    /// <summary>Creates an empty in-memory CSV document.</summary>
    /// <param name="options">The dialect the document starts with, or <see langword="null"/> for a comma, the invariant culture and UTF-8.</param>
    public static CsvDocument Create(CsvCreateOptions? options = null)
    {
        var document = new CsvDocument();
        if (options is null) return document;
        if (options.DelimiterText is { } delimiterText) document.DelimiterText = delimiterText;
        else if (options.Delimiter is char delimiter) document.Delimiter = delimiter;
        if (options.Culture is { } culture) document.Culture = culture;
        if (options.Encoding is { } encoding) document.Encoding = encoding;
        return document;
    }

    /// <summary>Creates a document bound to a writable, seekable stream. Saving replaces its contents and leaves it open.</summary>
    /// <param name="stream">The destination that saving replaces.</param>
    /// <param name="options">The dialect the document starts with, or <see langword="null"/> for the defaults.</param>
    public static CsvDocument Create(System.IO.Stream stream, CsvCreateOptions? options = null) {
        global::OfficeIMO.Core.Internal.OfficeDocumentLifecycle.EnsureAssociatedDestination(stream, nameof(stream));
        var document = Create(options);
        document._destinationStream = stream;
        return document;
    }

    /// <summary>Creates an empty document associated with a path without writing a file.</summary>
    /// <param name="path">The file that saving writes.</param>
    /// <param name="options">The dialect the document starts with, or <see langword="null"/> for the defaults.</param>
    public static CsvDocument Create(string path, CsvCreateOptions? options = null) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        CsvDocument document = Create(options);
        document.FilePath = Path.GetFullPath(path);
        return document;
    }

    private string AssociatedPath() => FilePath ?? throw new InvalidOperationException("The document has no associated path. Save to a path first.");

    /// <summary>Completes this managed document's lifetime. No file or caller-owned stream is held open.</summary>
    /// <remarks>Existing row data remains available. Each streaming enumeration owns and closes its own reader.</remarks>
    public void Dispose() { }
}
