namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Converts structured data between JSON, JSON Lines, YAML, TOML, XML, CSV and TSV, and to and from workbooks through
/// the providers in <see cref="DataConversionOptions.Formats"/>. Text formats are read and written as streams; only
/// sources that must be read twice (CSV, TSV and XML into a tree, YAML into JSON) are spooled to a temporary file when
/// the input stream cannot seek.
/// </summary>
/// <remarks>
/// <see cref="DataConversionOptions.Sheet"/> and <see cref="DataConversionOptions.Range"/> select workbook cells: CSV and
/// TSV hold one sheet (the first when none is named), while JSON, YAML, TOML and XML hold every sheet keyed by name. Cells
/// are written as values; formulas contribute their cached results. A workbook target gets one worksheet per table of the
/// source. A CSV or TSV source read with <see cref="Csv.CsvReaderOptions.HasHeaderRow"/> off writes no header row, and a
/// CSV or TSV target with <see cref="Csv.CsvSaveOptions.IncludeHeader"/> off reads the first row as data. Between two
/// workbook formats of one provider the whole workbook is converted; across providers, cell values are copied.
/// </remarks>
public static class DataConversion {
    /// <summary>Converts <paramref name="input"/> in <paramref name="source"/> format to <paramref name="target"/> format.</summary>
    /// <param name="input">The data to read, from its current position.</param>
    /// <param name="source">The format of <paramref name="input"/>.</param>
    /// <param name="output">Receives the converted data as it is produced; left open.</param>
    /// <param name="target">The format to write.</param>
    /// <param name="options">Mapping and per-format settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    /// <returns>What was written and what the target format could not hold.</returns>
    /// <exception cref="NotSupportedException">A workbook format has no provider in <see cref="DataConversionOptions.Formats"/>; the message names the package to add.</exception>
    /// <exception cref="OfficeConversionException">
    /// The sheet selects nothing, a sheet or range is given between two workbook formats, or
    /// <see cref="DataConversionOptions.FailOnLoss"/> is set and the target loses data.
    /// </exception>
    public static OfficeConversionReport Convert(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions? options = null, CancellationToken cancellationToken = default) {
        if (input == null) throw new ArgumentNullException(nameof(input));
        if (output == null) throw new ArgumentNullException(nameof(output));
        if (DataFormats.IsWorkbook(source) || DataFormats.IsWorkbook(target))
            return WorkbookConversion.Convert(input, source, output, target, options, cancellationToken);
        return DataConversionEngine.Convert(input, source, output, target, options, cancellationToken);
    }

    /// <summary>
    /// Converts one file to another, taking both formats from the extensions. The target is written to a temporary file
    /// next to it and replaces it only when the conversion succeeds.
    /// </summary>
    /// <exception cref="NotSupportedException">An extension names no format this package converts.</exception>
    public static OfficeConversionReport Convert(string inputPath, string outputPath, DataConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        DataFormat source = RequireFormat(inputPath, nameof(inputPath));
        DataFormat target = RequireFormat(outputPath, nameof(outputPath));
        using var input = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, FileOptions.SequentialScan);
        return DataConversionEngine.SaveToPath(outputPath, stream => Convert(input, source, stream, target, options, cancellationToken));
    }

    /// <summary>Converts a stream on a worker thread.</summary>
    /// <inheritdoc cref="Convert(Stream, DataFormat, Stream, DataFormat, DataConversionOptions?, CancellationToken)"/>
    public static Task<OfficeConversionReport> ConvertAsync(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions? options = null, CancellationToken cancellationToken = default) =>
        Task.Run(() => Convert(input, source, output, target, options, cancellationToken), cancellationToken);

    /// <summary>Converts a file on a worker thread.</summary>
    /// <inheritdoc cref="Convert(string, string, DataConversionOptions?, CancellationToken)"/>
    public static Task<OfficeConversionReport> ConvertAsync(string inputPath, string outputPath, DataConversionOptions? options = null,
        CancellationToken cancellationToken = default) =>
        Task.Run(() => Convert(inputPath, outputPath, options, cancellationToken), cancellationToken);

    /// <summary>
    /// Gets the format a file extension names: <c>.json</c>, <c>.jsonl</c>/<c>.ndjson</c>, <c>.yaml</c>/<c>.yml</c>,
    /// <c>.toml</c>, <c>.xml</c>, <c>.csv</c>, <c>.tsv</c>/<c>.tab</c>, <c>.xlsx</c>/<c>.xlsm</c>/<c>.xltx</c>/<c>.xltm</c>/<c>.xlam</c>,
    /// <c>.xlsb</c>, <c>.xls</c> or <c>.ods</c>; otherwise <see langword="null"/>.
    /// </summary>
    public static DataFormat? FormatFromPath(string? path) => DataFormats.FromExtension(path);

    internal static DataFormat RequireFormat(string path, string parameter) {
        if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("A path is required.", parameter);
        return DataFormats.FromExtension(path)
            ?? throw new NotSupportedException("'" + Path.GetExtension(path) + "' names no data format this conversion reads or writes.");
    }
}
