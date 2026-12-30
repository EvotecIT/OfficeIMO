using System.Data.Common;
using OfficeIMO.Core.Internal;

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
/// source. A CSV or TSV source read with <see cref="Csv.CsvLoadOptions.HasHeaderRow"/> off writes no header row, and a
/// CSV or TSV target with <see cref="Csv.CsvSaveOptions.IncludeHeaderRow"/> off reads the first row as data. Between two
/// workbook formats of one provider the whole workbook is converted; across providers, cell values are copied.
/// </remarks>
public static class DataConversion {
    /// <summary>Converts <paramref name="input"/> in <paramref name="source"/> format to <paramref name="target"/> format.</summary>
    /// <param name="input">The data to read, from its current position.</param>
    /// <param name="source">The format of <paramref name="input"/>.</param>
    /// <param name="output">Receives the converted data; left open. A seekable stream ends up with only that data, or keeps its old content when the conversion fails.</param>
    /// <param name="target">The format to write.</param>
    /// <param name="options">Mapping and per-format settings, or <see langword="null"/> for the defaults.</param>
    /// <param name="cancellationToken">Cancels the conversion.</param>
    /// <returns>What was written and what the target format could not hold.</returns>
    /// <exception cref="NotSupportedException">A workbook format has no provider in <see cref="DataConversionOptions.Formats"/>; the message names the package to add.</exception>
    /// <exception cref="OfficeConversionException">
    /// The sheet selects nothing, a sheet or range is given between two workbook formats, or
    /// <see cref="OfficeOutputOptions.LossPolicy"/> is <see cref="OfficeLossPolicy.Fail"/> and the target loses data.
    /// </exception>
    public static OfficeConversionReport Convert(Stream input, DataFormat source, Stream output, DataFormat target,
        DataConversionOptions? options = null, CancellationToken cancellationToken = default) {
        if (input == null) throw new ArgumentNullException(nameof(input));
        if (output == null) throw new ArgumentNullException(nameof(output));
        if (DataFormats.IsWorkbook(source) || DataFormats.IsWorkbook(target))
            return WorkbookConversion.ConvertTo(input, source, output, target, options, cancellationToken);
        return DataConversionEngine.Convert(input, source, output, target, options, cancellationToken);
    }

    /// <summary>
    /// Converts one file to another, taking both formats from the extensions. The target is written to a temporary file
    /// next to it and published only when the conversion succeeds; <see cref="OfficeOutputOptions.FileConflict"/> decides what
    /// happens to an existing target.
    /// </summary>
    /// <exception cref="NotSupportedException">
    /// An extension names no format this package converts, or the output is <c>.xlsm</c>, <c>.xltx</c>, <c>.xltm</c>,
    /// <c>.xlam</c>, <c>.jsonc</c> or <c>.json5</c>, which are read but not written.
    /// </exception>
    /// <remarks>
    /// A <c>.jsonc</c> input is read as JSON with comments and trailing commas, and a <c>.json5</c> input as JSON5. Comments are
    /// dropped, unless <see cref="DataConversionOptions.JsonReader"/> allows them for <c>.jsonc</c> and the target holds comments.
    /// </remarks>
    public static OfficeConversionReport Convert(string inputPath, string outputPath, DataConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        DataFormat source = RequireFormat(inputPath, nameof(inputPath));
        DataFormat target = RequireFormat(outputPath, nameof(outputPath));
        if (OfficeRelaxedJson.WhyNotWritten(outputPath) is { } reason) throw new NotSupportedException(reason);
        if (DataFormats.IsInputOnly(Path.GetExtension(outputPath)))
            throw new NotSupportedException("'" + Path.GetExtension(outputPath) + "' is read as Excel input but not written; write .xlsx instead.");
        using var input = new FileStream(inputPath, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, FileOptions.SequentialScan);
        options = DataConversionOptions.ForInput(options, inputPath);
        return DataConversionEngine.SaveToPath(outputPath, options, stream => Convert(input, source, stream, target, options, cancellationToken), cancellationToken);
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
    /// Gets the format a file extension names: <c>.json</c>/<c>.jsonc</c>/<c>.json5</c>, <c>.jsonl</c>/<c>.ndjson</c>, <c>.yaml</c>/<c>.yml</c>,
    /// <c>.toml</c>, <c>.xml</c>, <c>.csv</c>, <c>.tsv</c>/<c>.tab</c>, <c>.xlsx</c>/<c>.xlsm</c>/<c>.xltx</c>/<c>.xltm</c>/<c>.xlam</c>,
    /// <c>.xlsb</c>, <c>.xls</c> or <c>.ods</c>; otherwise <see langword="null"/>.
    /// </summary>
    public static DataFormat? FormatFromPath(string? path) => DataFormats.FromExtension(path);

    /// <summary>
    /// Gets the file extensions, lowercase with a leading dot, of the formats <c>Convert</c> reads, or writes when
    /// <paramref name="output"/> is set, with <paramref name="options"/>: every text format, and each workbook format a
    /// provider in <see cref="DataConversionOptions.Formats"/> handles. <c>.xlsm</c>, <c>.xltx</c>, <c>.xltm</c> and
    /// <c>.xlam</c> are read as XLSX but not written; <c>.jsonc</c> and <c>.json5</c> are read as JSON but not written.
    /// </summary>
    public static IReadOnlyList<string> SupportedExtensions(DataConversionOptions? options = null, bool output = false) {
        var extensions = new List<string>();
        foreach (KeyValuePair<string, DataFormat> known in DataFormats.Extensions) {
            if (IsSupported(known.Value, options) && !(output && DataFormats.IsInputOnly(known.Key))) extensions.Add(known.Key);
        }

        return extensions;
    }

    /// <summary>
    /// Gets whether <c>Convert</c> reads and writes <paramref name="format"/> with <paramref name="options"/>: text formats
    /// always, workbook formats when a provider in <see cref="DataConversionOptions.Formats"/> handles them.
    /// </summary>
    public static bool IsSupported(DataFormat format, DataConversionOptions? options = null) =>
        !DataFormats.IsWorkbook(format) || WorkbookConversion.FindProvider(options, format) != null;

    /// <summary>Lists the sheets of a workbook, read by the provider for <paramref name="format"/>.</summary>
    /// <param name="input">The workbook, from its current position; a stream that cannot seek is read into a temporary file first. Left open.</param>
    /// <param name="format">A workbook format.</param>
    /// <param name="options">Supplies the provider through <see cref="DataConversionOptions.Formats"/>.</param>
    /// <param name="cancellationToken">Cancels the read.</param>
    /// <exception cref="ArgumentException"><paramref name="format"/> is not a workbook format.</exception>
    /// <exception cref="NotSupportedException">No provider handles <paramref name="format"/>; the message names the package to add.</exception>
    public static IReadOnlyList<string> ReadSheetNames(Stream input, DataFormat format, DataConversionOptions? options = null,
        CancellationToken cancellationToken = default) {
        if (input == null) throw new ArgumentNullException(nameof(input));
        OfficeIMO.Data.OfficeTableFormat provider = WorkbookProvider(format, options);
        Stream? spooled = null;
        try {
            if (!input.CanSeek) input = spooled = DataConversionEngine.Spool(input, cancellationToken, format, options);
            return provider.ReadTableNames(input, DataFormats.Id(format), cancellationToken);
        } finally {
            spooled?.Dispose();
        }
    }

    /// <summary>
    /// Opens the rows of one sheet of a workbook: <see cref="DataConversionOptions.Sheet"/>, or the first sheet, limited to
    /// <see cref="DataConversionOptions.Range"/>. Column types are inferred when <see cref="DataConversionOptions.InferTypes"/> is set.
    /// </summary>
    /// <param name="input">The workbook, which must be seekable; it stays open and must outlive the reader.</param>
    /// <param name="format">A workbook format.</param>
    /// <param name="options">Supplies the provider and the sheet selection.</param>
    /// <param name="hasHeaderRow">Whether the first row holds the column names.</param>
    /// <param name="cancellationToken">Cancels reading.</param>
    /// <exception cref="ArgumentException"><paramref name="format"/> is not a workbook format, or <paramref name="input"/> cannot seek.</exception>
    /// <exception cref="NotSupportedException">No provider handles <paramref name="format"/>; the message names the package to add.</exception>
    /// <exception cref="OfficeConversionException">The workbook has no sheets, or not the one named.</exception>
    public static DbDataReader OpenSheet(Stream input, DataFormat format, DataConversionOptions? options = null, bool hasHeaderRow = true,
        CancellationToken cancellationToken = default) {
        if (input == null) throw new ArgumentNullException(nameof(input));
        if (!input.CanSeek) throw new ArgumentException("The stream must be seekable.", nameof(input));
        OfficeIMO.Data.OfficeTableFormat provider = WorkbookProvider(format, options);
        string id = DataFormats.Id(format), name = DataFormats.Name(format);
        IReadOnlyList<string> names = provider.ReadTableNames(input, id, cancellationToken);
        string? sheet = options?.Sheet;
        string table = sheet == null
            ? names.Count > 0 ? names[0] : throw WorkbookConversion.RequestInvalid("The workbook has no worksheets.", name, "Data")
            : names.FirstOrDefault(candidate => string.Equals(candidate, sheet, StringComparison.OrdinalIgnoreCase))
                ?? throw WorkbookConversion.RequestInvalid("Sheet '" + sheet + "' was not found. The workbook has: " + string.Join(", ", names) + ".", name, "Data");
        return provider.OpenReader(input, id, new OfficeIMO.Data.OfficeTableReadRequest {
            Table = table, Range = options?.Range, HasHeaderRow = hasHeaderRow, InferTypes = options?.InferTypes ?? false
        }, cancellationToken);
    }

    private static OfficeIMO.Data.OfficeTableFormat WorkbookProvider(DataFormat format, DataConversionOptions? options) {
        if (!DataFormats.IsWorkbook(format)) throw new ArgumentException(DataFormats.Name(format) + " is not a workbook format.", nameof(format));
        return WorkbookConversion.Provider(options, format);
    }

    internal static DataFormat RequireFormat(string path, string parameter) {
        if (string.IsNullOrWhiteSpace(path)) throw new ArgumentException("A path is required.", parameter);
        return DataFormats.FromExtension(path)
            ?? throw new NotSupportedException("'" + Path.GetExtension(path) + "' names no data format this conversion reads or writes.");
    }
}
