using System.Xml;
using OfficeIMO.Json;

namespace OfficeIMO.Data.Conversions;

/// <summary>
/// Settings for structured-data conversions between JSON, JSON Lines, YAML, TOML, XML, CSV, TSV and Excel. One type serves every
/// route, because the routes share one mapping. Format options pass through to each format's own reader and writer.
/// </summary>
/// <remarks>
/// With <see cref="OfficeLossPolicy.Fail"/>, or past <see cref="OfficeOutputOptions.MaxOutputBytes"/>, a conversion leaves a file or a
/// seekable stream unchanged. A stream that can't seek receives the output as it is produced, so it may already hold part of it.
/// <see cref="OfficeOutputOptions.Culture"/> reads and writes CSV numbers and dates; null is the invariant culture. The conversions
/// report no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.
/// </remarks>
[PowerForge.Fluent.Fluent]
public sealed class DataConversionOptions : OfficeOutputOptions {
    /// <summary>
    /// Gets the providers for workbook formats, such as <c>ExcelDataFormats.Provider</c> from
    /// OfficeIMO.Data.Conversions.Excel for XLSX, XLSB and XLS, or <c>OdsDataFormats.Provider</c> from
    /// OfficeIMO.Excel.OpenDocument for ODS. A conversion to or from a workbook format without a provider here fails.
    /// </summary>
    public IList<OfficeIMO.Data.OfficeTableFormat> Formats { get; } = new List<OfficeIMO.Data.OfficeTableFormat>();

    /// <summary>
    /// The path to the rows of a table, in the YAML path grammar (<c>data.items</c>, <c>results[0].rows</c>), for sources
    /// whose rows sit below the root, such as API responses. Null takes the rows from the root.
    /// </summary>
    public string? Select { get; set; }

    /// <summary>The worksheet to read from a workbook, by name. Null reads every sheet.</summary>
    public string? Sheet { get; set; }

    /// <summary>The A1 range to read from a worksheet (<c>B2:D40</c>), such as an Excel table's range. Null reads the used range.</summary>
    public string? Range { get; set; }

    /// <summary>
    /// For CSV output, how many rows are read to find the columns before writing; a later row with a value at a new path
    /// fails with a message naming it. 0 reads every row first. Defaults to 1,000. Typed outputs (Excel, data readers)
    /// always read every row, because they also need each column's type.
    /// </summary>
    public int SampleRows { get; set; } = 1000;

    /// <summary>The table columns as header paths, in order. Fixes the column set and lets table output be written in one pass.</summary>
    public IReadOnlyList<string>? Columns { get; set; }

    /// <summary>How arrays inside a row become columns. Defaults to <see cref="DataArrayColumns.Indexed"/>.</summary>
    public DataArrayColumns ArrayColumns { get; set; }

    /// <summary>The separator for <see cref="DataArrayColumns.Join"/>. Defaults to <c>", "</c>.</summary>
    public string ArraySeparator { get; set; } = ", ";

    /// <summary>
    /// Whether untyped values (CSV fields, XML text) are read as numbers, booleans and date-times when their text is
    /// canonical. Null uses each source's default: on for CSV, off for XML.
    /// </summary>
    public bool? InferTypes { get; set; }

    /// <summary>Whether path-shaped table headers (<c>address.city</c>, <c>tags[0]</c>) rebuild nested data. Defaults to true.</summary>
    public bool NestedHeaders { get; set; } = true;

    /// <summary>The root element name for XML output when the data has no single named root. Defaults to <c>root</c>.</summary>
    public string RootName { get; set; } = "root";

    /// <summary>The most columns a table may have before the conversion fails. Defaults to 16,384, Excel's limit.</summary>
    public int MaxColumns { get; set; } = 16_384;

    /// <summary>Writes JSON output as JSON Lines: one line per document, or per item of a single array document.</summary>
    public bool JsonLines { get; set; }

    /// <summary>
    /// JSON parsing settings (comments, trailing commas, depth). Null uses strict RFC 8259 parsing with depth 256. The file
    /// extensions <c>.jsonc</c> and <c>.json5</c> only add to these settings: they allow what their syntax allows and keep
    /// the depth. Comments are skipped unless <see cref="JsonReaderOptions.CommentHandling"/> is
    /// <see cref="JsonCommentHandling.Allow"/>; JSON5 comments are always skipped.
    /// </summary>
    public JsonReaderOptions? JsonReader { get; set; }

    /// <summary>The syntax of JSON input, which only the extension of an input file relaxes.</summary>
    internal JsonSyntax InputSyntax { get; private set; }

    /// <summary>The options to read an input file with: a copy that knows the syntax when the extension names a relaxed one.</summary>
    internal static DataConversionOptions? ForInput(DataConversionOptions? options, string? path) {
        JsonSyntax syntax = JsonSyntaxes.FromPath(path);
        if (syntax == JsonSyntax.Strict) return options;
        DataConversionOptions copy = options?.Clone() ?? new DataConversionOptions();
        copy.InputSyntax = syntax;
        return copy;
    }

    /// <summary>The settings for <see cref="Utf8JsonReader"/>: the caller's, with what JSON with comments allows.</summary>
    internal JsonReaderOptions CreateJsonReader() {
        JsonReaderOptions reader = JsonReader ?? new JsonReaderOptions { MaxDepth = 256 };
        if (InputSyntax == JsonSyntax.Comments) {
            reader.AllowTrailingCommas = true;
            if (reader.CommentHandling == JsonCommentHandling.Disallow) reader.CommentHandling = JsonCommentHandling.Skip;
        }

        return reader;
    }

    /// <summary>JSON output settings. Null writes indented JSON (2 spaces) that keeps non-ASCII text readable.</summary>
    public JsonWriterOptions? JsonWriter { get; set; }

    /// <summary>YAML parsing settings, including the schema and limits. Null uses the YAML 1.2 core schema.</summary>
    public OfficeIMO.Yaml.YamlReaderOptions? YamlReader { get; set; }

    /// <summary>YAML output layout (indentation, sequence style, line endings). Null uses the YAML writer's defaults.</summary>
    public OfficeIMO.Yaml.YamlWriterOptions? YamlWriter { get; set; }

    /// <summary>TOML parsing limits. Null uses the TOML engine's defaults.</summary>
    public OfficeIMO.Toml.TomlReaderOptions? TomlReader { get; set; }

    /// <summary>TOML output settings (line endings). Null writes LF line endings.</summary>
    public OfficeIMO.Toml.TomlWriterOptions? TomlWriter { get; set; }

    /// <summary>
    /// CSV and TSV parsing settings, used as given for both. Null uses the strict profile with a header row for CSV and
    /// the TSV profile (<c>CsvProfile.Tsv</c>) for TSV. With <c>ParseErrorAction.SkipRow</c>, skipped records are
    /// reported as omissions. <see cref="OfficeLossPolicy.Fail"/> rejects the conversion before publication.
    /// </summary>
    public OfficeIMO.Csv.CsvLoadOptions? CsvReader { get; set; }

    /// <summary>
    /// CSV and TSV output settings, used for both. Null writes comma-separated UTF-8 with a header row and CRLF line endings for
    /// CSV, and the TSV profile (tab-separated, no quoting, LF) for TSV. The shared settings of this object (loss policy, output
    /// limit, culture) replace the ones on this nested object for the call.
    /// </summary>
    public OfficeIMO.Csv.CsvSaveOptions? CsvWriter { get; set; }

    /// <summary>XML parsing settings. DTD processing stays prohibited whatever this sets.</summary>
    public XmlReaderSettings? XmlReader { get; set; }

    /// <summary>XML output settings. Null writes indented UTF-8 XML.</summary>
    public XmlWriterSettings? XmlWriter { get; set; }

    /// <summary>Returns an independent copy. Format providers are shared.</summary>
    public DataConversionOptions Clone() => (DataConversionOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore() {
        var copy = new DataConversionOptions {
            Select = Select,
            Sheet = Sheet,
            Range = Range,
            SampleRows = SampleRows,
            Columns = Columns?.ToArray(),
            ArrayColumns = ArrayColumns,
            ArraySeparator = ArraySeparator,
            InferTypes = InferTypes,
            NestedHeaders = NestedHeaders,
            RootName = RootName,
            MaxColumns = MaxColumns,
            JsonLines = JsonLines,
            JsonReader = JsonReader,
            InputSyntax = InputSyntax,
            JsonWriter = JsonWriter,
            YamlReader = YamlReader?.Clone(),
            YamlWriter = YamlWriter?.Clone(),
            TomlReader = TomlReader?.Clone(),
            TomlWriter = TomlWriter?.Clone(),
            CsvReader = CsvReader?.Clone(),
            CsvWriter = CsvWriter?.Clone(),
            XmlReader = XmlReader?.Clone(),
            XmlWriter = XmlWriter?.Clone()
        };
        foreach (OfficeIMO.Data.OfficeTableFormat provider in Formats) copy.Formats.Add(provider);
        CopyOutputOptionsTo(copy);
        return copy;
    }

    /// <inheritdoc />
    protected override void ValidateCore() {
        if (Progress != null) throw new ArgumentException("Data conversions report no progress, so Progress must stay null.", nameof(Progress));
        if (SampleRows < 0) throw new ArgumentOutOfRangeException(nameof(SampleRows), SampleRows, "The sample cannot be negative.");
        if (MaxColumns < 1) throw new ArgumentOutOfRangeException(nameof(MaxColumns), MaxColumns, "The column limit must be positive.");
        if (ArraySeparator == null) throw new ArgumentException("The array separator cannot be null.", nameof(ArraySeparator));
        if (string.IsNullOrWhiteSpace(RootName)) throw new ArgumentException("The root name cannot be empty.", nameof(RootName));
        if (!Enum.IsDefined(typeof(DataArrayColumns), ArrayColumns)) throw new ArgumentOutOfRangeException(nameof(ArrayColumns));
        if (Formats.Contains(null!)) throw new ArgumentException("Formats cannot hold a null provider.", nameof(Formats));
        CsvWriter?.Validate();
    }

    /// <summary>The validated copy one conversion works on, with the shared settings applied to the nested CSV writer options.</summary>
    internal static DataConversionOptions CreateEffective(DataConversionOptions? options) {
        DataConversionOptions effective = options?.Clone() ?? new DataConversionOptions();
        if (effective.CsvWriter != null) effective.ApplyTo(effective.CsvWriter);
        effective.Validate();
        return effective;
    }

    /// <summary>Writer settings for a CSV or TSV target: the caller's, or the defaults of that format.</summary>
    internal OfficeIMO.Csv.CsvSaveOptions CreateCsvSave(bool tsv) {
        OfficeIMO.Csv.CsvSaveOptions save = CsvWriter?.Clone()
            ?? (tsv ? OfficeIMO.Csv.CsvProfiles.CreateSaveOptions(OfficeIMO.Csv.CsvProfile.Tsv) : new OfficeIMO.Csv.CsvSaveOptions());
        ApplyTo(save);
        return save;
    }

    // The conversion itself publishes the file, so the nested writer only ever writes a stream.
    private void ApplyTo(OfficeIMO.Csv.CsvSaveOptions save) {
        CopyOutputOptionsTo(save);
        save.FileConflict = OfficeFileConflictPolicy.Replace;
    }
}
