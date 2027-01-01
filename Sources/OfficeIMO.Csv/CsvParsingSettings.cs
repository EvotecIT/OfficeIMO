#nullable enable

using System.Globalization;
using System.Text;

namespace OfficeIMO.Csv;

// Shared parser configuration; public load and reader options retain distinct contracts.
internal sealed class CsvParsingSettings
{
    private const char DefaultDelimiter = ',';

    /// <summary>Default maximum complete stream input size (256 MiB).</summary>
    public const long DefaultMaxInputBytes = 256L * 1024L * 1024L;

    /// <summary>Default maximum physical lines inspected while deciding whether a quoted comment continues.</summary>
    public const int DefaultMaxCommentContinuationLines = 64;

    /// <summary>
    /// Gets or sets whether the first record in the file represents the header row. Default is <c>true</c>.
    /// Ignored when <see cref="Headers"/> is provided; in that case the first record is treated as data.
    /// </summary>
    public bool HasHeaderRow { get; set; } = true;

    /// <summary>
    /// Gets or sets explicit header names to use for the CSV data. When provided, no input row is consumed as the header.
    /// </summary>
    public string[]? Headers { get; set; }

    /// <summary>
    /// Gets or sets the number of parsed records to skip before header discovery or data emission. Default is <c>0</c>.
    /// </summary>
    public int SkipInitialRecords { get; set; }

    /// <summary>
    /// Gets or sets whether comment rows are skipped while discovering the header. Default is <c>true</c>.
    /// Comment rows are identified by <see cref="CommentCharacter"/>.
    /// </summary>
    public bool SkipCommentRowsBeforeHeader { get; set; } = true;

    /// <summary>
    /// Gets or sets whether comment rows are skipped throughout the file. Default is <c>false</c>.
    /// Comment rows are identified by <see cref="CommentCharacter"/>.
    /// </summary>
    public bool SkipCommentRows { get; set; }

    /// <summary>
    /// Gets or sets the maximum number of physical continuation lines inspected for a quoted comment record.
    /// Once the limit is reached, buffered lines are replayed as ordinary input instead of being retained while
    /// searching for a closing quote. Defaults to <see cref="DefaultMaxCommentContinuationLines"/>.
    /// </summary>
    public int MaxCommentContinuationLines { get; set; } = DefaultMaxCommentContinuationLines;

    /// <summary>
    /// Gets or sets the character that identifies a comment row when it appears at the start of a record. Default is <c>#</c>.
    /// </summary>
    public char CommentCharacter { get; set; } = '#';

    /// <summary>
    /// Gets or sets whether W3C Extended Log File Format <c>#Fields:</c> rows are recognized as headers. Default is <c>true</c>.
    /// </summary>
    public bool RecognizeW3CFieldsHeader { get; set; } = true;

    /// <summary>
    /// Gets or sets whether blank header names are replaced with generated names such as <c>H1</c>. Default is <c>true</c>.
    /// </summary>
    public bool GenerateMissingHeaderNames { get; set; } = true;

    /// <summary>
    /// Gets or sets how duplicate header names are handled. Default renames duplicate headers to keep name-based row access unambiguous.
    /// </summary>
    public CsvDuplicateHeaderBehavior DuplicateHeaderBehavior { get; set; } = CsvDuplicateHeaderBehavior.Rename;

    /// <summary>
    /// Gets or sets a token that should be materialized as <c>null</c> when loading rows into a <see cref="CsvDocument"/>.
    /// Raw string streaming callbacks preserve the source text.
    /// </summary>
    public string? NullValue { get; set; }

    /// <summary>
    /// Gets or sets additional date/time formats used by typed row conversion and schema validation.
    /// </summary>
    public string[]? DateTimeFormats { get; set; }

    /// <summary>Gets or sets whether text that matches none of <see cref="DateTimeFormats"/> is still parsed.</summary>
    public bool AllowOtherDateTimeFormats { get; set; }

    private DateTimeFormatList? _formatsAllowingOther;

    /// <summary>The listed formats with the rule for text that matches none of them.</summary>
    internal IReadOnlyList<string>? EffectiveDateTimeFormats =>
        DateTimeFormatList.Create(DateTimeFormats, AllowOtherDateTimeFormats, ref _formatsAllowingOther);

    /// <summary>Gets or sets the collection that receives cells that cannot be converted while rows are mapped.</summary>
    public DataMappingErrorCollection? MappingErrors { get; set; }

    /// <summary>
    /// Gets or sets whether schema and row-mapping failures may include source values.
    /// Defaults to <see cref="DataMappingErrorValuePolicy.Include"/> for compatibility.
    /// </summary>
    public DataMappingErrorValuePolicy MappingErrorValuePolicy { get; set; } = DataMappingErrorValuePolicy.Include;

    /// <summary>
    /// Gets or sets how malformed quoted fields are handled. Default is <see cref="CsvQuoteParsingMode.Lenient"/>
    /// to preserve common PowerShell-style import behavior.
    /// </summary>
    public CsvQuoteParsingMode QuoteParsingMode { get; set; } = CsvQuoteParsingMode.Lenient;

    /// <summary>
    /// Whether raw record reads treat quotes that enclose no field as text, so damaged quoting neither merges rows
    /// nor fails the read. Applies to single-character delimiters and the standard quote.
    /// </summary>
    internal bool RecoverStrayQuotes { get; set; }

    /// <summary>Set while records are read to detect the delimiter instead of their values.</summary>
    internal CsvDetectionSplit? DetectionSplit { get; set; }

    /// <summary>Gets or sets escape decoding for unquoted fields.</summary>
    public CsvEscapeMode EscapeMode { get; set; }

    /// <summary>Gets or sets the character that encloses quoted fields. Default is <c>"</c>.</summary>
    public char QuoteCharacter { get; set; } = '"';

    /// <summary>
    /// Gets or sets the character that escapes the quote character, or itself, inside quoted fields. Leave unset to
    /// double the quote character as RFC 4180 does; a doubled quote character is also accepted when it is set.
    /// </summary>
    public char? EscapeCharacter { get; set; }

    /// <summary>Gets whether fields use a quote or escape character other than the RFC 4180 double quote.</summary>
    internal bool UsesCustomQuoting
    {
        get
        {
            if (QuoteCharacter == '"' && (EscapeCharacter is null || EscapeCharacter == '"'))
            {
                return false;
            }

            if (QuoteCharacter is '\r' or '\n' || EscapeCharacter is '\r' or '\n')
            {
                throw new ArgumentException("Quote and escape characters cannot be line breaks.");
            }

            return true;
        }
    }

    /// <summary>Gets the effective escape character: the quote character itself unless another one is set.</summary>
    internal char EffectiveEscapeCharacter => EscapeCharacter ?? QuoteCharacter;

    /// <summary>Gets whether quote characters are ordinary data, so every physical line is one record.</summary>
    internal bool QuotesAreData => QuoteParsingMode == CsvQuoteParsingMode.None;

    /// <summary>
    /// Whether a field read by the general parser is the null marker. Backslash escapes can decode to the marker's
    /// text, so for those dialects the parser returns the <see cref="NullValue"/> instance for the marker itself.
    /// </summary>
    internal bool IsNullMarker(string value) => NullValue is { } marker &&
        (DecodesBackslashEscapes ? ReferenceEquals(value, marker) : string.Equals(value, marker, StringComparison.Ordinal));

    /// <summary>Gets whether fields need backslash escape decoding after splitting.</summary>
    internal bool DecodesBackslashEscapes => EscapeMode switch
    {
        CsvEscapeMode.None => false,
        CsvEscapeMode.Backslash when QuotesAreData => true,
        CsvEscapeMode.Backslash => throw new ArgumentException(
            "Backslash escapes require QuoteParsingMode.None; quoted fields already protect delimiters and line breaks."),
        _ => throw new ArgumentOutOfRangeException(nameof(EscapeMode))
    };

    /// <summary>
    /// Gets or sets columns appended to every loaded row, useful for source file names, import timestamps, or batch metadata.
    /// </summary>
    public IReadOnlyDictionary<string, object?>? StaticColumns { get; set; }

    /// <summary>
    /// Gets or sets how parsed records are handled when their field count differs from the header count.
    /// Default pads missing fields and ignores extras, matching common PowerShell CSV import behavior.
    /// </summary>
    public CsvColumnCountMismatchPolicy ColumnCountMismatchPolicy { get; set; } = CsvColumnCountMismatchPolicy.PadMissingFieldsAndIgnoreExtraFields;

    /// <summary>
    /// Gets or sets the field delimiter character. Default is <c>,</c>.
    /// </summary>
    public char Delimiter { get; set; } = DefaultDelimiter;

    /// <summary>
    /// Gets or sets the field delimiter text. Leave unset to use <see cref="Delimiter"/>.
    /// Single-character values keep the optimized character delimiter path; longer values enable flexible delimiter parsing.
    /// </summary>
    public string? DelimiterText { get; set; }

    /// <summary>
    /// Gets or sets whether the delimiter should be detected from the first meaningful records.
    /// Detection is opt-in and leaves <see cref="Delimiter"/> unchanged when no candidate clearly fits.
    /// </summary>
    public bool DetectDelimiter { get; set; }

    /// <summary>
    /// Gets or sets delimiter candidates used when <see cref="DetectDelimiter"/> is enabled.
    /// Defaults to comma, semicolon, pipe, and tab.
    /// </summary>
    public char[]? DelimiterCandidates { get; set; }

    /// <summary>
    /// Gets or sets whether leading and trailing whitespace should be trimmed from unquoted fields. Default is <c>false</c>.
    /// </summary>
    public bool TrimWhitespace { get; set; }

    /// <summary>
    /// Gets or sets the culture used for type conversions when reading. Defaults to <see cref="CultureInfo.InvariantCulture"/>.
    /// </summary>
    public CultureInfo Culture { get; set; } = CultureInfo.InvariantCulture;

    /// <summary>
    /// Gets or sets whether empty lines should be preserved. Default is <c>false</c> (empty lines are ignored).
    /// </summary>
    public bool AllowEmptyLines { get; set; }

    internal CsvLoadMode Mode { get; set; } = CsvLoadMode.InMemory;

    /// <summary>
    /// Gets or sets the text encoding to use when reading from files. Defaults to UTF-8 if not provided.
    /// </summary>
    public Encoding? Encoding { get; set; }

    /// <summary>
    /// Gets or sets whether an input BOM may select the decoding encoding. Default is true.
    /// When false, the configured encoding remains authoritative and its own preamble is
    /// accepted. Use an encoding with exception fallback to reject invalid encoded input.
    /// This applies to byte-based file and stream APIs; text inputs are already decoded.
    /// </summary>
    public bool DetectEncodingFromByteOrderMarks { get; set; } = true;

    /// <summary>
    /// Gets or sets compression used when reading from files. Default infers compression from the file extension.
    /// </summary>
    public CsvCompressionType CompressionType { get; set; } = CsvCompressionType.Auto;

    /// <summary>
    /// Gets or sets an optional limit for decompressed bytes read from compressed CSV files. The default is 256 MiB for APIs
    /// that hold the whole input in memory. Streamed reads (readers, data readers and row enumeration) go on past it while the
    /// data stays within 200 times the compressed bytes read. Set to <c>null</c> only for trusted inputs.
    /// </summary>
    public long? MaxDecompressedBytes
    {
        get => _maxDecompressedBytes;
        set
        {
            _maxDecompressedBytes = value;
            _hasMaxDecompressedBytes = true;
        }
    }

    private long? _maxDecompressedBytes = DefaultMaxInputBytes;
    private bool _hasMaxDecompressedBytes;

    /// <summary>
    /// Gets or sets the maximum number of input bytes. APIs that hold the whole input in memory (loading a document,
    /// buffering a stream) default to 256 MiB so untrusted inputs cannot be buffered without bound. Streamed reads
    /// (readers, data readers and row enumeration) apply a limit only when one is set here.
    /// </summary>
    public long MaxInputBytes { get => _maxInputBytes ?? DefaultMaxInputBytes; set => _maxInputBytes = value; }

    private long? _maxInputBytes;

    /// <summary>Set by reader options, whose reads stream their input.</summary>
    internal bool StreamsInput { get; set; }

    /// <summary>
    /// The limit a read through an input stream applies: an explicit <see cref="MaxInputBytes"/>, otherwise none for
    /// streamed reads and the in-memory default for document loads.
    /// </summary>
    internal long EffectiveInputLimit => _maxInputBytes
        ?? (ReadsAsStream ? long.MaxValue : DefaultMaxInputBytes);

    /// <summary>Whether decompressed data may pass the default limit in proportion to the compressed bytes read.</summary>
    internal bool DecompressedLimitGrows => ReadsAsStream && !_hasMaxDecompressedBytes;

    private bool ReadsAsStream => StreamsInput || Mode == CsvLoadMode.Stream;

    /// <summary>The cancellation token of the read these settings belong to.</summary>
    internal CancellationToken CancellationToken { get; set; }

    internal CancellationToken OperationCancellationToken { get; set; }

    /// <summary>How often <see cref="ProgressCallback"/> is called, in emitted records; <c>0</c> disables it.</summary>
    public int ProgressReportInterval { get; set; } = 10_000;

    /// <summary>The progress receiver the caller configured; <see cref="BeginRead"/> binds it to one read.</summary>
    public IProgress<CsvProgress>? Progress { get; set; }

    /// <summary>The progress sink of the read these settings belong to.</summary>
    public Action<CsvProgress>? ProgressCallback { get; set; }

    /// <summary>Whether skipped records are recorded in <see cref="ParseErrors"/>.</summary>
    public bool CollectParseErrors => ParseErrors is not null;

    /// <summary>How parse errors are handled. Default throws on the first one.</summary>
    public CsvParseErrorAction ParseErrorAction { get; set; } = CsvParseErrorAction.Throw;

    /// <summary>The maximum number of skipped records before parsing fails; negative for no limit. Default is <c>100</c>.</summary>
    public int MaxParseErrors { get; set; } = 100;

    /// <summary>The records skipped by the read these settings belong to; set by <see cref="BeginRead"/>.</summary>
    public List<CsvParseError>? ParseErrors { get; set; }

    /// <summary>
    /// Attaches the cancellation token and progress sink of one read, and a fresh error list when malformed records
    /// are skipped. Called on a copy at every public entry point, so options can be reused.
    /// </summary>
    internal void BeginRead(CancellationToken cancellationToken)
    {
        CancellationToken = cancellationToken;
        ProgressCallback = Progress is null ? null : Progress.Report;
        ParseErrors = ParseErrorAction == CsvParseErrorAction.SkipRow ? new List<CsvParseError>() : null;
    }

    /// <summary>
    /// Gets or sets an optional maximum length for any parsed field.
    /// </summary>
    public int? MaxFieldLength { get; set; }

    /// <summary>
    /// Gets or sets an optional maximum length for fields parsed from quoted records.
    /// </summary>
    public int? MaxQuotedFieldLength { get; set; }

    /// <summary>
    /// Gets or sets whether curly quote characters are normalized to straight quotes while reading.
    /// </summary>
    public bool NormalizeQuotes { get; set; }

    /// <summary>
    /// Gets or sets whether repeated string values are reused through a per-read string cache.
    /// </summary>
    public bool InternStrings { get; set; }

    /// <summary>
    /// Creates an options copy with mutable collections snapshotted for deferred reads.
    /// </summary>
    internal CsvParsingSettings Clone()
    {
        var clone = (CsvParsingSettings)MemberwiseClone();
        if (Culture is { IsReadOnly: false }) clone.Culture = (CultureInfo)Culture.Clone();
        if (Encoding is { IsReadOnly: false }) clone.Encoding = (Encoding)Encoding.Clone();
        clone.OperationCancellationToken = default;
        clone.Headers = Headers is null ? null : (string[])Headers.Clone();
        clone.DateTimeFormats = DateTimeFormats is null ? null : (string[])DateTimeFormats.Clone();
        clone.DelimiterCandidates = DelimiterCandidates is null ? null : (char[])DelimiterCandidates.Clone();
        // ParseErrors belongs to the read, not the configuration: internal snapshots of one read share the list.
        if (StaticColumns is not null)
        {
            var staticColumns = new Dictionary<string, object?>(StaticColumns.Count);
            foreach (var column in StaticColumns)
            {
                staticColumns.Add(column.Key, column.Value);
            }

            clone.StaticColumns = staticColumns;
        }

        return clone;
    }

    public static implicit operator CsvParsingSettings(CsvLoadOptions options) => options.Parsing;
}
