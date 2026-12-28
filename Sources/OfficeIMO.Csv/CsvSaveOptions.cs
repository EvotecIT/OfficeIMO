using OfficeIMO.Core.Internal;
using System.Globalization;
using System.IO.Compression;
using System.Text;

namespace OfficeIMO.Csv;

/// <summary>
/// Options controlling how CSV content is serialized.
/// </summary>
/// <remarks>
/// <para>The dialect settings (<see cref="Delimiter"/>, <see cref="OfficeOutputOptions.Culture"/> and <see cref="Encoding"/>) are
/// optional. Left unset, a document save keeps the dialect the document was loaded or created with, and a writer uses comma,
/// the invariant culture and UTF-8 without a byte-order mark.</para>
/// <para><see cref="OfficeOutputOptions.LossPolicy"/> defaults to <see cref="OfficeLossPolicy.Fail"/>, as on every save; CSV
/// output keeps every field, so the only loss is a character <see cref="Encoding"/> cannot represent. It throws an
/// <see cref="EncoderFallbackException"/>, and <see cref="OfficeLossPolicy.Report"/> writes the encoding's replacement instead. <see cref="OfficeOutputOptions.FileConflict"/> applies to path saves
/// that replace the file; <see cref="Append"/> adds to an existing file instead, and with
/// <see cref="OfficeFileConflictPolicy.Fail"/> it requires a new file. <see cref="OfficeOutputOptions.MaxOutputBytes"/> limits
/// the bytes written to a path or stream; a caller-supplied <see cref="TextWriter"/> receives characters, so its output is the
/// caller's to bound. <see cref="OfficeFileConflictPolicy.Rename"/> is not supported. CSV writing reports no progress, so <see cref="OfficeOutputOptions.Progress"/> must stay null.</para>
/// </remarks>
[PowerForge.Fluent.Fluent]
public partial class CsvSaveOptions : OfficeOutputOptions
{
    private string _newLine = "\r\n";
    private CsvQuoteMode _quoteMode = CsvQuoteMode.AsNeeded;
    internal bool HasExplicitNewLine { get; private set; }
    internal bool HasExplicitQuoteMode { get; private set; }
    private const char DefaultDelimiter = ',';
    internal CsvFormulaInjectionPolicy? ConfiguredFormulaInjectionPolicy { get; private set; }

    /// <summary>Creates save options with the defaults.</summary>
    public CsvSaveOptions()
    {
        LossPolicy = OfficeLossPolicy.Fail;
    }

    /// <summary>
    /// Gets or sets the field delimiter character, or <see langword="null"/> (the default) for the document's own delimiter;
    /// writers use <c>,</c>.
    /// </summary>
    public char? Delimiter { get; set; }

    /// <summary>The delimiter writers use.</summary>
    internal char DelimiterChar => Delimiter ?? DefaultDelimiter;

    internal bool RefusesExistingFile => FileConflict == OfficeFileConflictPolicy.Fail;

    /// <summary>The culture writers format values with.</summary>
    internal CultureInfo ValueCulture => Culture ?? CultureInfo.InvariantCulture;

    /// <summary>
    /// Gets or sets the field delimiter text. Leave unset to use <see cref="Delimiter"/>.
    /// Single-character values keep the optimized character delimiter path; longer values enable flexible delimiter writing.
    /// </summary>
    public string? DelimiterText { get; set; }

    /// <summary>
    /// Gets or sets the newline sequence written between records. Default is CRLF (<c>"\r\n"</c>), as RFC 4180
    /// specifies, on every platform.
    /// </summary>
    public string NewLine
    {
        get => _newLine;
        set { _newLine = value; HasExplicitNewLine = true; }
    }

    /// <summary>
    /// Gets or sets whether to include the header row when writing. Default is <c>true</c>.
    /// </summary>
    public bool IncludeHeaderRow { get; set; } = true;

    /// <summary>
    /// Gets or sets the text encoding used when writing to files or streams, or <see langword="null"/> (the default) for the
    /// document's own encoding; writers use UTF-8 without a byte-order mark.
    /// </summary>
    public Encoding? Encoding { get; set; }

    /// <summary>
    /// Gets or sets compression used when writing files. Default infers compression from the file extension.
    /// </summary>
    public CsvCompressionType CompressionType { get; set; } = CsvCompressionType.Auto;

    /// <summary>
    /// Gets or sets the compression level used when writing compressed CSV files.
    /// </summary>
    public CompressionLevel CompressionLevel { get; set; } = CompressionLevel.Optimal;

    /// <summary>
    /// Gets or sets the token written for <c>null</c> values. Defaults to an empty field.
    /// </summary>
    public string? NullValue { get; set; }

    /// <summary>
    /// Gets or sets a custom date/time format used when writing <see cref="DateTime"/> and <see cref="DateTimeOffset"/> values.
    /// </summary>
    public string? DateTimeFormat { get; set; }

    /// <summary>
    /// Gets or sets whether date/time values are converted to UTC before formatting.
    /// </summary>
    public bool ConvertToUtc { get; set; }

    /// <summary>
    /// Gets or sets whether file output appends to an existing CSV file. Applies only to path saves.
    /// </summary>
    public bool Append { get; set; }

    /// <summary>
    /// Gets or sets how formula-like values are handled before writing CSV output. Default preserves values exactly.
    /// </summary>
    public CsvFormulaInjectionPolicy FormulaInjectionPolicy
    {
        get => ConfiguredFormulaInjectionPolicy ?? CsvFormulaInjectionPolicy.Preserve;
        set => ConfiguredFormulaInjectionPolicy = value;
    }

    /// <summary>
    /// Gets or sets when fields are quoted. Default quotes only fields that need quoting.
    /// </summary>
    public CsvQuoteMode QuoteMode
    {
        get => _quoteMode;
        set { _quoteMode = value; HasExplicitQuoteMode = true; }
    }

    /// <summary>
    /// Gets or sets escape encoding for fields. Default is <see cref="CsvEscapeMode.None"/>.
    /// <see cref="CsvEscapeMode.Backslash"/> requires <see cref="QuoteMode"/> to be <see cref="CsvQuoteMode.Never"/>.
    /// </summary>
    public CsvEscapeMode EscapeMode { get; set; }

    /// <summary>
    /// Gets or sets whether fields are written unchanged when <see cref="QuoteMode"/> is <see cref="CsvQuoteMode.Never"/>, even when they
    /// contain the delimiter or a line break, as PowerShell's <c>ConvertTo-Csv -UseQuotes Never</c> does. Such output cannot always be read
    /// back. By default those fields are refused.
    /// </summary>
    public bool WriteUnquotedFieldsLiterally { get; set; }

    // Writers carry one quote-mode value; literal and backslash-escaped output are internal unquoted variants.
    internal CsvQuoteMode ResolvedQuoteMode => EscapeMode switch
    {
        CsvEscapeMode.None when QuoteMode == CsvQuoteMode.Never && WriteUnquotedFieldsLiterally => CsvWriter.LiteralUnquotedQuoteMode,
        CsvEscapeMode.None => QuoteMode,
        CsvEscapeMode.Backslash when QuoteMode == CsvQuoteMode.Never => CsvWriter.BackslashEscapedQuoteMode,
        CsvEscapeMode.Backslash => throw new ArgumentException(
            "Backslash escapes require QuoteMode.Never; quoted fields already protect delimiters and line breaks."),
        _ => throw new ArgumentOutOfRangeException(nameof(EscapeMode))
    };

    /// <summary>
    /// Gets or sets the character that encloses quoted fields. Default is <c>"</c>. Fields that contain it are quoted.
    /// </summary>
    public char QuoteCharacter { get; set; } = '"';

    /// <summary>
    /// Gets or sets the character written before the quote character, and before itself, inside quoted fields, such
    /// as <c>\</c>. Leave unset to double the quote character as RFC 4180 does.
    /// </summary>
    public char? EscapeCharacter { get; set; }

    /// <summary>
    /// Rewrites one complete RFC 4180 record, without its line break, with this options' <see cref="QuoteCharacter"/> and
    /// <see cref="EscapeCharacter"/>. A record is returned unchanged when they are the RFC 4180 defaults.
    /// </summary>
    /// <param name="record">A record written with the double quote as quote and escape character.</param>
    /// <returns>The record with the configured quoting.</returns>
    public string RequoteRecord(string record)
    {
        if (record is null) throw new ArgumentNullException(nameof(record));
        return CsvQuotingTextWriter.RewriteRecord(record, this);
    }

    /// <summary>Gets whether fields use a quote or escape character other than the RFC 4180 double quote.</summary>
    internal bool UsesCustomQuoting =>
        (QuoteCharacter != '"' || (EscapeCharacter is not null && EscapeCharacter != '"'))
        && ResolvedQuoteMode is CsvQuoteMode.AsNeeded or CsvQuoteMode.Always;

    /// <summary>
    /// Gets or sets field names that should always be quoted when <see cref="QuoteMode"/> is <see cref="CsvQuoteMode.AsNeeded"/>.
    /// </summary>
    public IList<string> QuoteFields { get; set; } = new List<string>();

    /// <summary>
    /// Gets or sets bounded, ordered parallel row formatting for data reader and data table writes, or
    /// <see langword="null"/> (the default) to format rows on one thread. Output order always matches source order.
    /// </summary>
    public CsvWriteParallelOptions? ParallelProcessing { get; set; }

    /// <summary>
    /// Creates an independent copy of these save options.
    /// </summary>
    public CsvSaveOptions Clone() => (CsvSaveOptions)CloneCore();

    /// <inheritdoc />
    protected override OfficeOutputOptions CloneCore()
    {
        var clone = (CsvSaveOptions)MemberwiseClone();
        clone.QuoteFields = QuoteFields is null ? null! : new List<string>(QuoteFields);
        clone.ParallelProcessing = ParallelProcessing is null ? null : new CsvWriteParallelOptions {
            MaxDegreeOfParallelism = ParallelProcessing.MaxDegreeOfParallelism,
            BatchSize = ParallelProcessing.BatchSize,
            MaxBufferedCellsPerBatch = ParallelProcessing.MaxBufferedCellsPerBatch
        };
        if (Culture is { IsReadOnly: false }) clone.Culture = (CultureInfo)Culture.Clone();
        if (Encoding is { IsReadOnly: false }) clone.Encoding = (Encoding)Encoding.Clone();
        return clone;
    }

    /// <inheritdoc />
    protected override void ValidateCore()
    {
        ValidateSaveSettings();
    }

    /// <summary>Copies every save setting, including the output settings and <see cref="OfficeOutputOptions.OnReport"/>, to another instance.</summary>
    internal void CopySaveSettingsTo(CsvSaveOptions target)
    {
        var source = (CsvSaveOptions)CloneCore();
        source.CopyOutputOptionsTo(target);
        target.OnReport = OnReport;
        target.Delimiter = source.Delimiter;
        target.DelimiterText = source.DelimiterText;
        target.IncludeHeaderRow = source.IncludeHeaderRow;
        target.Encoding = source.Encoding;
        target.CompressionType = source.CompressionType;
        target.CompressionLevel = source.CompressionLevel;
        target.NullValue = source.NullValue;
        target.DateTimeFormat = source.DateTimeFormat;
        target.ConvertToUtc = source.ConvertToUtc;
        target.Append = source.Append;
        target.EscapeMode = source.EscapeMode;
        target.WriteUnquotedFieldsLiterally = source.WriteUnquotedFieldsLiterally;
        target.QuoteCharacter = source.QuoteCharacter;
        target.EscapeCharacter = source.EscapeCharacter;
        target.QuoteFields = source.QuoteFields;
        target.ParallelProcessing = source.ParallelProcessing;
        target._newLine = source._newLine;
        target.HasExplicitNewLine = source.HasExplicitNewLine;
        target._quoteMode = source._quoteMode;
        target.HasExplicitQuoteMode = source.HasExplicitQuoteMode;
        target.ConfiguredFormulaInjectionPolicy = source.ConfiguredFormulaInjectionPolicy;
    }

    private protected void ValidateSaveSettings()
    {
        if (NewLine is null) throw new ArgumentException("NewLine cannot be null.", nameof(NewLine));
        if (QuoteFields is null) throw new ArgumentException("QuoteFields cannot be null; clear it instead.", nameof(QuoteFields));
        if (Progress != null) throw new ArgumentException("CSV writing reports no progress, so Progress must stay null.", nameof(Progress));
        _ = OfficeFileCommit.ForSave(FileConflict, nameof(FileConflict));
        if (!Enum.IsDefined(typeof(CsvFormulaInjectionPolicy), FormulaInjectionPolicy)) throw new ArgumentOutOfRangeException(nameof(FormulaInjectionPolicy));
        if (!Enum.IsDefined(typeof(CsvQuoteMode), QuoteMode)) throw new ArgumentOutOfRangeException(nameof(QuoteMode));
        // The null marker is written without escapes, so refuse one that no field can hold, or that
        // stands for other text such as \t, before writing any row.
        if (ResolvedQuoteMode == CsvWriter.BackslashEscapedQuoteMode && NullValue is { } marker &&
            (marker.IndexOfAny(new[] { '\r', '\n' }) >= 0 || DelimiterStartsInside(marker) ||
             CsvBackslashEscapes.Decode(marker) != marker))
            throw new ArgumentException("With backslash escapes, NullValue cannot contain the delimiter, a line break or an escape such as \\t.", nameof(NullValue));
    }

    /// <summary>Whether a delimiter is found inside the marker, also one that the delimiter after the field completes.</summary>
    private bool DelimiterStartsInside(string marker)
    {
        string delimiter = CsvWriter.GetDelimiterText(this);
        return (marker + delimiter).IndexOf(delimiter, StringComparison.Ordinal) < marker.Length;
    }

    /// <summary>The validated copy one save or writer works on.</summary>
    internal static CsvSaveOptions Snapshot(CsvSaveOptions? options)
    {
        CsvSaveOptions copy = options?.Clone() ?? new CsvSaveOptions();
        copy.Validate();
        return copy;
    }
}
