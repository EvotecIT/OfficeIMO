using OfficeIMO.Core.Internal;
using System.Collections;
using System.Data;
using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Text;

namespace OfficeIMO.Csv;

/// <summary>
/// Represents a CSV document with a fluent, document-centric API. Thread-safe for independent read enumeration; not thread-safe for concurrent mutations on the same instance.
/// </summary>
[PowerForge.Fluent.Fluent]
public sealed partial class CsvDocument : IOfficeDocument
{
    OfficeDocumentFormat IOfficeDocument.Format => OfficeDocumentFormat.Csv;

    private const int FileBufferSize = 256 * 1024;
    // Comparing a few names is faster than hashing one.
    private const int ScannedColumnCount = 16;
    private readonly List<string> _header = new();
    /// <summary>Column positions by name for wide headers; cleared whenever <see cref="_header"/> changes.</summary>
    private Dictionary<string, int>? _columnIndexes;
    private List<CsvRow> _rows = new();
    private CsvLoadMode _mode;
    private CsvStreamingSource? _streamingSource;
    private char _delimiter;
    private string? _delimiterText;
    // Set when the document was read with quotes as data, so default saves keep that dialect.
    private CsvEscapeMode? _unquotedEscapeMode;
    private CultureInfo _culture;
    private Encoding _encoding;
    private CsvColumnCountMismatchPolicy _columnCountMismatchPolicy;
    private IReadOnlyList<string>? _dateTimeFormats;
    private DataMappingErrorCollection? _mappingErrors;
    private DataMappingErrorValuePolicy _mappingErrorValuePolicy;
    private CsvSchema? _schema;
    private bool _rowsAreParsedStringsOnly;

    /// <summary>
    /// Initializes a new in-memory CSV document with default settings.
    /// </summary>
    private CsvDocument()
    {
        _mode = CsvLoadMode.InMemory;
        _delimiter = ',';
        _culture = CultureInfo.InvariantCulture;
        _encoding = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
        _columnCountMismatchPolicy = CsvColumnCountMismatchPolicy.Strict;
    }

    private CsvDocument(
        CsvLoadMode mode,
        char delimiter,
        CultureInfo culture,
        Encoding encoding,
        CsvColumnCountMismatchPolicy columnCountMismatchPolicy,
        IReadOnlyList<string>? dateTimeFormats = null,
        DataMappingErrorValuePolicy mappingErrorValuePolicy = DataMappingErrorValuePolicy.Include)
    {
        _mode = mode;
        _delimiter = delimiter;
        _culture = culture;
        _encoding = encoding;
        _columnCountMismatchPolicy = columnCountMismatchPolicy;
        _dateTimeFormats = dateTimeFormats;
        _mappingErrorValuePolicy = mappingErrorValuePolicy;
    }

    /// <summary>
    /// Creates a CSV document from a sequence of objects by projecting their properties or dictionary keys into columns.
    /// </summary>
    /// <param name="items">Sequence of objects to convert into CSV rows.</param>
    /// <param name="options">The document's dialect: <see cref="CsvSaveOptions.Delimiter"/> or
    /// <see cref="CsvSaveOptions.DelimiterText"/>, <see cref="OfficeOutputOptions.Culture"/> and
    /// <see cref="CsvSaveOptions.Encoding"/>; <see langword="null"/> for a comma and the defaults.</param>
    /// <returns>A populated <see cref="CsvDocument"/>.</returns>
    [RequiresUnreferencedCode("This compatibility overload discovers properties from runtime objects. For NativeAOT, write typed rows with explicit columns or add values directly.")]
    public static CsvDocument FromObjects(IEnumerable<object?> items, CsvSaveOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(items);

        var list = items.ToList();
        if (list.Count == 0)
        {
            throw new ArgumentException("Provide at least one data row.", nameof(items));
        }

        var first = list.FirstOrDefault();
        if (first == null)
        {
            throw new ArgumentException("Data rows cannot be null.", nameof(items));
        }

        var columns = ObjectDataHelpers.GetColumnNames(first);
        if (columns.Count == 0)
        {
            throw new InvalidOperationException("Unable to infer column names. Use objects with properties or dictionaries.");
        }

        var document = new CsvDocument();
        if (options?.DelimiterText is { } delimiterText)
        {
            document.DelimiterText = delimiterText;
        }
        else if (options?.Delimiter is char delimiter)
        {
            document.Delimiter = delimiter;
        }

        if (options?.Culture != null)
        {
            document.Culture = options.Culture;
        }

        if (options?.Encoding != null)
        {
            document.Encoding = options.Encoding;
        }

        document.SetHeaders(columns.ToArray());

        foreach (var item in list)
        {
            if (item == null)
            {
                throw new InvalidOperationException("Data rows cannot contain null entries.");
            }

            var rowValues = new object?[columns.Count];
            for (var i = 0; i < columns.Count; i++)
            {
                rowValues[i] = ObjectDataHelpers.GetValue(item, columns[i]);
            }

            document.AddRow(rowValues);
        }

        return document;
    }

    /// <summary>
    /// Writes a sequence of objects directly as CSV without materializing a <see cref="CsvDocument"/>.
    /// </summary>
    /// <param name="writer">Destination text writer.</param>
    /// <param name="items">Sequence of objects to convert into CSV rows.</param>
    /// <param name="options">Optional save settings.</param>
    [RequiresUnreferencedCode("This compatibility overload discovers properties from runtime objects. For NativeAOT, write typed rows with explicit columns or add values directly.")]
    internal static OfficeConversionReport WriteObjects(TextWriter writer, IEnumerable<object?> items, CsvSaveOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(writer);

        ArgumentNullException.ThrowIfNull(items);

        options = CsvSaveOptions.Snapshot(options);
        RejectTextWriterOptions(options);
        return ReportWrite(options, null, tracked: false, () => WriteObjectsCore(writer, items, options));
    }

    [RequiresUnreferencedCode("This compatibility overload discovers properties from runtime objects. For NativeAOT, write typed rows with explicit columns or add values directly.")]
    private static long WriteObjectsCore(TextWriter writer, IEnumerable<object?> items, CsvSaveOptions options)
    {
        using var objectWriter = new CsvRowWriter(writer, options, leaveOpen: true);
        long rows = 0;
        foreach (var item in items)
        {
            objectWriter.WriteObject(item);
            rows++;
        }

        if (rows == 0)
        {
            throw new ArgumentException("Provide at least one data row.", nameof(items));
        }

        return rows;
    }

    /// <summary>
    /// Writes an <see cref="IDataReader"/> directly as CSV without materializing a <see cref="CsvDocument"/>.
    /// </summary>
    /// <param name="writer">Destination text writer.</param>
    /// <param name="reader">Source data reader positioned before the first row.</param>
    /// <param name="options">Optional save settings.</param>
    /// <param name="cancellationToken">Token observed while projecting and writing rows.</param>
    internal static OfficeConversionReport WriteDataReader(
        TextWriter writer,
        IDataReader reader,
        CsvSaveOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(writer);

        ArgumentNullException.ThrowIfNull(reader);

        options = CsvSaveOptions.Snapshot(options);
        RejectTextWriterOptions(options);

        return ReportWrite(options, null, tracked: false, () => WriteDataReaderCore(writer, reader, options, cancellationToken));
    }

    private static long WriteDataReaderCore(
        TextWriter writer,
        IDataReader reader,
        CsvSaveOptions options,
        CancellationToken cancellationToken)
    {
        using var objectWriter = new CsvRowWriter(writer, options, leaveOpen: true);
        objectWriter.WriteDataReader(reader, cancellationToken);
        return objectWriter.ReaderRows;
    }

    /// <summary>
    /// Writes an open data reader to a CSV file.
    /// </summary>
    /// <param name="path">Destination CSV path.</param>
    /// <param name="reader">Open data reader positioned before the first row.</param>
    /// <param name="options">CSV serialization options.</param>
    /// <param name="cancellationToken">Token observed while projecting and writing rows.</param>
    internal static OfficeConversionReport WriteDataReader(
        string path,
        IDataReader reader,
        CsvSaveOptions? options = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(reader);

        options = CsvSaveOptions.Snapshot(options ?? CsvProfiles.CreateDefaultSaveOptions(path));
        cancellationToken.ThrowIfCancellationRequested();
        return ReportWrite(options, path, tracked: true, () => WritePath(path, options, writer => WriteDataReaderCore(writer, reader, options, cancellationToken)));
    }

    /// <summary>
    /// Writes an open data reader to a CSV stream. A stream that can seek holds only this CSV afterwards and is rewound; when the
    /// write fails or is canceled it keeps its old content. Use <see cref="CreateWriter(Stream, CsvWriterOptions?)"/> to add rows to a stream.
    /// </summary>
    /// <param name="destination">Writable destination stream.</param>
    /// <param name="reader">Open data reader positioned before the first row.</param>
    /// <param name="options">CSV serialization options.</param>
    /// <param name="leaveOpen">Whether the destination stream remains open after writing.</param>
    /// <param name="cancellationToken">Token observed while projecting and writing rows.</param>
    internal static OfficeConversionReport WriteDataReader(
        Stream destination,
        IDataReader reader,
        CsvSaveOptions? options = null,
        bool leaveOpen = true,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);

        if (!destination.CanWrite)
        {
            throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        }
        ArgumentNullException.ThrowIfNull(reader);

        options = CsvSaveOptions.Snapshot(options);
        if (options.Append || options.RefusesExistingFile)
        {
            throw new ArgumentException("Append and FileConflict apply only to path writes.", nameof(options));
        }
        return ReportWrite(options, null, tracked: true, () => WriteStream(destination, options, leaveOpen,
            writer => WriteDataReaderCore(writer, reader, options, cancellationToken), cancellationToken));
    }

    /// <summary>
    /// Saves a sequence of objects directly as CSV without materializing a <see cref="CsvDocument"/>.
    /// </summary>
    /// <param name="path">Destination CSV path.</param>
    /// <param name="items">Sequence of objects to convert into CSV rows.</param>
    /// <param name="options">Optional save settings.</param>
    [RequiresUnreferencedCode("This compatibility overload discovers properties from runtime objects. For NativeAOT, write typed rows with explicit columns or add values directly.")]
    internal static OfficeConversionReport SaveObjects(string path, IEnumerable<object?> items, CsvSaveOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        ArgumentNullException.ThrowIfNull(items);

        options = CsvSaveOptions.Snapshot(options ?? CsvProfiles.CreateDefaultSaveOptions(path));
        return ReportWrite(options, path, tracked: true, () => WritePath(path, options, writer => WriteObjectsCore(writer, items, options)));
    }

    /// <summary>
    /// Gets the document header columns.
    /// </summary>
    public IReadOnlyList<string> Headers => _header;

    /// <summary>
    /// Gets or sets the delimiter used by the document. Setting it replaces a multi-character <see cref="DelimiterText"/>.
    /// </summary>
    public char Delimiter
    {
        get => _delimiter;
        set
        {
            _delimiter = value;
            _delimiterText = null;
            _unquotedEscapeMode = null;
        }
    }

    /// <summary>Gets or sets the complete single- or multi-character delimiter used when parsing and by default when saving.</summary>
    /// <exception cref="ArgumentException">The value is null or empty.</exception>
    public string DelimiterText
    {
        get => _delimiterText ?? _delimiter.ToString();
        set
        {
            ArgumentException.ThrowIfNullOrEmpty(value);
            _delimiter = value[0];
            _delimiterText = value;
            _unquotedEscapeMode = null;
        }
    }

    /// <summary>
    /// Gets or sets the culture used for type conversions.
    /// </summary>
    [PowerForge.Fluent.NoFluent]
    public CultureInfo Culture
    {
        get => _culture;
        set => _culture = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Gets or sets the encoding used when reading or writing files.
    /// </summary>
    public Encoding Encoding
    {
        get => _encoding;
        set => _encoding = value ?? throw new ArgumentNullException(nameof(value));
    }

    /// <summary>
    /// Gets the configured date/time formats used by typed conversions.
    /// </summary>
    public IReadOnlyList<string>? DateTimeFormats => _dateTimeFormats;

    /// <summary>Gets or sets how source values are represented in schema and row-mapping failures.</summary>
    public DataMappingErrorValuePolicy MappingErrorValuePolicy
    {
        get => _mappingErrorValuePolicy;
        set => _mappingErrorValuePolicy = value;
    }

    /// <summary>Returns the document as CSV text.</summary>
    /// <param name="options">Save settings, or null to keep the document's dialect.</param>
    /// <param name="cancellationToken">Cancels the serialization before it starts.</param>
    public string ToCsv(CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        cancellationToken.ThrowIfCancellationRequested();
        return OfficeReportDelivery.Complete(options, "CSV", () => WriteText(ResolveSaveOptions(options)));
    }

    private string WriteText(CsvSaveOptions options)
    {
#if NET8_0_OR_GREATER
        if (CsvWriter.TryWriteInMemoryToString(this, options) is { } text) return OfficeOutputBytes.Check(text, options.Encoding, options);
#endif

        using var writer = new StringWriter();
        CsvWriter.Write(writer, this, options);
        return OfficeOutputBytes.Check(writer.ToString(), options.Encoding, options);
    }

    /// <summary>Returns the document as CSV text in its own dialect; the same as <see cref="ToCsv"/> without options.</summary>
    public override string ToString() => ToCsv();

    /// <summary>The rows held in memory, or null while a stream-mode source still supplies them.</summary>
    internal List<CsvRow>? InMemoryRows => _mode == CsvLoadMode.InMemory || _streamingSource is null ? _rows : null;

    /// <summary>
    /// Returns rows as an enumerable sequence. In streaming mode this is lazy.
    /// </summary>
    public IEnumerable<CsvRow> AsEnumerable()
    {
        if (_mode == CsvLoadMode.InMemory)
        {
            return _rows;
        }

        if (_streamingSource is null)
        {
            return _rows;
        }

        return StreamRows();

        IEnumerable<CsvRow> StreamRows()
        {
            foreach (var values in ReadStreamingRows(probe: false))
            {
                var aligned = AlignParsedObjectValues(values, _header.Count, _columnCountMismatchPolicy);
                yield return new CsvRow(this, aligned);
            }
        }
    }

    /// <summary>
    /// Replaces the header row. Existing rows must have as many values as the new header has columns.
    /// </summary>
    /// <exception cref="ArgumentException">No header names are given.</exception>
    [PowerForge.Fluent.FluentMutator]
    internal CsvDocument SetHeaders(params string[] headers)
    {
        if (headers is null || headers.Length == 0)
        {
            throw new ArgumentException("Header must contain at least one column.", nameof(headers));
        }

        EnsureInMemory();
        ValidateExistingRows(headers.Length);

        _header.Clear();
        _columnIndexes = null;
        _header.AddRange(headers);
        return this;
    }

    /// <summary>Sets the culture used for type conversions.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal CsvDocument SetCulture(CultureInfo culture)
    {
        Culture = culture;
        return this;
    }

    /// <summary>Sets the exact date/time formats of typed row conversion and schema validation.</summary>
    [PowerForge.Fluent.FluentMutator]
    internal CsvDocument SetDateTimeFormats(params string[] formats)
    {
        ArgumentNullException.ThrowIfNull(formats);

        _dateTimeFormats = formats.ToArray();
        return this;
    }

    /// <summary>
    /// Adds a new row to the document.
    /// </summary>
    public CsvDocument AddRow(params object?[] values)
    {
        EnsureInMemory();
        AddRowInternal(values);
        return this;
    }

    /// <summary>
    /// Adds an existing row instance to the document.
    /// </summary>
    public CsvDocument AddRow(CsvRow row)
    {
        EnsureInMemory();
        ArgumentNullException.ThrowIfNull(row);

        if (row.FieldCount != _header.Count)
        {
            throw new CsvException($"Row contains {row.FieldCount} fields but header defines {_header.Count} columns.");
        }

        _rows.Add(row.CloneFor(this));
        return this;
    }

    /// <summary>
    /// Adds a computed column to the document.
    /// </summary>
    public CsvDocument AddColumn(string name, Func<CsvRow, object?> valueFactory)
    {
        EnsureInMemory();
        ArgumentException.ThrowIfNullOrWhiteSpace(name);

        ArgumentNullException.ThrowIfNull(valueFactory);

        if (_header.Any(h => string.Equals(h, name, StringComparison.OrdinalIgnoreCase)))
        {
            throw new CsvException($"Column '{name}' already exists.");
        }

        _header.Add(name);
        _columnIndexes = null;
        for (var i = 0; i < _rows.Count; i++)
        {
            var value = valueFactory(_rows[i]);
            _rows[i].Values = AppendValue(_rows[i].Values, value);
        }

        return this;
    }

    /// <summary>
    /// Removes a column by name.
    /// </summary>
    public CsvDocument RemoveColumn(string name)
    {
        EnsureInMemory();
        if (!TryGetColumnIndexInternal(name, out var index))
        {
            return this;
        }

        _header.RemoveAt(index);
        _columnIndexes = null;
        foreach (var row in _rows)
        {
            var newValues = new object?[row.Values.Length - 1];
            if (index > 0)
            {
                Array.Copy(row.Values, 0, newValues, 0, index);
            }

            var remaining = row.Values.Length - index - 1;
            if (remaining > 0)
            {
                Array.Copy(row.Values, index + 1, newValues, index, remaining);
            }

            row.Values = newValues;
        }

        return this;
    }

    /// <summary>
    /// Filters rows using the provided predicate.
    /// </summary>
    public CsvDocument Filter(Func<CsvRow, bool> predicate)
    {
        EnsureInMemory();
        ArgumentNullException.ThrowIfNull(predicate);

        _rows = _rows.Where(predicate).ToList();
        return this;
    }

    /// <summary>
    /// Sorts rows by a column name.
    /// </summary>
    public CsvDocument SortBy(string columnName, bool descending = false, IComparer<object?>? comparer = null)
    {
        EnsureInMemory();
        var index = GetColumnIndex(columnName);
        comparer ??= NullAwareComparer;
        _rows = descending
            ? _rows.OrderByDescending(r => r.Values[index], comparer).ToList()
            : _rows.OrderBy(r => r.Values[index], comparer).ToList();
        return this;
    }

    /// <summary>
    /// Sorts rows using a typed key selector.
    /// </summary>
    public CsvDocument SortBy<TKey>(Func<CsvRow, TKey> keySelector, bool descending = false, IComparer<TKey>? comparer = null)
    {
        EnsureInMemory();
        _rows = descending
            ? _rows.OrderByDescending(keySelector, comparer ?? Comparer<TKey>.Default).ToList()
            : _rows.OrderBy(keySelector, comparer ?? Comparer<TKey>.Default).ToList();
        return this;
    }

    /// <summary>
    /// Executes a custom transformation.
    /// </summary>
    public CsvDocument Transform(Func<CsvDocument, CsvDocument> transformer)
    {
        ArgumentNullException.ThrowIfNull(transformer);

        return transformer(this);
    }

    /// <summary>
    /// Attaches a schema to the document.
    /// </summary>
    public CsvDocument EnsureSchema(Action<CsvSchemaBuilder> buildAction)
    {
        ArgumentNullException.ThrowIfNull(buildAction);

        var builder = new CsvSchemaBuilder();
        buildAction(builder);
        _schema = builder.Build();
        return this;
    }

    /// <summary>
    /// Validates the document against the configured schema and returns the errors, empty when the document is valid or
    /// has no schema.
    /// </summary>
    public IReadOnlyList<CsvValidationError> Validate()
    {
        return _schema is null ? Array.Empty<CsvValidationError>() : CsvValidator.Validate(this, _schema);
    }

    /// <summary>
    /// Validates and throws when validation fails.
    /// </summary>
    public CsvDocument ValidateOrThrow()
    {
        IReadOnlyList<CsvValidationError> errors = Validate();
        if (errors.Count > 0)
        {
            throw new CsvValidationException("CSV document failed validation.", errors);
        }

        return this;
    }

    /// <summary>
    /// Forces a streaming document to materialize into memory, enabling transformations.
    /// </summary>
    internal CsvDocument Materialize()
    {
        if (_mode == CsvLoadMode.InMemory)
        {
            return this;
        }

        _rows = AsEnumerable().Select(r => r.CloneFor(this)).ToList();
        _streamingSource = null;
        _mode = CsvLoadMode.InMemory;
        return this;
    }

    internal int GetColumnIndex(string columnName)
    {
        if (!TryGetColumnIndexInternal(columnName, out var index))
        {
            throw new CsvException($"Column '{columnName}' was not found in the header.");
        }

        return index;
    }

    internal bool TryGetColumnIndexInternal(string columnName, out int index)
    {
        index = -1;
        if (columnName is null) return false;
        if (_header.Count > ScannedColumnCount)
        {
            if (!(_columnIndexes ??= CreateColumnIndexes()).TryGetValue(columnName, out int found)) return false;
            index = found;
            return true;
        }

        for (int i = 0; i < _header.Count; i++)
        {
            if (!string.Equals(_header[i], columnName, StringComparison.OrdinalIgnoreCase)) continue;
            index = i;
            return true;
        }

        return false;
    }

    /// <summary>Maps each name to its first column.</summary>
    private Dictionary<string, int> CreateColumnIndexes()
    {
        var indexes = new Dictionary<string, int>(_header.Count, StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < _header.Count; i++)
        {
            if (_header[i] is { } name && !indexes.ContainsKey(name)) indexes.Add(name, i);
        }

        return indexes;
    }

    private void AddRowInternal(object?[] values)
    {
        _rowsAreParsedStringsOnly = false;
        var aligned = NormalizeValuesLength(values);
        _rows.Add(new CsvRow(this, aligned));
    }

    private void AddParsedRowInternal(IReadOnlyList<string> values, CsvParsingSettings options)
    {
        _rowsAreParsedStringsOnly = (_rows.Count == 0 || _rowsAreParsedStringsOnly) &&
            options.NullValue is null &&
            (options.StaticColumns is null || options.StaticColumns.Count == 0);
        _rows.Add(new CsvRow(this, BuildParsedObjectValues(values, _header.Count, options)));
    }

    private void AssignHeader(IEnumerable<string> headers)
    {
        _header.Clear();
        _columnIndexes = null;
        _header.AddRange(headers);
    }

    private void ValidateExistingRows(int expectedColumns)
    {
        if (_rows.Any(r => r.FieldCount != expectedColumns))
        {
            throw new CsvException("Existing rows do not match the new header length.");
        }
    }

    private void EnsureInMemory()
    {
        if (_mode == CsvLoadMode.Stream)
        {
            throw new InvalidOperationException("Operation requires materialized rows. Call Materialize() first.");
        }
    }


    private static object?[] AppendValue(IReadOnlyList<object?> source, object? value)
    {
        var result = new object?[source.Count + 1];
        for (var i = 0; i < source.Count; i++)
        {
            result[i] = source[i];
        }

        result[result.Length - 1] = value;
        return result;
    }

    private static readonly IComparer<object?> NullAwareComparer = Comparer<object?>.Create((x, y) =>
    {
        if (ReferenceEquals(x, y))
        {
            return 0;
        }

        if (x is null)
        {
            return -1;
        }

        if (y is null)
        {
            return 1;
        }

        if (x is IComparable comparable)
        {
            return comparable.CompareTo(y);
        }

        var xs = x.ToString() ?? string.Empty;
        var ys = y.ToString() ?? string.Empty;
        return string.CompareOrdinal(xs, ys);
    });
}
