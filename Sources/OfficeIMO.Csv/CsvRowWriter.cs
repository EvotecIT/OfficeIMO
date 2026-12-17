using System.Globalization;
using System.Diagnostics.CodeAnalysis;
using System.Data;
using System.Text;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Csv;

/// <summary>
/// Streams typed, projected, or data-reader rows to CSV without materializing a <see cref="CsvDocument"/>.
/// </summary>
public sealed partial class CsvRowWriter : IDisposable
{
    /// <summary>
    /// Creates a row writer for a file, applying the encoding, compression, append, and no-clobber settings.
    /// </summary>
    /// <remarks>
    /// Rows are written to a temporary file beside the destination, which replaces the destination when the writer is
    /// disposed. A failed write, such as one past <see cref="OfficeOutputOptions.MaxOutputBytes"/>, leaves an existing file
    /// untouched. Appending writes to the destination directly.
    /// </remarks>
    /// <param name="path">Destination CSV path.</param>
    /// <param name="options">Optional CSV serialization settings.</param>
    /// <param name="append">Whether rows should be appended to an existing uncompressed file.</param>
    /// <param name="bufferSize">File and text-writer buffer size.</param>
    /// <returns>A writer that owns the destination file and releases it when disposed.</returns>
    public static CsvRowWriter CreateFile(
        string path,
        CsvSaveOptions? options = null,
        bool append = false,
        int bufferSize = 256 * 1024)
    {
        options = CsvSaveOptions.Snapshot(options ?? CsvProfiles.CreateDefaultSaveOptions(path));
        return new CsvRowWriter(CsvFile.CreateTextWriter(path, options, append, bufferSize), options);
    }

    /// <summary>Resolves explicit or file-extension-inferred compression for a destination path.</summary>
    /// <param name="compressionType">Requested compression type.</param>
    /// <param name="path">Destination path used when <paramref name="compressionType"/> is <see cref="CsvCompressionType.Auto"/>.</param>
    /// <returns>The effective compression type.</returns>
    public static CsvCompressionType ResolveCompression(CsvCompressionType compressionType, string path) =>
        CsvFile.ResolveCompression(compressionType, path);

    private readonly TextWriter _writer;
    private readonly CsvSaveOptions _options;
    private readonly HashSet<string>? _quoteFields;
    private readonly char _delimiter;
    private readonly string _delimiterText;
    private readonly bool _useTextDelimiter;
    private readonly bool _useDefaultWritePath;
    private readonly bool _useFormattedDefaultWritePath;
    private readonly bool _useAlwaysQuotedWritePath;
    private readonly bool _useFormattedValueOptions;
    private readonly bool _batchFormattedTextDataReader;
    private readonly bool _leaveOpen;
    private readonly StringBuilder? _stringWriterBuffer;
    private StringBuilder? _rowBuffer;
    // Created on first use: UTF-8 and character row staging never need it.
    private StringBuilder RowBuffer => _rowBuffer ??= new StringBuilder(1024);
    private const int WideTextRowThreshold = 20;
    private const int TextDelimiterDataReaderFlushThreshold = 8 * 1024;
    private IReadOnlyList<string>? _columns;
    private Func<object, object?[], bool>? _propertyProjector;
    private Func<object, string?[], CultureInfo, bool>? _propertyTextProjector;
    private object?[]? _propertyValues;
    private string?[]? _propertyTextValues;
    private bool _disposed;
#if NET8_0_OR_GREATER
    private char[]? _textRowCharacters;
#endif

    /// <summary>
    /// Initializes a streaming row writer.
    /// </summary>
    /// <param name="writer">Destination text writer.</param>
    /// <param name="options">Optional CSV save options.</param>
    /// <param name="leaveOpen">Whether to leave the destination writer open when this writer is disposed.</param>
    public CsvRowWriter(TextWriter writer, CsvSaveOptions? options = null, bool leaveOpen = false)
    {
        ArgumentNullException.ThrowIfNull(writer);
        _options = CsvSaveOptions.Snapshot(options);
        CsvQuotingTextWriter.ValidateEncodableDialect(_options, writer.Encoding);
        // Other quote or escape characters are applied to the RFC 4180 text the row paths write.
        _writer = CsvQuotingTextWriter.Wrap(writer, _options, leaveOpen);
        writer = _writer;
        _quoteFields = CsvWriter.CreateQuoteFieldSet(_options.QuoteFields);
        _delimiter = CsvWriter.GetDelimiterChar(_options);
        _delimiterText = CsvWriter.GetDelimiterText(_options);
        _useTextDelimiter = CsvWriter.UsesTextDelimiter(_options);
        _useFormattedValueOptions = _options.NullValue is not null || _options.DateTimeFormat is not null || _options.ConvertToUtc;
        _batchFormattedTextDataReader = _useTextDelimiter && _useFormattedValueOptions;
        _useDefaultWritePath = !_useTextDelimiter
            && !_useFormattedValueOptions
            && _options.FormulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve
            && _options.ResolvedQuoteMode == CsvQuoteMode.AsNeeded
            && _quoteFields == null;
        // Date formats, UTC conversion and a null marker change only how values are formatted, so typed
        // data-reader records keep the default quoting path and format those values on the way.
        _useFormattedDefaultWritePath = !_useTextDelimiter
            && _useFormattedValueOptions
            && _options.FormulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve
            && _options.ResolvedQuoteMode == CsvQuoteMode.AsNeeded
            && _quoteFields == null;
        _useAlwaysQuotedWritePath = !_useTextDelimiter
            && !_useFormattedValueOptions
            && _options.FormulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve
            && _options.ResolvedQuoteMode == CsvQuoteMode.Always
            && _quoteFields == null;
        _leaveOpen = leaveOpen;
        _stringWriterBuffer = writer.GetType() == typeof(StringWriter)
            ? ((StringWriter)writer).GetStringBuilder()
            : null;
    }

    /// <summary>
    /// Gets whether at least one row was written.
    /// </summary>
    public bool HasRows => _columns != null;

    /// <summary>
    /// Writes one object row, inferring columns from the first row.
    /// </summary>
    /// <param name="item">Object, dictionary, or flattened row to write.</param>
    [RequiresUnreferencedCode("This compatibility method discovers properties from runtime objects. For NativeAOT, use WriteDataReader or write explicit CSV rows.")]
    public void WriteObject(object? item)
    {
        ThrowIfDisposed();
        if (item == null)
        {
            if (_columns == null)
            {
                throw new ArgumentException("Data rows cannot be null.", nameof(item));
            }

            throw new InvalidOperationException("Data rows cannot contain null entries.");
        }

#if NET8_0_OR_GREATER
        if (_bufferedPropertyProjector != null && TryWriteProjectedObject(item)) return;
#endif

        if (_columns != null &&
            _propertyTextProjector != null &&
            _propertyTextValues != null &&
            _propertyTextProjector(item, _propertyTextValues, _options.ValueCulture))
        {
            WriteTextBuffered(_propertyTextValues);
            return;
        }

        if (_columns != null &&
            _propertyProjector != null &&
            _propertyValues != null &&
            _propertyProjector(item, _propertyValues))
        {
            WriteBuffered(_propertyValues);
            return;
        }

        var itemColumns = ObjectDataHelpers.GetColumnNames(item);
        var dictionaryLike = ObjectDataHelpers.IsDictionaryLike(item);
        EnsureColumns(itemColumns, requireOrder: !dictionaryLike);
        var columns = _columns!;
#if NET8_0_OR_GREATER
        if (!dictionaryLike && TryCreateProjectedObjectWriter(item, columns)) return;
#endif

        if (_useDefaultWritePath &&
            !dictionaryLike &&
            ObjectDataHelpers.TryCreatePropertyTextProjector(item, columns, out var textProjector))
        {
            _propertyTextProjector = textProjector;
            _propertyTextValues = new string?[columns.Count];
            textProjector!(item, _propertyTextValues, _options.ValueCulture);
            WriteTextBuffered(_propertyTextValues);
            return;
        }

        if (!dictionaryLike &&
            ObjectDataHelpers.TryCreatePropertyProjector(item, columns, out var projector))
        {
            _propertyProjector = projector;
            _propertyValues = new object?[columns.Count];
            projector!(item, _propertyValues);
            WriteBuffered(_propertyValues);
            return;
        }

        var values = new object?[columns.Count];
        for (var i = 0; i < columns.Count; i++)
        {
            values[i] = ObjectDataHelpers.GetValue(item, columns[i]);
        }

        WriteBuffered(values);
    }

    /// <summary>
    /// Writes one already-projected row using the provided column order.
    /// </summary>
    /// <param name="columns">Column names for the first row and validation for later rows.</param>
    /// <param name="values">Values in the same order as <paramref name="columns"/>.</param>
    public void WriteRow(IReadOnlyList<string> columns, IReadOnlyList<object?> values)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(columns);

        ArgumentNullException.ThrowIfNull(values);

        ValidateProjectedValueCount(columns, values.Count);
        EnsureColumns(columns);

        if (_useDefaultWritePath && values is object?[] arrayValues)
        {
            CsvWriter.WriteRecordBufferedDefault(_writer, RowBuffer, arrayValues, _delimiter, _options.NewLine, _options.ValueCulture);
        }
        else if (_useAlwaysQuotedWritePath && values is object?[] alwaysQuotedArrayValues)
        {
            CsvWriter.WriteRecordBufferedAlwaysQuoted(_writer, RowBuffer, alwaysQuotedArrayValues, _delimiter, _options.NewLine, _options.ValueCulture);
        }
        else
        {
            if (_useTextDelimiter)
            {
                CsvWriter.WriteRecordBuffered(_writer, RowBuffer, values, _delimiterText, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            }
            else
            {
                CsvWriter.WriteRecordBuffered(_writer, RowBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            }
        }
    }

    /// <summary>
    /// Writes one already-projected row using the provided column order.
    /// </summary>
    /// <param name="columns">Column names for the first row and validation for later rows.</param>
    /// <param name="values">Values in the same order as <paramref name="columns"/>.</param>
    public void WriteRow(IReadOnlyList<string> columns, object?[] values)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(columns);

        ArgumentNullException.ThrowIfNull(values);

        ValidateProjectedValueCount(columns, values.Length);
        EnsureColumns(columns);

        WriteBuffered(values);
    }

    /// <summary>
    /// Writes one already-formatted text row using the provided column order.
    /// </summary>
    /// <param name="columns">Column names for the first row and validation for later rows.</param>
    /// <param name="values">Text values in the same order as <paramref name="columns"/>.</param>
    /// <remarks>
    /// Use this when the caller already owns culture-aware value formatting.
    /// The method still applies CSV escaping and validates that the row width matches the header.
    /// </remarks>
    public void WriteTextRow(IReadOnlyList<string> columns, string?[] values)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(columns);

        ArgumentNullException.ThrowIfNull(values);

        ValidateProjectedValueCount(columns, values.Length);
        EnsureColumns(columns);

        WriteTextBuffered(values);
    }

    /// <summary>
    /// Writes one already-projected row using the column order that was established by a previous row.
    /// </summary>
    /// <param name="values">Values in the same order as the established CSV columns.</param>
    /// <remarks>
    /// Use this only when the caller already owns schema validation and can guarantee stable column order.
    /// The method still validates that the row width matches the established header.
    /// </remarks>
    public void WriteRow(object?[] values)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(values);

        if (_columns == null)
        {
            throw new InvalidOperationException("Columns must be established before writing rows without an explicit schema.");
        }

        if (values.Length != _columns.Count)
        {
            throw new CsvException($"Row contains {values.Length} values but header defines {_columns.Count} columns.");
        }

        WriteBuffered(values);
    }

    /// <summary>
    /// Writes one already-projected row using a caller-provided value accessor and the established column order.
    /// </summary>
    /// <typeparam name="TState">State type used by the value accessor.</typeparam>
    /// <param name="valueCount">Number of values exposed by <paramref name="valueAccessor"/>.</param>
    /// <param name="state">Caller state passed to <paramref name="valueAccessor"/> for each column index.</param>
    /// <param name="valueAccessor">Function that returns the value for a column index.</param>
    public void WriteRow<TState>(
        int valueCount,
        TState state,
        Func<TState, int, object?> valueAccessor)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(valueAccessor);

        if (_columns == null)
        {
            throw new InvalidOperationException("Columns must be established before writing rows without an explicit schema.");
        }

        if (valueCount != _columns.Count)
        {
            throw new CsvException($"Row contains {valueCount} values but header defines {_columns.Count} columns.");
        }

        WriteBuffered(valueCount, state, valueAccessor);
    }

    /// <summary>
    /// Writes one already-formatted text row using the column order that was established by a previous row.
    /// </summary>
    /// <param name="values">Text values in the same order as the established CSV columns.</param>
    /// <remarks>
    /// Use this only when the caller already owns schema validation and culture-aware value formatting.
    /// The method still applies CSV escaping and validates that the row width matches the established header.
    /// </remarks>
    public void WriteTextRow(string?[] values)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(values);

        if (_columns == null)
        {
            throw new InvalidOperationException("Columns must be established before writing rows without an explicit schema.");
        }

        if (values.Length != _columns.Count)
        {
            throw new CsvException($"Row contains {values.Length} values but header defines {_columns.Count} columns.");
        }

        if (_useDefaultWritePath)
        {
            WriteDefaultTextRecord(values);
            return;
        }

        if (_useAlwaysQuotedWritePath)
        {
            CsvWriter.WriteRecordBufferedAlwaysQuoted(_writer, RowBuffer, values, _delimiter, _options.NewLine);
            return;
        }

        if (_useTextDelimiter)
        {
            CsvWriter.WriteRecordBuffered<string?>(_writer, RowBuffer, values, _delimiterText, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            return;
        }

        CsvWriter.WriteRecordBuffered<string?>(_writer, RowBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
    }

    /// <summary>
    /// Writes one already-formatted text row using a caller-provided value accessor.
    /// </summary>
    /// <typeparam name="TState">State type used by the value accessor.</typeparam>
    /// <param name="columns">Column names for the first row and validation for later rows.</param>
    /// <param name="valueCount">Number of values exposed by <paramref name="valueAccessor"/>.</param>
    /// <param name="state">Caller state passed to <paramref name="valueAccessor"/> for each column index.</param>
    /// <param name="valueAccessor">Function that returns the already-formatted text for a column index.</param>
    public void WriteTextRow<TState>(
        IReadOnlyList<string> columns,
        int valueCount,
        TState state,
        Func<TState, int, string?> valueAccessor)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(columns);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        ValidateProjectedValueCount(columns, valueCount);
        EnsureColumns(columns);

        WriteTextBuffered(valueCount, state, valueAccessor);
    }

    /// <summary>
    /// Writes one already-formatted text row using the column order that was established by a previous row.
    /// </summary>
    /// <typeparam name="TState">State type used by the value accessor.</typeparam>
    /// <param name="valueCount">Number of values exposed by <paramref name="valueAccessor"/>.</param>
    /// <param name="state">Caller state passed to <paramref name="valueAccessor"/> for each column index.</param>
    /// <param name="valueAccessor">Function that returns the already-formatted text for a column index.</param>
    public void WriteTextRow<TState>(
        int valueCount,
        TState state,
        Func<TState, int, string?> valueAccessor)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(valueAccessor);

        if (_columns == null)
        {
            throw new InvalidOperationException("Columns must be established before writing rows without an explicit schema.");
        }

        if (valueCount != _columns.Count)
        {
            throw new CsvException($"Row contains {valueCount} values but header defines {_columns.Count} columns.");
        }

        WriteTextBuffered(valueCount, state, valueAccessor);
    }

    /// <summary>
    /// Writes one projected row using a caller-provided value accessor.
    /// </summary>
    /// <typeparam name="TState">State type used by the value accessor.</typeparam>
    /// <param name="columns">Column names for the first row and validation for later rows.</param>
    /// <param name="valueCount">Number of values exposed by <paramref name="valueAccessor"/>.</param>
    /// <param name="state">Caller state passed to <paramref name="valueAccessor"/> for each column index.</param>
    /// <param name="valueAccessor">Function that returns the value for a column index.</param>
    public void WriteRow<TState>(
        IReadOnlyList<string> columns,
        int valueCount,
        TState state,
        Func<TState, int, object?> valueAccessor)
    {
        ThrowIfDisposed();
        ArgumentNullException.ThrowIfNull(columns);

        ArgumentNullException.ThrowIfNull(valueAccessor);

        ValidateProjectedValueCount(columns, valueCount);
        EnsureColumns(columns);

        WriteBuffered(valueCount, state, valueAccessor);
    }

    /// <inheritdoc />
    public void Dispose()
    {
        if (_disposed)
        {
            return;
        }

        _disposed = true;
        if (_writer is CsvQuotingTextWriter)
        {
            // The quoting writer completes its last field and honours leaveOpen itself.
            _writer.Dispose();
        }
        else if (_leaveOpen)
        {
            _writer.Flush();
        }
        else
        {
            _writer.Dispose();
        }
    }

    private void ThrowIfDisposed()
    {
        if (_disposed)
        {
            throw new ObjectDisposedException(nameof(CsvRowWriter));
        }
    }

    private void EnsureColumns(IReadOnlyList<string> columns, bool requireOrder = true)
    {
        if (_columns != null)
        {
            // Rows written against the established schema pass it back; there is nothing to compare.
            if (!ReferenceEquals(columns, _columns)) ValidateColumns(columns, requireOrder);
            return;
        }

        if (columns.Count == 0)
        {
            throw new InvalidOperationException("Unable to infer column names. Use objects with properties or dictionaries.");
        }

        _columns = columns.ToArray();
        if (_options.IncludeHeaderRow)
        {
            WriteHeader();
        }
    }

    private void ValidateProjectedValueCount(IReadOnlyList<string> columns, int valueCount)
    {
        var expectedCount = _columns?.Count ?? columns.Count;
        if (valueCount != expectedCount)
        {
            throw new CsvException($"Row contains {valueCount} values but header defines {expectedCount} columns.");
        }
    }

    private static bool TryGetReaderValues(IDataRecord reader, object[] values)
    {
        try
        {
            if (reader.GetValues(values) != values.Length)
            {
                return false;
            }
        }
        catch (NotSupportedException)
        {
            return false;
        }
        catch (NotImplementedException)
        {
            return false;
        }

        return true;
    }

    private void ValidateColumns(IReadOnlyList<string> columns, bool requireOrder)
    {
        if (columns.Count != _columns!.Count)
        {
            throw new CsvException($"Row defines {columns.Count} columns but header defines {_columns.Count} columns.");
        }

        if (!requireOrder)
        {
            ValidateColumnSet(columns);
            return;
        }

        for (var i = 0; i < columns.Count; i++)
        {
            if (!string.Equals(columns[i], _columns[i], StringComparison.Ordinal))
            {
                throw new CsvException($"Row column '{columns[i]}' at index {i} does not match header column '{_columns[i]}'.");
            }
        }
    }

    private void ValidateColumnSet(IReadOnlyList<string> columns)
    {
        var expected = new HashSet<string>(_columns!, StringComparer.Ordinal);
        for (var i = 0; i < columns.Count; i++)
        {
            if (!expected.Remove(columns[i]))
            {
                throw new CsvException($"Row column '{columns[i]}' does not match the header columns.");
            }
        }
    }

    private void WriteHeader()
    {
        if (_useDefaultWritePath)
        {
            CsvWriter.WriteRecord(_writer, _columns!, _delimiter, _options.NewLine, CultureInfo.InvariantCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns);
            return;
        }

        if (_useAlwaysQuotedWritePath)
        {
            CsvWriter.WriteRecordBufferedAlwaysQuoted(_writer, RowBuffer, _columns!, _delimiter, _options.NewLine, CultureInfo.InvariantCulture);
            return;
        }

        if (_useTextDelimiter)
        {
            CsvWriter.WriteRecord(_writer, _columns!, _delimiterText, _options.NewLine, CultureInfo.InvariantCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns);
            return;
        }

        CsvWriter.WriteRecord(_writer, _columns!, _delimiter, _options.NewLine, CultureInfo.InvariantCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns);
    }

    private void WriteBuffered(object?[] values)
    {
        if (_useDefaultWritePath)
        {
            if (_stringWriterBuffer != null)
            {
                CsvWriter.AppendRecordDefault(_stringWriterBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture);
                return;
            }

            CsvWriter.WriteRecordBufferedDefault(_writer, RowBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture);
            return;
        }

        if (_useAlwaysQuotedWritePath)
        {
            CsvWriter.WriteRecordBufferedAlwaysQuoted(_writer, RowBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture);
            return;
        }

        if (_useTextDelimiter)
        {
            CsvWriter.WriteRecordBuffered(_writer, RowBuffer, values, _delimiterText, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            return;
        }

        CsvWriter.WriteRecordBuffered(_writer, RowBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
    }

    private void WriteBuffered<TState>(int valueCount, TState state, Func<TState, int, object?> valueAccessor)
    {
        if (_useDefaultWritePath)
        {
            CsvWriter.WriteRecordBufferedDefault(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiter, _options.NewLine, _options.ValueCulture);
            return;
        }

        if (_useAlwaysQuotedWritePath)
        {
            CsvWriter.WriteRecordBuffered(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            return;
        }

        if (_useTextDelimiter)
        {
            CsvWriter.WriteRecordBuffered(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiterText, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            return;
        }

        CsvWriter.WriteRecordBuffered(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
    }

    private void WriteTextBuffered(string?[] values)
    {
        if (_useDefaultWritePath)
        {
            if (_stringWriterBuffer != null)
            {
                AppendStringWriterTextRecord(values);
                return;
            }

            WriteDefaultTextRecord(values);
            return;
        }

        if (_useAlwaysQuotedWritePath)
        {
            CsvWriter.WriteRecordBufferedAlwaysQuoted(_writer, RowBuffer, values, _delimiter, _options.NewLine);
            return;
        }

        if (_useTextDelimiter)
        {
            CsvWriter.WriteRecordBuffered<string?>(_writer, RowBuffer, values, _delimiterText, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            return;
        }

        CsvWriter.WriteRecordBuffered<string?>(_writer, RowBuffer, values, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
    }

    private void WriteTextBuffered<TState>(int valueCount, TState state, Func<TState, int, string?> valueAccessor)
    {
        if (_useDefaultWritePath)
        {
            CsvWriter.WriteRecordBufferedDefault(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiter, _options.NewLine);
            return;
        }

        if (_useAlwaysQuotedWritePath)
        {
            CsvWriter.WriteRecordBufferedAlwaysQuoted(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiter, _options.NewLine);
            return;
        }

        if (_useTextDelimiter)
        {
            CsvWriter.WriteTextRecordBuffered(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiterText, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
            return;
        }

        CsvWriter.WriteTextRecordBuffered(_writer, RowBuffer, valueCount, state, valueAccessor, _delimiter, _options.NewLine, _options.ValueCulture, _options.FormulaInjectionPolicy, _options.ResolvedQuoteMode, _quoteFields, _columns, _options.DateTimeFormat, _options.ConvertToUtc, _options.NullValue);
    }

    /// <summary>Appends a default-rule text row to the destination string writer's builder.</summary>
    private void AppendStringWriterTextRecord(string?[] values)
    {
#if NET8_0_OR_GREATER
        CsvWriter.AppendRecordDefault(_stringWriterBuffer!, values, _delimiter, _options.NewLine, ref _textRowCharacters);
#else
        CsvWriter.AppendRecordDefault(_stringWriterBuffer!, values, _delimiter, _options.NewLine);
#endif
    }

    private void WriteDefaultTextRecord(string?[] values)
    {
        if (_stringWriterBuffer != null)
        {
            AppendStringWriterTextRecord(values);
            return;
        }

        if (CsvWriter.TextRowNeedsEscaping(values, _delimiter))
        {
            CsvWriter.WriteRecordDefault(_writer, values, _delimiter, _options.NewLine);
            return;
        }

        if (values.Length >= WideTextRowThreshold)
        {
            CsvWriter.WriteRecordDefault(_writer, values, _delimiter, _options.NewLine);
            return;
        }

        CsvWriter.WritePlainTextRecordBuffered(_writer, RowBuffer, values, _delimiter, _options.NewLine);
    }
}
