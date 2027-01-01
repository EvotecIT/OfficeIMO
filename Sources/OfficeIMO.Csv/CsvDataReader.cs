using System.Collections;
using System.Buffers;
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;
using CsvDataReaderTextRowSource = OfficeIMO.Csv.ICsvDataReaderTextRowSource;

namespace OfficeIMO.Csv;

/// <summary>
/// Forward-only reader for CSV rows projected through an optional schema.
/// </summary>
// Not sealed: the internal parallel reader derives from it. Every constructor is internal, so no other assembly can
// subclass it, and a sealed type wrapped by the parallel reader would add a call on each row.
public partial class CsvDataReader : DbDataReader, IDataReaderMappingMetadata, IDataReaderMappingErrorMetadata, IDataReaderMappingErrorSource, IDataReaderFastMappingValues, IDataReaderParallelBatchSource, IDataReaderParallelBatchInfo
{
    private const string IsReadOnlyColumn = "IsReadOnly";
    private const string IsRowVersionColumn = "IsRowVersion";
    private const string IsAutoIncrementColumn = "IsAutoIncrement";
    private const string BaseCatalogNameColumn = "BaseCatalogName";
    private readonly CsvDataColumnProjection[] _columns;
    private readonly IEnumerator<object?[]>? _rows;
    private readonly IEnumerator<IReadOnlyList<string>>? _stringRows;
    private readonly CsvDataReaderTextRowSource? _textRowSource;
#if NET8_0_OR_GREATER
    private readonly CsvParser.CsvStreamDataReaderRowSource? _streamTextRowSource;
    private readonly CsvParser.CsvUtf8StreamDataReaderRowSource? _utf8StreamTextRowSource;
    private readonly ICsvAsyncDataReaderRowSource? _asyncTextRowSource;
#endif
    private readonly CultureInfo _culture;
    private readonly IReadOnlyList<string>? _dateTimeFormats;

    CultureInfo IDataReaderMappingMetadata.MappingCulture => _culture;

    IReadOnlyList<string>? IDataReaderMappingMetadata.MappingDateTimeFormats => _dateTimeFormats;

    Func<object, Type, CultureInfo, (bool ok, object? value)>? IDataReaderMappingMetadata.MappingTypeConverter => null;

    bool IDataReaderMappingMetadata.RequireAllColumnsMapped => false;
    DataMappingErrorValuePolicy IDataReaderMappingErrorMetadata.MappingErrorValuePolicy => _mappingErrorValuePolicy;

    /// <summary>The caller's collection for cells that cannot be converted while rows are mapped.</summary>
    internal DataMappingErrorCollection? MappingErrors { get; set; }

    DataMappingErrorCollection? IDataReaderMappingErrorSource.MappingErrors => MappingErrors;

    object? IDataReaderMappingErrorSource.GetStoredValue(int ordinal) => GetRawValue(ordinal);

    private readonly IDisposable? _rowOwner;
    private readonly CsvParsingSettings? _stringRowOptions;
    private readonly CancellationToken _processingCancellationToken;
    private readonly object?[]? _staticColumnValues;
    private readonly int _sourceColumnCount;
    private readonly bool _useRawStringValues;
    private readonly bool _useDirectTextSourceStrings;
    private readonly bool _useDirectValueConversion;
    private readonly bool _rawRowsAreParsedStringsOnly;
    private readonly DataMappingErrorValuePolicy _mappingErrorValuePolicy;
    private readonly string? _stringNullValue;
    private Dictionary<string, int>? _ordinals;
    private object?[]? _currentRawRow;
    private IReadOnlyList<string>? _currentStringRow;
    private object?[]? _currentConvertedRow;
    private object?[]? _bufferedRawRow;
    private IReadOnlyList<string>? _bufferedStringRow;
    private bool _hasBufferedRow;
    private bool _checkedForRows;
    private bool _hasCurrentTextRow;
#if NET8_0_OR_GREATER
    /// <summary>
    /// The UTF-8 row source while it holds the current row, reads it from bytes rather than through
    /// its decoded-text fallback, and strings are read from it directly.
    /// </summary>
    private CsvParser.CsvUtf8StreamDataReaderRowSource? _currentUtf8TextRows;
    private readonly CsvParser.CsvUtf8StreamDataReaderRowSource? _directUtf8TextRows;
#endif
    private bool _readFailed;
    private bool? _hasRows;
    private bool _closed;
    private int _rowIndex = -1;

    // Only internal implementations can derive from this reader.
    internal CsvDataReader(CsvDataReader source)
    {
        _columns = source._columns;
        _processingCancellationToken = source._processingCancellationToken;
        _culture = source._culture;
        _dateTimeFormats = source._dateTimeFormats;
        _mappingErrorValuePolicy = source._mappingErrorValuePolicy;
        Delimiter = source.Delimiter;
        DelimiterText = source.DelimiterText;
    }

    internal CsvDataReader(
        CsvDataColumnProjection[] columns,
        IEnumerable<object?[]> rows,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        char delimiter,
        DataMappingErrorValuePolicy mappingErrorValuePolicy = DataMappingErrorValuePolicy.Include,
        bool rawRowsAreParsedStringsOnly = false,
        IDisposable? rowOwner = null,
        CancellationToken processingCancellationToken = default,
        CsvParsingSettings? operationCancellationOptions = null,
        string? delimiterText = null)
    {
        _columns = columns;
        _rows = rows.GetEnumerator();
        _culture = culture;
        _dateTimeFormats = dateTimeFormats;
        Delimiter = delimiter;
        DelimiterText = delimiterText ?? (operationCancellationOptions is null
            ? delimiter.ToString() : CsvParser.GetDelimiterText(operationCancellationOptions));
        _mappingErrorValuePolicy = mappingErrorValuePolicy;
        _rowOwner = rowOwner;
        _stringRowOptions = operationCancellationOptions;
        _processingCancellationToken = operationCancellationOptions?.CancellationToken ?? processingCancellationToken;
        _useRawStringValues = CanUseRawStringValues(columns);
        _useDirectValueConversion = CanUseDirectValueConversion(columns);
        _rawRowsAreParsedStringsOnly = rawRowsAreParsedStringsOnly;
    }

    internal CsvDataReader(
        CsvDataColumnProjection[] columns,
        IEnumerable<IReadOnlyList<string>> rows,
        int sourceColumnCount,
        CsvParsingSettings options,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        IDisposable? rowOwner = null)
    {
        _columns = columns;
        _stringRows = rows.GetEnumerator();
        _sourceColumnCount = sourceColumnCount;
        _stringRowOptions = options;
        _processingCancellationToken = options.CancellationToken;
        _stringNullValue = options.NullValue;
        _staticColumnValues = CaptureStaticColumnValues(_stringRowOptions.StaticColumns);
        _culture = culture;
        _dateTimeFormats = dateTimeFormats;
        _mappingErrorValuePolicy = options.MappingErrorValuePolicy;
        MappingErrors = options.MappingErrors;
        Delimiter = CsvParser.GetDelimiterChar(options);
        DelimiterText = CsvParser.GetDelimiterText(options);
        _rowOwner = rowOwner;
        _useRawStringValues = CanUseRawStringValues(columns);
        _useDirectValueConversion = CanUseDirectValueConversion(columns);
    }

    internal CsvDataReader(
        CsvDataColumnProjection[] columns,
        CsvDataReaderTextRowSource rows,
        int sourceColumnCount,
        CsvParsingSettings options,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        int initialRowIndex = -1,
        bool hasBufferedTextRow = false)
    {
        _columns = columns;
        _textRowSource = rows;
#if NET8_0_OR_GREATER
        _streamTextRowSource = rows as CsvParser.CsvStreamDataReaderRowSource;
        _utf8StreamTextRowSource = rows as CsvParser.CsvUtf8StreamDataReaderRowSource;
        _asyncTextRowSource = rows as ICsvAsyncDataReaderRowSource;
#endif
        _sourceColumnCount = sourceColumnCount;
        _stringRowOptions = options;
        _processingCancellationToken = options.CancellationToken;
        _stringNullValue = options.NullValue;
        _culture = culture;
        _dateTimeFormats = dateTimeFormats;
        _mappingErrorValuePolicy = options.MappingErrorValuePolicy;
        MappingErrors = options.MappingErrors;
        _rowIndex = initialRowIndex;
        _hasBufferedRow = hasBufferedTextRow;
        Delimiter = CsvParser.GetDelimiterChar(options);
        DelimiterText = CsvParser.GetDelimiterText(options);
        _useRawStringValues = CanUseRawStringValues(columns);
#if NET8_0_OR_GREATER
        if (_asyncTextRowSource is { HasStaticValues: true })
            _useRawStringValues = false;
#endif
        _useDirectTextSourceStrings = _useRawStringValues && _stringNullValue is null;
#if NET8_0_OR_GREATER
        _directUtf8TextRows = _useDirectTextSourceStrings ? _utf8StreamTextRowSource : null;
#endif
        _useDirectValueConversion = CanUseDirectValueConversion(columns);
#if NET8_0_OR_GREATER
        if (_asyncTextRowSource is { HasStaticValues: true })
            _useDirectValueConversion = false;
#endif
    }

    /// <inheritdoc />
    public override object this[int ordinal] => GetValue(ordinal);

    /// <inheritdoc />
    public override object this[string name] => GetValue(GetOrdinal(name));

    /// <inheritdoc />
    public override int Depth => 0;

    /// <summary>
    /// Gets the malformed records skipped so far with <see cref="CsvParseErrorAction.SkipRow"/>, in input order. The list
    /// grows as the reader advances; it is empty when nothing was skipped or errors throw.
    /// </summary>
    public IReadOnlyList<CsvParseError> ParseErrors => _parseErrors;

    private IReadOnlyList<CsvParseError> _parseErrors = Array.Empty<CsvParseError>();

    /// <summary>Reports the error list of the read this reader belongs to.</summary>
    internal CsvDataReader WithParseErrors(List<CsvParseError>? errors)
    {
        if (errors is not null) _parseErrors = errors.AsReadOnly();
        return this;
    }

    /// <summary>
    /// Gets the delimiter used to parse the input, including one selected by detection: the first character of
    /// <see cref="DelimiterText"/>.
    /// </summary>
    public virtual char Delimiter { get; }

    /// <summary>Gets the complete single- or multi-character input delimiter.</summary>
    public virtual string DelimiterText { get; }

    /// <summary>
    /// Gets the one-based data-record number after header, comment, blank, and skipped-record handling.
    /// Returns zero when the reader is not positioned on a row.
    /// </summary>
    public virtual long RecordNumber => IsPositionedOnRow ? _rowIndex + 1L : 0L;

    /// <summary>
    /// Gets the one-based physical source line on which the current record starts, when retained by the reader path.
    /// Returns <see langword="null"/> when unavailable or when the reader is not positioned on a row.
    /// </summary>
    public virtual int? PhysicalLineNumber => IsPositionedOnRow
        ? (_textRowSource as ICsvDataReaderPositionSource)?.CurrentPhysicalLineNumber
        : null;

    /// <summary>
    /// Gets the one-based physical source line on which the current record ends, when retained by the reader path.
    /// This differs from <see cref="PhysicalLineNumber"/> for multiline quoted records.
    /// </summary>
    public virtual int? PhysicalEndLineNumber => IsPositionedOnRow
        ? (_textRowSource as ICsvDataReaderPositionSource)?.CurrentPhysicalEndLineNumber
        : null;

    /// <inheritdoc />
    public override int FieldCount => _columns.Length;

    private bool IsPositionedOnRow => !_closed &&
        (_currentRawRow is not null || _currentStringRow is not null || _hasCurrentTextRow);

    /// <inheritdoc />
    public override bool HasRows
    {
        get
        {
            if (_closed)
            {
                return false;
            }

            if (_readFailed)
            {
                throw new InvalidOperationException("The CSV reader cannot continue after a failed advance.");
            }

            try
            {
                _hasRows ??= EnsureBufferedRow();
                return _hasRows.Value;
            }
            catch
            {
                MarkReadFailed();
                throw;
            }
        }
    }

    /// <inheritdoc />
    public override bool IsClosed => _closed;

    /// <inheritdoc />
    public override int RecordsAffected => -1;

    /// <inheritdoc />
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public override bool GetBoolean(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Boolean(ordinal, out var utf8Boolean))
        {
            return utf8Boolean;
        }

        if (TryGetDirectTextSpan(ordinal, out var directText))
        {
            if (bool.TryParse(directText, out var directBoolean))
            {
                return directBoolean;
            }

            if (directText.Length == 1 && (directText[0] == '0' || directText[0] == '1'))
            {
                return directText[0] == '1';
            }
        }
#endif
        var value = GetValue(ordinal);
        if (value is bool boolean)
        {
            return boolean;
        }

        if (value is string text)
        {
            if (bool.TryParse(text, out boolean))
            {
                return boolean;
            }

            if (text == "0" || text == "1")
            {
                return text == "1";
            }
        }

        return (bool)value;
    }

    /// <inheritdoc />
    public override byte GetByte(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Number<byte>(ordinal, out var utf8Byte))
        {
            return utf8Byte;
        }
#endif
        object value = GetValue(ordinal);
        if (value is byte byteValue)
        {
            return byteValue;
        }

        if (value is string text &&
            byte.TryParse(text, NumberStyles.Any, _culture, out byteValue))
        {
            return byteValue;
        }

        return (byte)value;
    }

    /// <inheritdoc />
    public override long GetBytes(int ordinal, long dataOffset, byte[]? buffer, int bufferOffset, int length) =>
        CopyBytes(GetValue(ordinal), dataOffset, buffer, bufferOffset, length);

    /// <summary>Copies part of a binary column's value; other columns have no bytes to read.</summary>
    internal static long CopyBytes(object value, long dataOffset, byte[]? buffer, int bufferOffset, int length)
    {
        if (value is not byte[] bytes)
        {
            throw new NotSupportedException("Only CSV columns declared as byte[] hold binary values.");
        }

        if (buffer is null)
        {
            return bytes.Length;
        }

        if (dataOffset < 0)
        {
            throw new ArgumentOutOfRangeException(nameof(dataOffset));
        }

        int count = (int)Math.Min(length, Math.Max(0, bytes.Length - dataOffset));
        if (count > 0)
        {
            Array.Copy(bytes, (int)dataOffset, buffer, bufferOffset, count);
        }

        return Math.Max(0, count);
    }

    /// <inheritdoc />
    public override char GetChar(int ordinal)
    {
        object value = GetValue(ordinal);
        if (value is char character)
        {
            return character;
        }

        if (value is string text && text.Length == 1)
        {
            return text[0];
        }

        throw new InvalidCastException("The CSV field does not contain one character.");
    }

    /// <inheritdoc />
    public override long GetChars(int ordinal, long dataOffset, char[]? buffer, int bufferOffset, int length)
    {
        var value = OfficeIMO.OfficeRoundTripNumberText.FormatObject(GetValue(ordinal), _culture) ?? string.Empty;
        if (buffer is null)
        {
            return value.Length;
        }

        if (dataOffset >= value.Length || length == 0)
        {
            return 0;
        }

        var offset = (int)dataOffset;
        var available = value.Length - offset;
        var count = Math.Min(length, available);
        if (count <= 0)
        {
            return 0;
        }

        value.CopyTo(offset, buffer, bufferOffset, count);
        return count;
    }

    /// <inheritdoc />
    public override string GetDataTypeName(int ordinal) => GetFieldType(ordinal).Name;

    /// <inheritdoc />
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public override DateTime GetDateTime(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8DateTime(ordinal, out var utf8DateTime))
        {
            return utf8DateTime;
        }

        if (TryGetDirectTextSpan(ordinal, out var directText) &&
            CsvDataProjectionConverter.TryParseDateTime(
                directText,
                _culture,
                _dateTimeFormats,
                out var directDateTime))
        {
            return directDateTime;
        }
#endif
        var value = GetValue(ordinal);
        if (value is DateTime dateTime)
        {
            return dateTime;
        }

        if (value is string text && TryParseDateTime(text, out dateTime))
        {
            return dateTime;
        }

        return (DateTime)value;
    }

    /// <inheritdoc />
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public override decimal GetDecimal(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Decimal(ordinal, out var utf8Decimal))
        {
            return utf8Decimal;
        }

        if (TryGetDirectTextSpan(ordinal, out var directText) &&
            CsvDataProjectionConverter.TryParseDecimal(directText, _culture, out var directDecimal))
        {
            return directDecimal;
        }
#endif
        var value = GetValue(ordinal);
        if (value is decimal decimalValue)
        {
            return decimalValue;
        }

        if (value is string text)
        {
            if (ReferenceEquals(_culture, CultureInfo.InvariantCulture) &&
                CsvDataProjectionConverter.TryParseInvariantDecimal(text, out decimalValue))
            {
                return decimalValue;
            }

            if (decimal.TryParse(text, NumberStyles.Any, _culture, out decimalValue))
            {
                return decimalValue;
            }
        }

        return (decimal)value;
    }

    /// <inheritdoc />
    public override double GetDouble(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Number<double>(ordinal, out var utf8Double))
        {
            return utf8Double;
        }

        if (TryGetDirectTextSpan(ordinal, out var directText) &&
            CsvDataProjectionConverter.TryParseDouble(directText, _culture, out double directDouble))
        {
            return directDouble;
        }
#endif
        var value = GetValue(ordinal);
        if (value is double doubleValue)
        {
            return doubleValue;
        }

        if (value is string text && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Any, _culture, out doubleValue))
        {
            return doubleValue;
        }

        return (double)value;
    }

    /// <inheritdoc />
    public override IEnumerator GetEnumerator()
    {
        while (Read())
        {
            yield return this;
        }
    }

    /// <inheritdoc />
    [UnconditionalSuppressMessage("Trimming", "IL2073", Justification = "CSV column types are scalar conversion tokens returned through DbDataReader; OfficeIMO never activates or reflects over their public members.")]
    [return: DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicFields)]
    public override Type GetFieldType(int ordinal) => _columns[ordinal].DataType;

#if NET6_0_OR_GREATER
    /// <inheritdoc />
    public override T GetFieldValue<T>(int ordinal)
    {
        Type destinationType = Nullable.GetUnderlyingType(typeof(T)) ?? typeof(T);
        if (destinationType == typeof(DateOnly) || destinationType == typeof(TimeOnly))
        {
            object? sourceValue = IsDBNull(ordinal) ? null : GetValue(ordinal);
            return DataValueConverter.ConvertTo<T>(
                sourceValue,
                _culture,
                _dateTimeFormats,
                errorValuePolicy: _mappingErrorValuePolicy)!;
        }

        return base.GetFieldValue<T>(ordinal);
    }
#endif

    /// <inheritdoc />
    public override float GetFloat(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Number<float>(ordinal, out var utf8Float))
        {
            return utf8Float;
        }
#endif
        object value = GetValue(ordinal);
        if (value is float floatValue)
        {
            return floatValue;
        }

        if (value is string text &&
            OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Any, _culture, out floatValue))
        {
            return floatValue;
        }

        return (float)value;
    }

    /// <inheritdoc />
    public override Guid GetGuid(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Guid(ordinal, out var utf8Guid))
        {
            return utf8Guid;
        }
#endif
        object value = GetValue(ordinal);
        if (value is Guid guidValue)
        {
            return guidValue;
        }

        if (value is string text && Guid.TryParse(text, out guidValue))
        {
            return guidValue;
        }

        return (Guid)value;
    }

    /// <inheritdoc />
    public override short GetInt16(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Number<short>(ordinal, out var utf8Int16))
        {
            return utf8Int16;
        }
#endif
        var value = GetValue(ordinal);
        if (value is short int16)
        {
            return int16;
        }

        if (value is string text && short.TryParse(text, NumberStyles.Any, _culture, out int16))
        {
            return int16;
        }

        return (short)value;
    }

    /// <inheritdoc />
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public override int GetInt32(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Number<int>(ordinal, out var utf8Int32))
        {
            return utf8Int32;
        }

        if (TryGetDirectTextSpan(ordinal, out var directText) &&
            CsvDataProjectionConverter.TryParseInt32(directText, _culture, out var directInt32))
        {
            return directInt32;
        }
#endif
        var value = GetValue(ordinal);
        if (value is int int32)
        {
            return int32;
        }

        if (value is string text)
        {
            if (ReferenceEquals(_culture, CultureInfo.InvariantCulture) &&
                CsvDataProjectionConverter.TryParseInvariantInt32(text, out int32))
            {
                return int32;
            }

            if (int.TryParse(text, NumberStyles.Any, _culture, out int32))
            {
                return int32;
            }
        }

        return (int)value;
    }

    /// <inheritdoc />
    public override long GetInt64(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (TryGetDirectUtf8Number<long>(ordinal, out var utf8Int64))
        {
            return utf8Int64;
        }

        if (TryGetDirectTextSpan(ordinal, out var directText) &&
            CsvDataProjectionConverter.TryParseInt64(directText, _culture, out var directInt64))
        {
            return directInt64;
        }
#endif
        var value = GetValue(ordinal);
        if (value is long int64)
        {
            return int64;
        }

        if (value is string text && long.TryParse(text, NumberStyles.Any, _culture, out int64))
        {
            return int64;
        }

        return (long)value;
    }

    /// <inheritdoc />
    public override string GetName(int ordinal) => _columns[ordinal].Name;

    /// <inheritdoc />
    public override int GetOrdinal(string name)
    {
        _ordinals ??= CreateOrdinalMap(_columns);
        if (_ordinals.TryGetValue(name, out var ordinal))
        {
            return ordinal;
        }

        throw new IndexOutOfRangeException(name);
    }

    /// <inheritdoc />
    public override int GetValues(object[] values)
    {
        EnsureOpenRow();
        var count = Math.Min(values.Length, _columns.Length);
        if (_useRawStringValues)
        {
            if (_textRowSource is not null)
            {
                return _textRowSource.CopyStringValues(values, count, _stringNullValue);
            }

            if (_currentStringRow is not null)
            {
                return GetStringRowValues(values, count);
            }

            var row = _currentRawRow!;
            if (_rawRowsAreParsedStringsOnly)
            {
                return GetParsedStringRawRowValues(row, values, count);
            }

            var rowValueCount = Math.Min(count, row.Length);
            for (var i = 0; i < rowValueCount; i++)
            {
                var rawValue = row[i];
                values[i] = rawValue switch
                {
                    null => DBNull.Value,
                    DBNull => DBNull.Value,
                    string text => text,
                    _ => CsvDataProjectionConverter.ConvertValue(rawValue, _columns[i], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy)
                };
            }

            for (var i = rowValueCount; i < count; i++)
            {
                values[i] = DBNull.Value;
            }

            return count;
        }

        if (_useDirectValueConversion)
        {
            if (_textRowSource is not null)
            {
                return GetDirectTextSourceValues(values, count);
            }

            if (_currentStringRow is not null)
            {
                return GetDirectStringRowValues(values, count);
            }

            var row = _currentRawRow!;
            var rowValueCount = Math.Min(count, row.Length);
            for (var i = 0; i < rowValueCount; i++)
            {
                values[i] = CsvDataProjectionConverter.ConvertValue(row[i], _columns[i], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy);
            }

            for (var i = rowValueCount; i < count; i++)
            {
                values[i] = CsvDataProjectionConverter.ConvertValue(null, _columns[i], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy);
            }

            return count;
        }

        _currentConvertedRow ??= new object?[_columns.Length];
        for (var i = 0; i < count; i++)
        {
            var value = _currentConvertedRow[i];
            if (value is null)
            {
                var rawValue = GetRawValue(i);
                value = CsvDataProjectionConverter.ConvertValue(rawValue, _columns[i], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy);
                _currentConvertedRow[i] = value;
            }

            values[i] = value;
        }

        return count;
    }

    /// <inheritdoc />
    public override bool IsDBNull(int ordinal)
    {
        EnsureOpenRow();
        if (_useDirectTextSourceStrings)
        {
            if ((uint)ordinal >= (uint)_columns.Length)
            {
                throw new IndexOutOfRangeException();
            }

            return false;
        }

        var column = _columns[ordinal];
        if (column.ConversionKind != CsvDataConversionKind.General)
        {
            var rawValue = GetRawValue(ordinal);
            var isMissing = rawValue is null ||
                rawValue == DBNull.Value ||
                (rawValue is string { Length: 0 } &&
                    (column.ConversionKind != CsvDataConversionKind.String ||
                     column.SchemaColumn?.IsRequired == true ||
                     column.SchemaColumn?.DefaultValue is not null));
            if (!isMissing)
            {
                return false;
            }

            if (column.SchemaColumn?.IsRequired == true || column.SchemaColumn?.DefaultValue is not null)
            {
                return GetValue(ordinal) == DBNull.Value;
            }

            return true;
        }

        return GetValue(ordinal) == DBNull.Value;
    }

    /// <inheritdoc />
    public override bool NextResult() => false;

    /// <inheritdoc />
    public override Task<bool> NextResultAsync(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        _processingCancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult(false);
    }

    /// <inheritdoc />
    public override Task<bool> ReadAsync(CancellationToken cancellationToken)
    {
#if NET8_0_OR_GREATER
        if (_asyncTextRowSource is { } asynchronousRows)
            return ReadIncrementalAsync(asynchronousRows, asynchronous: true, cancellationToken).AsTask();
#endif
        try
        {
            return Task.FromResult(ReadCore(cancellationToken));
        }
        catch (OperationCanceledException exception) when (exception.CancellationToken.IsCancellationRequested)
        {
            return Task.FromCanceled<bool>(exception.CancellationToken);
        }
        catch (Exception exception)
        {
            return Task.FromException<bool>(exception);
        }
    }

#if NET8_0_OR_GREATER
    private ValueTask<bool> ReadIncrementalAsync(ICsvAsyncDataReaderRowSource rows, bool asynchronous, CancellationToken cancellationToken)
    {
        if (_closed) return new ValueTask<bool>(false);
        if (_readFailed) return ValueTask.FromException<bool>(
            new InvalidOperationException("The CSV reader cannot continue after a failed advance."));
        try
        {
            cancellationToken.ThrowIfCancellationRequested();
            _processingCancellationToken.ThrowIfCancellationRequested();
            if (_hasBufferedRow) return new ValueTask<bool>(ReadSlow(cancellationToken));
            // Both synchronous and asynchronous failed advances hide the previous row.
            ClearCurrentRow();
            ValueTask<bool> read = asynchronous
                ? rows.ReadAsync(cancellationToken)
                : new ValueTask<bool>(rows.Read(cancellationToken));
            return read.IsCompletedSuccessfully
                ? new ValueTask<bool>(CompleteIncrementalRead(read.Result, cancellationToken))
                : AwaitIncrementalReadAsync(read, cancellationToken);
        }
        catch (Exception exception)
        {
            MarkReadFailed();
            return CsvParser.PropagateReadFailureAsync(exception);
        }
    }

    private async ValueTask<bool> AwaitIncrementalReadAsync(ValueTask<bool> read, CancellationToken cancellationToken)
    {
        try { return CompleteIncrementalRead(await read.ConfigureAwait(false), cancellationToken); }
        catch { MarkReadFailed(); throw; }
    }

    private bool CompleteIncrementalRead(bool available, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        _processingCancellationToken.ThrowIfCancellationRequested();
        SetHasCurrentTextRow(available);
        _hasRows ??= available;
        if (available) _rowIndex++;
        return available;
    }
#endif

    /// <inheritdoc />
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public override bool Read() => ReadCore(_processingCancellationToken);

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private bool ReadCore(CancellationToken cancellationToken)
    {
#if NET8_0_OR_GREATER
        if (_asyncTextRowSource is { } asynchronousRows)
            return ReadIncrementalAsync(asynchronousRows, asynchronous: false, cancellationToken).GetAwaiter().GetResult();
#endif
        if (_readFailed && !_closed)
        {
            throw new InvalidOperationException("The CSV reader cannot continue after a failed advance.");
        }

        try
        {
            return ReadSynchronousCore(cancellationToken);
        }
        catch
        {
            MarkReadFailed();
            throw;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private bool ReadSynchronousCore(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        _processingCancellationToken.ThrowIfCancellationRequested();
        if (_closed)
        {
            return false;
        }

        if (_useDirectTextSourceStrings && !_hasBufferedRow)
        {
#if NET8_0_OR_GREATER
            SetHasCurrentTextRow(_utf8StreamTextRowSource is not null
                ? _utf8StreamTextRowSource.Read(cancellationToken)
                : _streamTextRowSource is not null
                    ? _streamTextRowSource.Read(cancellationToken)
                    : _textRowSource!.Read(cancellationToken));
#else
            SetHasCurrentTextRow(_textRowSource!.Read(cancellationToken));
#endif
            cancellationToken.ThrowIfCancellationRequested();
            _processingCancellationToken.ThrowIfCancellationRequested();
            if (!_hasCurrentTextRow)
            {
                _hasRows ??= false;
                _rowIndex = -1;
                return false;
            }

            _hasRows ??= true;
            _rowIndex++;
            return true;
        }

        if (_textRowSource is null && _stringRowOptions is not null)
        {
            _stringRowOptions.OperationCancellationToken = cancellationToken;
            try
            {
                return ReadSlow(cancellationToken);
            }
            finally
            {
                _stringRowOptions.OperationCancellationToken = default;
            }
        }

        return ReadSlow(cancellationToken);
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private bool ReadSlow(CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        _processingCancellationToken.ThrowIfCancellationRequested();
        if (_textRowSource is not null && !_hasBufferedRow)
        {
#if NET8_0_OR_GREATER
            SetHasCurrentTextRow(_utf8StreamTextRowSource is not null
                ? _utf8StreamTextRowSource.Read(cancellationToken)
                : _streamTextRowSource is not null
                    ? _streamTextRowSource.Read(cancellationToken)
                    : _textRowSource.Read(cancellationToken));
#else
            SetHasCurrentTextRow(_textRowSource.Read(cancellationToken));
#endif
            cancellationToken.ThrowIfCancellationRequested();
            _processingCancellationToken.ThrowIfCancellationRequested();
            if (!_hasCurrentTextRow)
            {
                _hasRows ??= false;
                ClearCurrentRow();
                return false;
            }

            _hasRows ??= true;
            ClearConvertedRow();
            _rowIndex++;
            return true;
        }

        if (_hasBufferedRow)
        {
            if (_textRowSource is not null)
            {
                SetHasCurrentTextRow(true);
            }
            else
            {
                _currentRawRow = _bufferedRawRow;
                _currentStringRow = _bufferedStringRow;
            }

            _bufferedRawRow = null;
            _bufferedStringRow = null;
            _hasBufferedRow = false;
        }
        else
        {
            if (!MoveNextRow())
            {
                _hasRows ??= false;
                ClearCurrentRow();
                return false;
            }

            cancellationToken.ThrowIfCancellationRequested();
            _processingCancellationToken.ThrowIfCancellationRequested();
        }

        _hasRows ??= true;
        ClearConvertedRow();
        _rowIndex++;
        return true;
    }

    /// <inheritdoc />
    public override void Close()
    {
        if (_closed)
        {
            return;
        }

        _closed = true;
        SetHasCurrentTextRow(false);
        _rows?.Dispose();
        _stringRows?.Dispose();
        _textRowSource?.Dispose();
        _rowOwner?.Dispose();
    }

    /// <inheritdoc />
    [UnconditionalSuppressMessage("Trimming", "IL2111", Justification = "The schema table stores Type values as data and does not reflect over Type.TypeInitializer or other Type members.")]
    public override DataTable GetSchemaTable()
    {
        var schema = new DataTable("SchemaTable");
        schema.Columns.Add(SchemaTableColumn.ColumnName, typeof(string));
        schema.Columns.Add(SchemaTableColumn.ColumnOrdinal, typeof(int));
        schema.Columns.Add(SchemaTableColumn.ColumnSize, typeof(int));
        schema.Columns.Add(SchemaTableColumn.NumericPrecision, typeof(short));
        schema.Columns.Add(SchemaTableColumn.NumericScale, typeof(short));
        schema.Columns.Add(SchemaTableColumn.DataType, typeof(Type));
        schema.Columns.Add(SchemaTableColumn.ProviderType, typeof(int));
        schema.Columns.Add(SchemaTableColumn.IsLong, typeof(bool));
        schema.Columns.Add(SchemaTableColumn.AllowDBNull, typeof(bool));
        schema.Columns.Add(IsReadOnlyColumn, typeof(bool));
        schema.Columns.Add(IsRowVersionColumn, typeof(bool));
        schema.Columns.Add(SchemaTableColumn.IsUnique, typeof(bool));
        schema.Columns.Add(SchemaTableColumn.IsKey, typeof(bool));
        schema.Columns.Add(IsAutoIncrementColumn, typeof(bool));
        schema.Columns.Add(SchemaTableColumn.BaseSchemaName, typeof(string));
        schema.Columns.Add(BaseCatalogNameColumn, typeof(string));
        schema.Columns.Add(SchemaTableColumn.BaseTableName, typeof(string));
        schema.Columns.Add(SchemaTableColumn.BaseColumnName, typeof(string));

        for (var i = 0; i < _columns.Length; i++)
        {
            var column = _columns[i];
            var row = schema.NewRow();
            row[SchemaTableColumn.ColumnName] = column.Name;
            row[SchemaTableColumn.ColumnOrdinal] = i;
            row[SchemaTableColumn.ColumnSize] = -1;
            row[SchemaTableColumn.NumericPrecision] = DBNull.Value;
            row[SchemaTableColumn.NumericScale] = DBNull.Value;
            row[SchemaTableColumn.DataType] = column.DataType;
            row[SchemaTableColumn.ProviderType] = 0;
            row[SchemaTableColumn.IsLong] = false;
            row[SchemaTableColumn.AllowDBNull] = !(column.SchemaColumn?.IsRequired == true);
            row[IsReadOnlyColumn] = true;
            row[IsRowVersionColumn] = false;
            row[SchemaTableColumn.IsUnique] = false;
            row[SchemaTableColumn.IsKey] = false;
            row[IsAutoIncrementColumn] = false;
            row[SchemaTableColumn.BaseSchemaName] = DBNull.Value;
            row[BaseCatalogNameColumn] = DBNull.Value;
            row[SchemaTableColumn.BaseTableName] = DBNull.Value;
            row[SchemaTableColumn.BaseColumnName] = column.Name;
            schema.Rows.Add(row);
        }

        return schema;
    }

    /// <inheritdoc />
    protected override void Dispose(bool disposing)
    {
        if (disposing)
        {
            Close();
        }

        base.Dispose(disposing);
    }

    private bool EnsureBufferedRow()
    {
        if (_hasBufferedRow)
        {
            return true;
        }

        if (_checkedForRows || _currentRawRow is not null || _currentStringRow is not null)
        {
            return _currentRawRow is not null || _currentStringRow is not null || _hasCurrentTextRow;
        }

        _checkedForRows = true;
        if (_textRowSource is not null)
        {
            if (!_textRowSource.Read())
            {
                return false;
            }

            _hasBufferedRow = true;
            return true;
        }

        if (_rows is not null)
        {
            if (!_rows.MoveNext())
            {
                return false;
            }

            _bufferedRawRow = _rows.Current;
            _bufferedStringRow = null;
            _hasBufferedRow = true;
            return true;
        }

        if (_stringRows is null || !_stringRows.MoveNext())
        {
            return false;
        }

        _bufferedRawRow = null;
        _bufferedStringRow = _stringRows.Current;
        ValidateStringRowColumnCount(_bufferedStringRow);
        _hasBufferedRow = true;
        return true;
    }

    private bool MoveNextRow()
    {
        if (_textRowSource is not null)
        {
            SetHasCurrentTextRow(_textRowSource.Read());
            return _hasCurrentTextRow;
        }

        if (_rows is not null)
        {
            if (!_rows.MoveNext())
            {
                return false;
            }

            _currentRawRow = _rows.Current;
            _currentStringRow = null;
            return true;
        }

        if (_stringRows is null || !_stringRows.MoveNext())
        {
            return false;
        }

        _currentRawRow = null;
        _currentStringRow = _stringRows.Current;
        ValidateStringRowColumnCount(_currentStringRow);
        return true;
    }

    private void MarkReadFailed()
    {
        _readFailed = true;
        ClearCurrentRow();
        _bufferedRawRow = null;
        _bufferedStringRow = null;
        _hasBufferedRow = false;
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private void SetHasCurrentTextRow(bool value)
    {
        _hasCurrentTextRow = value;
#if NET8_0_OR_GREATER
        // Rows usually keep the same source, and comparing first skips the write barrier.
        CsvParser.CsvUtf8StreamDataReaderRowSource? rows = value && _directUtf8TextRows is { ReadsBytes: true } ? _directUtf8TextRows : null;
        if (!ReferenceEquals(_currentUtf8TextRows, rows))
        {
            _currentUtf8TextRows = rows;
        }
#endif
    }

    private void ClearCurrentRow()
    {
        _currentRawRow = null;
        _currentStringRow = null;
        SetHasCurrentTextRow(false);
        ClearConvertedRow();
    }

    private void ClearConvertedRow()
    {
        if (_currentConvertedRow is not null)
        {
            Array.Clear(_currentConvertedRow, 0, _currentConvertedRow.Length);
        }
    }

#if NET8_0_OR_GREATER
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private bool TryGetDirectTextSpan(int ordinal, out ReadOnlySpan<char> text)
    {
        if (_useDirectTextSourceStrings)
        {
            if (!_hasCurrentTextRow)
            {
                ThrowInvalidTextReaderState();
            }

            text = _textRowSource!.GetSpan(ordinal);
            return true;
        }

        text = default;
        return false;
    }
#endif

#if NET6_0_OR_GREATER
    [DoesNotReturn]
#endif
    private void ThrowInvalidTextReaderState()
    {
        throw new InvalidOperationException(_closed
            ? "The reader is closed."
            : "The reader is not positioned on a row.");
    }

    private static bool CanUseRawStringValues(CsvDataColumnProjection[] columns)
    {
        for (var i = 0; i < columns.Length; i++)
        {
            if (columns[i].DataType != typeof(string) || columns[i].SchemaColumn is not null)
            {
                return false;
            }
        }

        return true;
    }

    private static bool CanUseDirectValueConversion(CsvDataColumnProjection[] columns)
    {
        for (var i = 0; i < columns.Length; i++)
        {
            if (columns[i].ConversionKind == CsvDataConversionKind.General)
            {
                return false;
            }
        }

        return true;
    }

    private static Dictionary<string, int> CreateOrdinalMap(CsvDataColumnProjection[] columns)
    {
        var ordinals = new Dictionary<string, int>(columns.Length, StringComparer.OrdinalIgnoreCase);
        for (var i = 0; i < columns.Length; i++)
        {
            if (!ordinals.ContainsKey(columns[i].Name))
            {
                ordinals.Add(columns[i].Name, i);
            }
        }

        return ordinals;
    }

    private object GetRawStringValue(int ordinal)
    {
        if ((uint)ordinal >= (uint)_columns.Length)
        {
            throw new IndexOutOfRangeException();
        }

        if (_currentStringRow is not null)
        {
            if (ordinal < _sourceColumnCount)
            {
                if (ordinal >= _currentStringRow.Count)
                {
                    return string.Empty;
                }

                var value = _currentStringRow[ordinal];
                return _stringNullValue is not null && _stringRowOptions!.IsNullMarker(value)
                    ? DBNull.Value
                    : value;
            }

            var staticIndex = ordinal - _sourceColumnCount;
            var staticValue = _staticColumnValues is not null && staticIndex < _staticColumnValues.Length
                ? _staticColumnValues[staticIndex]
                : null;

            return staticValue switch
            {
                null => DBNull.Value,
                DBNull => DBNull.Value,
                string staticText => staticText,
                _ => CsvDataProjectionConverter.ConvertValue(staticValue, _columns[ordinal], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy)
            };
        }

        var rawValue = GetRawValue(ordinal);
        if (rawValue is null || rawValue == DBNull.Value)
        {
            return DBNull.Value;
        }

        if (rawValue is string text)
        {
            return text;
        }

        return CsvDataProjectionConverter.ConvertValue(rawValue, _columns[ordinal], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy);
    }

    private object? GetRawValue(int ordinal)
    {
#if NET8_0_OR_GREATER
        if (_asyncTextRowSource is { HasStaticValues: true } asynchronousRows)
            return asynchronousRows.GetRawValue(ordinal);
#endif
        if (_textRowSource is not null)
        {
            return _stringNullValue is not null && _textRowSource.IsNull(ordinal, _stringNullValue)
                ? null
                : _textRowSource.GetString(ordinal);
        }

        if (_currentStringRow is null)
        {
            return ordinal < _currentRawRow!.Length ? _currentRawRow[ordinal] : null;
        }

        if (ordinal < _sourceColumnCount)
        {
            if (ordinal >= _currentStringRow.Count)
            {
                return string.Empty;
            }

            var value = _currentStringRow[ordinal];
            return _stringNullValue is not null && _stringRowOptions!.IsNullMarker(value)
                    ? null
                    : value;
        }

        var staticIndex = ordinal - _sourceColumnCount;
        return _staticColumnValues is not null && staticIndex < _staticColumnValues.Length
            ? _staticColumnValues[staticIndex]
            : null;
    }

    private int GetStringRowValues(object[] values, int count)
    {
        var row = _currentStringRow!;
        var rowValueCount = Math.Min(Math.Min(count, row.Count), _sourceColumnCount);
        if (_stringNullValue is null)
        {
            for (var i = 0; i < rowValueCount; i++)
            {
                values[i] = row[i];
            }
        }
        else
        {
            for (var i = 0; i < rowValueCount; i++)
            {
                var value = row[i];
                values[i] = _stringRowOptions!.IsNullMarker(value)
                    ? DBNull.Value
                    : value;
            }
        }

        var missingCount = Math.Min(count, _sourceColumnCount);
        for (var i = rowValueCount; i < missingCount; i++)
        {
            values[i] = string.Empty;
        }

        for (var i = _sourceColumnCount; i < count; i++)
        {
            values[i] = GetRawStringValue(i);
        }

        return count;
    }

    private int GetDirectStringRowValues(object[] values, int count)
    {
        var row = _currentStringRow!;
        var rowValueCount = Math.Min(Math.Min(count, row.Count), _sourceColumnCount);
        for (var i = 0; i < rowValueCount; i++)
        {
            var value = row[i];
            values[i] = _stringNullValue is not null && _stringRowOptions!.IsNullMarker(value)
                ? ConvertDirectStringValue(i, null)
                : ConvertDirectStringValue(i, value);
        }

        var missingCount = Math.Min(count, _sourceColumnCount);
        for (var i = rowValueCount; i < missingCount; i++)
        {
            values[i] = ConvertDirectStringValue(i, string.Empty);
        }

        for (var i = _sourceColumnCount; i < count; i++)
        {
            var staticIndex = i - _sourceColumnCount;
            var staticValue = _staticColumnValues is not null && staticIndex < _staticColumnValues.Length
                ? _staticColumnValues[staticIndex]
                : null;

            values[i] = CsvDataProjectionConverter.ConvertValue(staticValue, _columns[i], _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy);
        }

        return count;
    }

    private object GetTextSourceRawStringValue(int ordinal)
    {
        if ((uint)ordinal >= (uint)_sourceColumnCount)
        {
            throw new IndexOutOfRangeException();
        }

        var source = _textRowSource!;
        return _stringNullValue is not null && source.IsNull(ordinal, _stringNullValue)
            ? DBNull.Value
            : source.GetString(ordinal);
    }

    private int GetDirectTextSourceValues(object[] values, int count)
    {
        var source = _textRowSource!;
        var valueCount = Math.Min(count, _sourceColumnCount);
        for (var i = 0; i < valueCount; i++)
        {
#if NET8_0_OR_GREATER
            values[i] = ConvertDirectTextSourceValue(i);
#else
            values[i] = _stringNullValue is not null && source.IsNull(i, _stringNullValue)
                ? ConvertDirectStringValue(i, null)
                : ConvertDirectStringValue(i, source.GetString(i));
#endif
        }

        for (var i = valueCount; i < count; i++)
        {
            values[i] = DBNull.Value;
        }

        return count;
    }

#if NET8_0_OR_GREATER
    /// <summary>The text of a present field of an untyped reader, valid until the next field is read.</summary>
    internal ReadOnlySpan<char> GetTextSpan(int ordinal) =>
        _textRowSource is not null ? _textRowSource.GetSpan(ordinal) : GetString(ordinal).AsSpan();

    private object ConvertDirectTextSourceValue(int ordinal)
    {
        var source = _textRowSource!;
        if (_stringNullValue is not null && source.IsNull(ordinal, _stringNullValue))
        {
            return CsvDataProjectionConverter.GetDirectMissingValue(_columns[ordinal], _rowIndex);
        }

        var column = _columns[ordinal];
        // Numbers parse from the UTF-8 field text without widening it to characters first.
        if (_utf8StreamTextRowSource is not null &&
            CsvDataProjectionConverter.IsNumber(column.ConversionKind) &&
            _utf8StreamTextRowSource.TryGetUtf8Text(ordinal, out var utf8Text) &&
            utf8Text.Length > 0 &&
            CsvDataProjectionConverter.TryConvertUtf8Number(utf8Text, column.ConversionKind, _culture, out var number))
        {
            return number;
        }

        if (column.ConversionKind == CsvDataConversionKind.String)
        {
            string value = source.GetString(ordinal);
            return value.Length == 0 && column.SchemaColumn?.IsRequired == true
                ? CsvDataProjectionConverter.GetDirectMissingValue(column, _rowIndex)
                : value;
        }

        var text = source.GetSpan(ordinal);
        if (text.Length == 0 && column.SchemaColumn?.IsRequired == true)
        {
            return CsvDataProjectionConverter.GetDirectMissingValue(column, _rowIndex);
        }

        return CsvDataProjectionConverter.ConvertTextSpan(
            text,
            column,
            _rowIndex,
            _culture,
            _dateTimeFormats,
            _mappingErrorValuePolicy);
    }
#endif

    private object ConvertDirectStringValue(int ordinal, string? text)
    {
        var column = _columns[ordinal];
        if (text is null ||
            (text.Length == 0 &&
                (column.ConversionKind != CsvDataConversionKind.String || column.SchemaColumn?.IsRequired == true)))
        {
            return CsvDataProjectionConverter.GetDirectMissingValue(column, _rowIndex);
        }

        switch (column.ConversionKind)
        {
            case CsvDataConversionKind.String:
                return text;
            case CsvDataConversionKind.Int32:
                if (ReferenceEquals(_culture, CultureInfo.InvariantCulture) &&
                    CsvDataProjectionConverter.TryParseInvariantInt32(text, out var fastInt32))
                {
                    return fastInt32;
                }

                if (int.TryParse(text, NumberStyles.Any, _culture, out var int32))
                {
                    return int32;
                }

                break;
            case CsvDataConversionKind.Decimal:
                if (ReferenceEquals(_culture, CultureInfo.InvariantCulture) &&
                    CsvDataProjectionConverter.TryParseInvariantDecimal(text, out var fastDecimal))
                {
                    return fastDecimal;
                }

                if (decimal.TryParse(text, NumberStyles.Any, _culture, out var decimalValue))
                {
                    return decimalValue;
                }

                break;
            case CsvDataConversionKind.DateTime:
                if (TryParseDateTime(text, out var dateTime))
                {
                    return dateTime;
                }

                break;
            case CsvDataConversionKind.Boolean:
                if (bool.TryParse(text, out var boolean))
                {
                    return boolean;
                }

                if (text == "0" || text == "1")
                {
                    return text == "1";
                }

                break;
            case CsvDataConversionKind.Guid:
                if (Guid.TryParse(text, out var guid))
                {
                    return guid;
                }

                break;
        }

        return CsvDataProjectionConverter.ConvertValue(text, column, _rowIndex, _culture, _dateTimeFormats, _mappingErrorValuePolicy);
    }

    private static int GetParsedStringRawRowValues(object?[] row, object[] values, int count)
    {
        var rowValueCount = Math.Min(count, row.Length);
        Array.Copy(row, values, rowValueCount);
        for (var i = rowValueCount; i < count; i++)
        {
            values[i] = DBNull.Value;
        }

        return count;
    }

    private bool TryParseDateTime(string text, out DateTime dateTime)
    {
        if (_dateTimeFormats is { Count: > 0 } &&
            DateTime.TryParseExact(text, DateTimeFormatList.ToArray(_dateTimeFormats), _culture, DateTimeStyles.RoundtripKind, out dateTime))
        {
            return true;
        }

        if (!DateTimeFormatList.AllowsOther(_dateTimeFormats))
        {
            dateTime = default;
            return false;
        }

        if (_dateTimeFormats is not { Count: > 0 } &&
            ReferenceEquals(_culture, CultureInfo.InvariantCulture) &&
            CsvDataProjectionConverter.TryParseDefaultInvariantDateTime(text, out dateTime))
        {
            return true;
        }

        // ISO 8601 text, the writers' default, is Gregorian whatever the culture's calendar.
        if (CsvDataProjectionConverter.IsIsoDate(text) && DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out dateTime))
        {
            return true;
        }

        return DateTime.TryParse(text, _culture, DateTimeStyles.RoundtripKind, out dateTime);
    }

    private object GetParsedStringRawValue(object?[] row, int ordinal)
    {
        if ((uint)ordinal >= (uint)_columns.Length)
        {
            throw new IndexOutOfRangeException();
        }

        return ordinal < row.Length
            ? row[ordinal] ?? DBNull.Value
            : DBNull.Value;
    }

    private void ValidateStringRowColumnCount(IReadOnlyList<string> row)
    {
        if (_stringRowOptions!.ColumnCountMismatchPolicy == CsvColumnCountMismatchPolicy.Strict &&
            row.Count != _sourceColumnCount)
        {
            throw new CsvException($"Row contains {row.Count} values but header defines {_sourceColumnCount} columns.");
        }
    }

    private static object?[]? CaptureStaticColumnValues(IReadOnlyDictionary<string, object?>? staticColumns)
    {
        if (staticColumns is null || staticColumns.Count == 0)
        {
            return null;
        }

        var values = new object?[staticColumns.Count];
        var index = 0;
        foreach (var staticColumn in staticColumns)
        {
            values[index++] = staticColumn.Value;
        }

        return values;
    }

    private void EnsureOpenRow()
    {
        if (_closed)
        {
            throw new InvalidOperationException("The reader is closed.");
        }

        if (_currentRawRow is null && _currentStringRow is null && !_hasCurrentTextRow)
        {
            throw new InvalidOperationException("The reader is not positioned on a row.");
        }
    }
}
