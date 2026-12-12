using System.Data;
using System.Globalization;
using OfficeIMO.Csv;
using PSWriteOffice.Services;

namespace PSWriteOffice.Cmdlets.Csv;

internal sealed class CsvPowerShellObjectProjector
{
    private string[]? _columns;
    private object?[]? _values;
    private string?[]? _textValues;
    private PowerShellObjectNormalizerOptions _normalizerOptions = PowerShellObjectNormalizerOptions.Default;
    private bool _allowTrustedTextRows = true;
    private bool _validateColumns;
    private bool _typedDataReaderOptions;

    public void Reset()
    {
        _columns = null;
        _values = null;
        _textValues = null;
        _validateColumns = false;
        _allowTrustedTextRows = true;
        _typedDataReaderOptions = false;
    }

    public void UseCsvOptions(
        CsvSaveOptions options,
        int maxCollectionItems = PowerShellObjectNormalizerOptions.DefaultMaxCollectionItems,
        int maxNestingDepth = PowerShellObjectNormalizerOptions.DefaultMaxNestingDepth)
    {
        ArgumentNullException.ThrowIfNull(options);

        _allowTrustedTextRows = options.DateTimeFormat == null && !options.ConvertToUtc;
        _typedDataReaderOptions = WritesTypedDataReaderValues(options);
        _normalizerOptions = new PowerShellObjectNormalizerOptions
        {
            Culture = options.Culture ?? CultureInfo.InvariantCulture,
            FormatScalarValuesAsText = _allowTrustedTextRows,
            RoundTripScalarText = true,
            MaxCollectionItems = maxCollectionItems,
            MaxNestingDepth = maxNestingDepth
        };
    }

    public void UseColumns(IReadOnlyList<string> columns, bool validateColumns)
    {
        ArgumentNullException.ThrowIfNull(columns);

        _columns = columns.ToArray();
        _values = new object?[_columns.Length];
        _textValues = new string?[_columns.Length];
        _validateColumns = validateColumns;
    }

    public IReadOnlyList<string>? CurrentColumns => _columns;

    /// <summary>
    /// Wraps a reader so boxed values get the PowerShell cell normalization. With comma-separated invariant output
    /// and default quoting, a reader whose columns are all kinds the CSV writer formats from typed reads is returned
    /// as is: the wrapper changes only boxed values, so it would cost a call per field without changing the output.
    /// </summary>
    public IDataReader NormalizeDataReader(IDataReader reader) =>
        _typedDataReaderOptions && HasOnlyTypedScalarColumns(reader)
            ? reader
            : new PowerShellNormalizingDataReader(reader, _normalizerOptions);

    /// <summary>The options under which the CSV writer formats typed data-reader columns from typed reads.</summary>
    private static bool WritesTypedDataReaderValues(CsvSaveOptions options) =>
        ReferenceEquals(options.Culture, CultureInfo.InvariantCulture)
        && options.Delimiter == ','
        && (string.IsNullOrEmpty(options.DelimiterText) || options.DelimiterText == ",")
        && options.QuoteMode == CsvQuoteMode.AsNeeded
        && options.EscapeMode == CsvEscapeMode.None
        && options.QuoteCharacter == '"'
        && (options.EscapeCharacter is null || options.EscapeCharacter == '"')
        && options.QuoteFields.Count == 0
        && options.FormulaInjectionPolicy == CsvFormulaInjectionPolicy.Preserve;

    private static bool HasOnlyTypedScalarColumns(IDataReader reader)
    {
        try
        {
            for (var i = 0; i < reader.FieldCount; i++)
            {
                var type = reader.GetFieldType(i);
                if (type is null || !IsTypedScalarColumn(Nullable.GetUnderlyingType(type) ?? type))
                {
                    return false;
                }
            }
        }
        catch (Exception exception) when (exception is NotSupportedException or NotImplementedException or InvalidOperationException)
        {
            return false;
        }

        return true;
    }

    /// <summary>Column types the CSV writer formats from typed reads, never from the boxed value.</summary>
    private static bool IsTypedScalarColumn(Type type) =>
        type == typeof(string) || type == typeof(int) || type == typeof(long) || type == typeof(decimal) ||
        type == typeof(double) || type == typeof(bool) || type == typeof(DateTime) || type == typeof(DateTimeOffset);

    public object? NormalizeCellValue(object? value) =>
        PowerShellObjectNormalizer.NormalizeCellValueForTable(value, _normalizerOptions);

    public void ValidateObjectColumns(object? value, IReadOnlyList<string> columns)
    {
        ArgumentNullException.ThrowIfNull(columns);

        ValidateFirstRowColumns(value, columns);
    }

    public bool CanProjectColumns(object? value, IReadOnlyList<string> columns)
    {
        ArgumentNullException.ThrowIfNull(columns);

        return TryGetProjectableColumns(value, columns, out _);
    }

    public void WriteObject(object? value, CsvRowWriter writer)
    {
        if (_columns != null &&
            _values != null)
        {
            if (_validateColumns)
            {
                ValidateFirstRowColumns(value, _columns);
            }

            if (_allowTrustedTextRows &&
                _textValues != null &&
                PowerShellObjectNormalizer.TryProjectPSObjectTextIntoKnownColumns(value, _columns, _textValues, _normalizerOptions))
            {
                WriteProjectedTextRow(writer, _columns, _textValues);
                return;
            }

            if (PowerShellObjectNormalizer.TryProjectPSObjectIntoKnownColumns(value, _columns, _values, _normalizerOptions))
            {
                WriteProjectedRow(writer, _columns, _values);
                return;
            }

            if (!TryProjectIntoExistingColumns(value, _columns, _values))
            {
                Array.Clear(_values, 0, _values.Length);
            }

            WriteProjectedRow(writer, _columns, _values);
            return;
        }

        if (PowerShellObjectNormalizer.TryProjectItem(value, null, out var columns, out var values, _normalizerOptions))
        {
            _columns = columns;
            _values = new object?[columns.Length];
            _textValues = new string?[columns.Length];
            writer.WriteRow(_columns, values);
            return;
        }

        writer.WriteObject(PowerShellObjectNormalizer.NormalizeItem(value));
    }

    private static void WriteProjectedTextRow(CsvRowWriter writer, string[] columns, string?[] values)
    {
        if (writer.HasRows)
        {
            writer.WriteTextRow(values);
            return;
        }

        writer.WriteRow(columns, values);
    }

    private static void WriteProjectedRow(CsvRowWriter writer, string[] columns, object?[] values)
    {
        if (writer.HasRows)
        {
            writer.WriteRow(values);
            return;
        }

        writer.WriteRow(columns, values);
    }

    private bool TryProjectIntoExistingColumns(object? value, string[] columns, object?[] values)
    {
        if (_validateColumns)
        {
            ValidateFirstRowColumns(value, columns);
        }

        return PowerShellObjectNormalizer.TryProjectItemInto(value, columns, values, _normalizerOptions);
    }

    private void ValidateFirstRowColumns(object? value, IReadOnlyList<string> columns)
    {
        if (TryGetProjectableColumns(value, columns, out var missingColumn))
        {
            return;
        }

        if (missingColumn != null)
        {
            throw new CsvException($"Cannot append CSV because the input object is missing the existing column '{missingColumn}'. Use -Force to append with blank values for missing columns.");
        }
    }

    private bool TryGetProjectableColumns(object? value, IReadOnlyList<string> columns, out string? missingColumn)
    {
        missingColumn = null;
        if (!PowerShellObjectNormalizer.TryProjectItem(value, null, out var sourceColumns, out _, _normalizerOptions))
        {
            return false;
        }

        var sourceColumnSet = new HashSet<string>(sourceColumns, StringComparer.OrdinalIgnoreCase);
        foreach (var column in columns)
        {
            if (!sourceColumnSet.Contains(column))
            {
                missingColumn = column;
                return false;
            }
        }

        return true;
    }
}
