using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using OfficeIMO.Core.Internal;

namespace OfficeIMO.Data;

/// <summary>Supplies conversion metadata for a tabular data reader.</summary>
public interface IDataReaderMappingMetadata {
    /// <summary>Gets the culture used when text values are converted to typed properties.</summary>
    CultureInfo MappingCulture { get; }

    /// <summary>Gets optional exact date and time formats used during typed conversion.</summary>
    IReadOnlyList<string>? MappingDateTimeFormats { get; }

    /// <summary>Gets an optional converter invoked before the built-in typed conversion pipeline.</summary>
    Func<object, Type, CultureInfo, (bool ok, object? value)>? MappingTypeConverter { get; }

    /// <summary>Gets whether every non-empty source column must resolve to a writable property.</summary>
    bool RequireAllColumnsMapped { get; }
}

/// <summary>Controls whether typed-mapping failures may include source values.</summary>
public enum DataMappingErrorValuePolicy {
    /// <summary>Preserve converter and framework error details, which may include the source value.</summary>
    Include = 0,

    /// <summary>Omit source values and converter exception details from mapping errors.</summary>
    Redact = 1
}

/// <summary>Supplies error-detail policy for typed mapping without extending the base metadata contract.</summary>
public interface IDataReaderMappingErrorMetadata {
    /// <summary>Gets how source values are represented in typed-mapping failures.</summary>
    DataMappingErrorValuePolicy MappingErrorValuePolicy { get; }
}

// Opt-in from sources that want automatic typed mapping to omit rows with no mapped values.
internal interface IDataReaderMappedRowFilter {
    bool SkipEmptyMappedRows { get; }
    bool HasMappedCellValue(int ordinal);
}

internal interface IDataReaderFastMappingValues {
    bool HasOnlyNonNullFastValues { get; }
}

/// <summary>
/// Exposes the reader that owns the current row when a reader forwards to another one,
/// so typed mapping can qualify and read fields without the forwarding layer.
/// </summary>
internal interface IDataReaderMappingRowSource {
    DbDataReader? CurrentRowReader { get; }
}

internal interface IDataReaderFastValueSource {
    IDataReaderFastValueSource? FastValueSource { get; }
    bool TryGetUtf8Value(int ordinal, out ArraySegment<byte> value);
    bool TryGetInt64(int ordinal, out long value);
    bool TryGetDouble(int ordinal, out double value);
    bool TryGetDateTime(int ordinal, out DateTime value);
}

internal interface IDataReaderParallelBatchSource {
    CancellationToken ParallelBatchCancellationToken { get; }

    bool CanReadParallelBatches { get; }

    int PreferredParallelBatchSize { get; }

    bool TryReadParallelBatch(
        int preferredBatchSize,
        CancellationToken cancellationToken,
        out DbDataReader? batchReader);
}

/// <summary>Allows typed batches without changing the record exposed to caller factories.</summary>
internal interface IDataReaderTypedParallelBatchSource : IDataReaderParallelBatchSource {
    bool CanReadTypedParallelBatches { get; }
}

internal interface IDataReaderParallelBatchInfo {
    int ParallelBatchRowCount { get; }
}

/// <summary>Supplies additional column aliases for a model property.</summary>
public interface IDataColumnAliasProvider {
    /// <summary>Gets the column names that may bind to the decorated property.</summary>
    IReadOnlyList<string> ColumnAliases { get; }
}

/// <summary>Reports a failure while mapping tabular values to a typed model.</summary>
public sealed class DataMappingException : InvalidOperationException {
    /// <summary>Initializes a mapping exception with a descriptive message.</summary>
    public DataMappingException(string message) : base(message) { }
}

/// <summary>Defines explicit, AOT-friendly column assignments for a typed row.</summary>
public sealed class RowMapper<T> where T : new() {
    internal List<IRowMappingEntry<T>> Entries { get; } = new();

    /// <summary>Binds a named column to an assignment delegate.</summary>
    public RowMapper<T> FromColumn<TValue>(string columnName, Func<T, TValue, T> assign) {
        return FromColumn(columnName, assign, null);
    }

    /// <summary>Binds a named column with per-column conversion or missing-column controls.</summary>
    public RowMapper<T> FromColumn<TValue>(string columnName, Func<T, TValue, T> assign, RowMappingColumnOptions? options) {
        ArgumentException.ThrowIfNullOrWhiteSpace(columnName);
        ArgumentNullException.ThrowIfNull(assign);

        Entries.Add(new RowMappingEntry<T, TValue>(new[] { columnName }, assign, options));
        return this;
    }

    /// <summary>Binds the first matching column name or alias to an assignment delegate.</summary>
    public RowMapper<T> FromColumns<TValue>(
        IReadOnlyList<string> columnNames,
        Func<T, TValue, T> assign) {
        return FromColumns(columnNames, assign, null);
    }

    /// <summary>Binds the first matching alias with per-column conversion or missing-column controls.</summary>
    public RowMapper<T> FromColumns<TValue>(
        IReadOnlyList<string> columnNames,
        Func<T, TValue, T> assign,
        RowMappingColumnOptions? options) {
        ArgumentNullException.ThrowIfNull(columnNames);
        ArgumentNullException.ThrowIfNull(assign);
        string[] names = columnNames
            .Where(static name => !string.IsNullOrWhiteSpace(name))
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToArray();
        if (names.Length == 0) {
            throw new ArgumentException("At least one non-empty column name is required.", nameof(columnNames));
        }

        Entries.Add(new RowMappingEntry<T, TValue>(names, assign, options));
        return this;
    }
}

/// <summary>Typed row projections for any forward-only <see cref="DbDataReader"/>.</summary>
public static partial class DataReaderMappingExtensions {
    /// <summary>
    /// Projects the remaining unread rows by matching column names to public properties and their constructor parameters.
    /// The caller retains ownership of the reader.
    /// </summary>
    public static IEnumerable<T> RowsAs<
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicConstructors)] T>(
        this DbDataReader reader) {
        ArgumentNullException.ThrowIfNull(reader);
        return EnumerateAutomatic<T>(reader);
    }

    /// <summary>
    /// Projects the remaining unread rows using explicit column assignments.
    /// The caller retains ownership of the reader.
    /// </summary>
    public static IEnumerable<T> RowsAs<T>(
        this DbDataReader reader,
        Action<RowMapper<T>> configure) where T : new() {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(configure);
        return EnumerateExplicit(reader, configure);
    }

    /// <summary>
    /// Projects the remaining unread rows with a caller-supplied factory.
    /// This overload supports constructor-bound and other models without a public parameterless constructor.
    /// The caller retains ownership of the reader.
    /// </summary>
    /// <param name="reader">Reader positioned before the first row to project.</param>
    /// <param name="factory">Creates one model instance from the current row.</param>
    public static IEnumerable<T> RowsAs<T>(
        this DbDataReader reader,
        Func<IDataRecord, T> factory) {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(factory);
        return EnumerateFactory(reader, factory);
    }

    internal static IEnumerable<T> EnumerateAutomatic<
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicConstructors)] T>(
        DbDataReader reader, CancellationToken cancellationToken = default) {
        if (reader.FieldCount == 0) yield break;

        GetConversionOptions(
            reader,
            out CultureInfo culture,
            out IReadOnlyList<string>? dateTimeFormats,
            out Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            out bool requireAllColumnsMapped,
            out DataMappingErrorValuePolicy errorValuePolicy);
        string[] headers = GetHeaders(reader);
        AutomaticRowMappingPlan<T> plan = AutomaticRowMappingPlan<T>.Create(headers, requireAllColumnsMapped);
        RowMappingErrorCollector? errors = RowMappingErrorCollector.Create(reader, headers, errorValuePolicy);
        bool skipEmptyRows = reader is IDataReaderMappedRowFilter { SkipEmptyMappedRows: true };
        Func<DbDataReader, T>? fastMap = errors is null ? plan.GetFastReaderMap(reader, typeConverter) : null;
        if (fastMap is not null) {
            while (reader.Read()) {
                if (skipEmptyRows && !plan.HasMappedValue(reader)) continue;
                T row;
                try {
                    row = fastMap(reader);
                } catch (AutomaticRowMappingPlan<T>.TypedReaderValueException) {
                    row = plan.MapReaderRowSlow(
                        reader,
                        culture,
                        dateTimeFormats,
                        typeConverter,
                        errorValuePolicy);
                }
                yield return row;
            }
            yield break;
        }

        var rowSource = reader as IDataReaderMappingRowSource;
        DbDataReader? qualifiedReader = null;
        AutomaticRowMappingPlan<T>.RowReaderQualification qualification = default;
        while (reader.Read()) {
            errors?.NextRow(cancellationToken);
            if (skipEmptyRows && !plan.HasMappedValue(reader)) continue;
            DbDataReader rowReader = rowSource?.CurrentRowReader ?? reader;
            if (!ReferenceEquals(rowReader, qualifiedReader)) {
                qualification = plan.Qualify(rowReader, typeConverter);
                qualifiedReader = rowReader;
            }
            if (plan.TryMapReaderRow(
                reader,
                qualification,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy,
                errors,
                out T mapped)) yield return mapped;
        }
    }

    internal static IEnumerable<T> EnumerateExplicit<T>(
        DbDataReader reader,
        Action<RowMapper<T>> configure, CancellationToken cancellationToken = default) where T : new() {
        if (reader.FieldCount == 0) yield break;

        string[] headers = GetHeaders(reader);
        ExplicitRowMappingPlan<T> plan = ExplicitRowMappingPlan<T>.Create(headers, configure);
        if (plan.IsEmpty) yield break;

        GetConversionOptions(
            reader,
            out CultureInfo culture,
            out IReadOnlyList<string>? dateTimeFormats,
            out Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            out _,
            out DataMappingErrorValuePolicy errorValuePolicy);
        RowMappingErrorCollector? errors = RowMappingErrorCollector.Create(reader, headers, errorValuePolicy);
        while (reader.Read()) {
            errors?.NextRow(cancellationToken);
            if (plan.TryMapReaderRow(
                reader,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy,
                errors,
                out T mapped)) yield return mapped;
        }
    }

    private static IEnumerable<T> EnumerateFactory<T>(
        DbDataReader reader,
        Func<IDataRecord, T> factory) {
        if (reader.FieldCount == 0) yield break;

        while (reader.Read()) {
            yield return factory(reader);
        }
    }

    internal static string[] GetHeaders(DbDataReader reader) {
        var headers = new string[reader.FieldCount];
        for (int index = 0; index < headers.Length; index++) {
            headers[index] = reader.GetName(index);
        }
        return headers;
    }

    internal static void GetConversionOptions(
        DbDataReader reader,
        out CultureInfo culture,
        out IReadOnlyList<string>? dateTimeFormats,
        out Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        out bool requireAllColumnsMapped,
        out DataMappingErrorValuePolicy errorValuePolicy) {
        if (reader is IDataReaderMappingMetadata metadata) {
            culture = metadata.MappingCulture;
            dateTimeFormats = metadata.MappingDateTimeFormats;
            typeConverter = metadata.MappingTypeConverter;
            requireAllColumnsMapped = metadata.RequireAllColumnsMapped;
        } else {
            culture = CultureInfo.InvariantCulture;
            dateTimeFormats = null;
            typeConverter = null;
            requireAllColumnsMapped = false;
        }

        errorValuePolicy = reader is IDataReaderMappingErrorMetadata errorMetadata
            ? errorMetadata.MappingErrorValuePolicy
            : DataMappingErrorValuePolicy.Include;
    }
}

internal interface IRowMappingEntry<T> {
    IReadOnlyList<string> ColumnNames { get; }
    bool Optional { get; }
    Type ValueType { get; }
    T Apply(
        T instance,
        object? rawValue,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy);

    /// <summary>Converts a value for this column without assigning it.</summary>
    bool CanConvert(
        object? rawValue,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        out string? error);

    T ApplyReader(
        T instance,
        DbDataReader reader,
        int ordinal,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy);
}

internal sealed class RowMappingEntry<T, TValue> : IRowMappingEntry<T> {
    private readonly Func<T, TValue, T> _assign;
    private readonly RowMappingColumnOptions? _options;

    internal RowMappingEntry(IReadOnlyList<string> columnNames, Func<T, TValue, T> assign, RowMappingColumnOptions? options) {
        ColumnNames = columnNames;
        _assign = assign;
        _options = options?.Snapshot();
    }

    public IReadOnlyList<string> ColumnNames { get; }
    public Type ValueType => typeof(TValue);
    public bool Optional => _options?.Optional == true;

    public T Apply(
        T instance,
        object? rawValue,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy) {
        TValue? value = DataValueConverter.ConvertTo<TValue>(rawValue,
            _options?.Culture ?? culture,
            _options?.EffectiveDateTimeFormats ?? dateTimeFormats,
            _options?.TypeConverter ?? typeConverter,
            errorValuePolicy);
        return _assign(instance, value!);
    }

    public bool CanConvert(
        object? rawValue,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        out string? error) =>
        DataValueConverter.TryConvert(rawValue, typeof(TValue),
            _options?.Culture ?? culture,
            _options?.EffectiveDateTimeFormats ?? dateTimeFormats,
            _options?.TypeConverter ?? typeConverter,
            errorValuePolicy, out _, out error);

    public T ApplyReader(
        T instance,
        DbDataReader reader,
        int ordinal,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy) {
        if (typeConverter is null && _options?.TypeConverter is null &&
            _options?.Culture is null && _options?.DateTimeFormats is null &&
            DataReaderTypedMappingCompatibility.CanUseTypedGetter(reader, ordinal, typeof(TValue)) &&
            !reader.IsDBNull(ordinal) &&
            DataReaderTypedValueAccessor<TValue>.TryRead(reader, ordinal, out TValue? value)) {
            return _assign(instance, value!);
        }

        object? rawValue = DataReaderMappingValue.Read(reader, ordinal, typeof(TValue));
        return Apply(
            instance,
            ReferenceEquals(rawValue, DBNull.Value) ? null : rawValue,
            culture,
            dateTimeFormats,
            typeConverter,
            errorValuePolicy);
    }
}

internal static class DataReaderTypedValueAccessor<T> {
    private static readonly Func<DbDataReader, int, T>? Reader = CreateReader();

    internal static bool TryRead(DbDataReader reader, int ordinal, out T? value) {
        if (Reader is null) {
            value = default;
            return false;
        }

        try {
            value = Reader(reader, ordinal);
            return true;
        } catch (InvalidCastException) {
            value = default;
            return false;
        } catch (FormatException) {
            value = default;
            return false;
        } catch (OverflowException) {
            value = default;
            return false;
        }
    }

    private static Func<DbDataReader, int, T>? CreateReader() {
        if (typeof(T) == typeof(string)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, string>)ReadString;
        if (typeof(T) == typeof(bool)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, bool>)ReadBoolean;
        if (typeof(T) == typeof(byte)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, byte>)ReadByte;
        if (typeof(T) == typeof(char)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, char>)ReadChar;
        if (typeof(T) == typeof(DateTime)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, DateTime>)ReadDateTime;
        if (typeof(T) == typeof(decimal)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, decimal>)ReadDecimal;
        if (typeof(T) == typeof(double)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, double>)ReadDouble;
        if (typeof(T) == typeof(float)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, float>)ReadFloat;
        if (typeof(T) == typeof(Guid)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, Guid>)ReadGuid;
        if (typeof(T) == typeof(short)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, short>)ReadInt16;
        if (typeof(T) == typeof(int)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, int>)ReadInt32;
        if (typeof(T) == typeof(long)) return (Func<DbDataReader, int, T>)(object)(Func<DbDataReader, int, long>)ReadInt64;
        return null;
    }

    private static string ReadString(DbDataReader reader, int ordinal) => reader.GetString(ordinal);
    private static bool ReadBoolean(DbDataReader reader, int ordinal) => reader.GetBoolean(ordinal);
    private static byte ReadByte(DbDataReader reader, int ordinal) => reader.GetByte(ordinal);
    private static char ReadChar(DbDataReader reader, int ordinal) => reader.GetChar(ordinal);
    private static DateTime ReadDateTime(DbDataReader reader, int ordinal) => reader.GetDateTime(ordinal);
    private static decimal ReadDecimal(DbDataReader reader, int ordinal) => reader.GetDecimal(ordinal);
    private static double ReadDouble(DbDataReader reader, int ordinal) => reader.GetDouble(ordinal);
    private static float ReadFloat(DbDataReader reader, int ordinal) => reader.GetFloat(ordinal);
    private static Guid ReadGuid(DbDataReader reader, int ordinal) => reader.GetGuid(ordinal);
    private static short ReadInt16(DbDataReader reader, int ordinal) => reader.GetInt16(ordinal);
    private static int ReadInt32(DbDataReader reader, int ordinal) => reader.GetInt32(ordinal);
    private static long ReadInt64(DbDataReader reader, int ordinal) => reader.GetInt64(ordinal);
}

internal static class DataValueConverter {
    internal static T? ConvertTo<T>(
        object? value,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats = null,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include) {
        if (!TryConvert(value, typeof(T), culture, dateTimeFormats, typeConverter, errorValuePolicy, out object? result, out string? error)) {
            throw new DataMappingException(error ?? (errorValuePolicy == DataMappingErrorValuePolicy.Redact
                ? $"Value cannot be converted to {typeof(T).Name}."
                : $"Value '{value}' cannot be converted to {typeof(T).Name}."));
        }
        return (T?)result;
    }

    internal static bool TryConvert(
        object? value,
        Type targetType,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        out object? result,
        out string? error) =>
        TryConvert(
            value,
            targetType,
            culture,
            dateTimeFormats,
            typeConverter,
            DataMappingErrorValuePolicy.Include,
            out result,
            out error);

    internal static bool TryConvert(
        object? value,
        Type targetType,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        out object? result,
        out string? error) {
        error = null;
        result = null;
        Type? underlyingType = Nullable.GetUnderlyingType(targetType);
        Type effectiveType = underlyingType ?? targetType;
        DataReaderMappingValue? providerValue = value as DataReaderMappingValue;
        if (providerValue is not null) value = providerValue.Original;

        if (value is null || ReferenceEquals(value, DBNull.Value)) {
            if (underlyingType is null && targetType.IsValueType) {
                error = $"Cannot assign null to non-nullable type {targetType.Name}.";
                return false;
            }
            return true;
        }
        if (typeConverter is not null) {
            try {
                (bool handled, object? converted) = typeConverter(value, effectiveType, culture);
                if (handled) {
                    result = converted;
                    return true;
                }
            } catch (Exception ex) {
                error = errorValuePolicy == DataMappingErrorValuePolicy.Redact
                    ? $"Custom converter failed for {effectiveType.Name}."
                    : ex.Message;
                return false;
            }
        }
        if (providerValue is not null && DataReaderMappingValue.IsNumeric(effectiveType)) value = providerValue.Numeric;
        if (providerValue is not null && effectiveType == typeof(TimeSpan)) {
            if (DataReaderMappingValue.TryGetDuration(providerValue.Numeric, out TimeSpan duration)) {
                result = duration;
                return true;
            }

            error = errorValuePolicy == DataMappingErrorValuePolicy.Redact
                ? "Value cannot be converted to TimeSpan."
                : $"The serial {providerValue.Numeric.ToString("R", CultureInfo.InvariantCulture)} is outside the range of TimeSpan.";
            return false;
        }
        if (effectiveType == typeof(DateTimeOffset) && value is DateTime offsetDateTime) {
            // A date without an offset takes the local offset for that date, as DateTimeOffset(DateTime) does.
            try {
                result = new DateTimeOffset(offsetDateTime);
                return true;
            } catch (ArgumentOutOfRangeException ex) {
                error = errorValuePolicy == DataMappingErrorValuePolicy.Redact
                    ? "Value cannot be converted to DateTimeOffset."
                    : ex.Message;
                return false;
            }
        }
        if (effectiveType.IsInstanceOfType(value)) {
            result = value;
            return true;
        }
        if (value is string text) {
            return TryConvertFromString(text, effectiveType, culture, dateTimeFormats, errorValuePolicy, out result, out error);
        }
#if NET6_0_OR_GREATER
        if (effectiveType == typeof(DateOnly) && value is DateTime dateTime) {
            result = DateOnly.FromDateTime(dateTime);
            return true;
        }
        if (effectiveType == typeof(TimeOnly) && value is DateTime timeDateTime) {
            result = TimeOnly.FromDateTime(timeDateTime);
            return true;
        }
        if (effectiveType == typeof(TimeOnly) && value is TimeSpan timeSpan &&
            timeSpan >= TimeSpan.Zero && timeSpan < TimeSpan.FromDays(1)) {
            result = TimeOnly.FromTimeSpan(timeSpan);
            return true;
        }
        if (effectiveType == typeof(DateTime) && value is DateOnly dateOnly) {
            result = dateOnly.ToDateTime(TimeOnly.MinValue);
            return true;
        }
#endif
        try {
            result = OfficeDecimalConversion.ChangeType(value, effectiveType, culture);
            return true;
        } catch (Exception ex) {
            error = errorValuePolicy == DataMappingErrorValuePolicy.Redact
                ? $"Value cannot be converted to {effectiveType.Name}."
                : ex.Message;
            return false;
        }
    }

    /// <summary>Whether the text starts with an ISO 8601 date, yyyy-MM-dd.</summary>
    internal static bool IsIsoDate(string text) =>
        text.Length >= 10 && text[4] == '-' && text[7] == '-' &&
        char.IsDigit(text[0]) && char.IsDigit(text[3]) && char.IsDigit(text[5]) && char.IsDigit(text[9]);

    private static bool IsDate(Type type) => type == typeof(DateTime) || type == typeof(DateTimeOffset)
#if NET6_0_OR_GREATER
        || type == typeof(DateOnly)
#endif
        ;

    private static bool NoFormatMatches(string text, Type targetType, DataMappingErrorValuePolicy errorValuePolicy, out string? error) {
        error = errorValuePolicy == DataMappingErrorValuePolicy.Redact
            ? $"Value cannot be converted to {targetType.Name}."
            : $"Value '{text}' cannot be converted to {targetType.Name}: it matches none of the listed date/time formats.";
        return false;
    }

    private static bool TryConvertFromString(
        string text,
        Type targetType,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        DataMappingErrorValuePolicy errorValuePolicy,
        out object? result,
        out string? error) {
        error = null;
        result = null;
        try {
            if (targetType == typeof(string)) result = text;
            else if (targetType == typeof(int) && int.TryParse(text, NumberStyles.Any, culture, out int intValue)) result = intValue;
            else if (targetType == typeof(long) && long.TryParse(text, NumberStyles.Any, culture, out long longValue)) result = longValue;
            else if (targetType == typeof(short) && short.TryParse(text, NumberStyles.Any, culture, out short shortValue)) result = shortValue;
            else if (targetType == typeof(byte) && byte.TryParse(text, NumberStyles.Any, culture, out byte byteValue)) result = byteValue;
            else if (targetType == typeof(bool) && bool.TryParse(text, out bool boolValue)) result = boolValue;
            else if (targetType == typeof(bool) && text == "0") result = false;
            else if (targetType == typeof(bool) && text == "1") result = true;
            else if (targetType == typeof(double) && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Any, culture, out double doubleValue)) result = doubleValue;
            else if (targetType == typeof(decimal) && decimal.TryParse(text, NumberStyles.Any, culture, out decimal decimalValue)) result = decimalValue;
            else if (targetType == typeof(float) && OfficeIMO.Core.Internal.OfficeRoundTripText.TryParse(text, NumberStyles.Any, culture, out float floatValue)) result = floatValue;
            else if (targetType == typeof(DateTime) && dateTimeFormats is { Count: > 0 } &&
                     DateTime.TryParseExact(text, DateTimeFormatList.ToArray(dateTimeFormats), culture, DateTimeStyles.RoundtripKind, out DateTime formattedDateTime)) result = formattedDateTime;
            else if (targetType == typeof(DateTimeOffset) && dateTimeFormats is { Count: > 0 } &&
                     DateTimeOffset.TryParseExact(text, DateTimeFormatList.ToArray(dateTimeFormats), culture, DateTimeStyles.None, out DateTimeOffset formattedOffset)) result = formattedOffset;
#if NET6_0_OR_GREATER
            else if (targetType == typeof(DateOnly) && dateTimeFormats is { Count: > 0 } &&
                     DateOnly.TryParseExact(text, DateTimeFormatList.ToArray(dateTimeFormats), culture, DateTimeStyles.None, out DateOnly formattedDateOnly)) result = formattedDateOnly;
#endif
            else if (!DateTimeFormatList.AllowsOther(dateTimeFormats) && IsDate(targetType)) return NoFormatMatches(text, targetType, errorValuePolicy, out error);
            // ISO 8601 text is Gregorian whatever the culture's calendar, as the CSV writers emit it.
            else if (targetType == typeof(DateTime) && IsIsoDate(text) &&
                     DateTime.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.RoundtripKind, out DateTime isoDateTime)) result = isoDateTime;
            else if (targetType == typeof(DateTime)) result = DateTime.Parse(text, culture, DateTimeStyles.RoundtripKind);
            else if (targetType == typeof(DateTimeOffset) && IsIsoDate(text) &&
                     DateTimeOffset.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateTimeOffset isoOffset)) result = isoOffset;
            else if (targetType == typeof(DateTimeOffset)) result = DateTimeOffset.Parse(text, culture, DateTimeStyles.None);
            else if (targetType == typeof(TimeSpan) && TimeSpan.TryParseExact(text, "c", CultureInfo.InvariantCulture, out TimeSpan invariantTimeSpan)) result = invariantTimeSpan;
            else if (targetType == typeof(TimeSpan)) result = TimeSpan.Parse(text, culture);
            else if (targetType == typeof(byte[])) result = OfficeBase64.FromBase64String(text);
#if NET6_0_OR_GREATER
            else if (targetType == typeof(DateOnly) && IsIsoDate(text) &&
                     DateOnly.TryParse(text, CultureInfo.InvariantCulture, DateTimeStyles.None, out DateOnly isoDate)) result = isoDate;
            else if (targetType == typeof(DateOnly)) result = DateOnly.Parse(text, culture, DateTimeStyles.None);
            else if (targetType == typeof(TimeOnly) && dateTimeFormats is { Count: > 0 } &&
                     TimeOnly.TryParseExact(text, DateTimeFormatList.ToArray(dateTimeFormats), culture, DateTimeStyles.None, out TimeOnly formattedTimeOnly)) result = formattedTimeOnly;
            else if (targetType == typeof(TimeOnly) && !DateTimeFormatList.AllowsOtherTime(dateTimeFormats)) return NoFormatMatches(text, targetType, errorValuePolicy, out error);
            else if (targetType == typeof(TimeOnly)) result = TimeOnly.Parse(text, culture, DateTimeStyles.None);
#endif
            else if (targetType == typeof(Guid) && Guid.TryParse(text, out Guid guidValue)) result = guidValue;
            else if (targetType.IsEnum) result = Enum.Parse(targetType, text, ignoreCase: true);
            else result = Convert.ChangeType(text, targetType, culture);
            return true;
        } catch (Exception ex) {
            error = errorValuePolicy == DataMappingErrorValuePolicy.Redact
                ? $"Value cannot be converted to {targetType.Name}."
                : $"Value '{text}' cannot be converted to {targetType.Name}: {ex.Message}";
            return false;
        }
    }
}
