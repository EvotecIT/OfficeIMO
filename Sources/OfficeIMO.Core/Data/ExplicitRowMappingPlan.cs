using System.Data.Common;
using System.Globalization;

namespace OfficeIMO.Data;

internal sealed class ExplicitRowMappingPlan<T> where T : new() {
    private readonly MappingBinding[] _bindings;

    private ExplicitRowMappingPlan(MappingBinding[] bindings) {
        _bindings = bindings;
    }

    internal bool IsEmpty => _bindings.Length == 0;

    internal void CaptureReaderValues(DbDataReader reader, object?[] values) {
        foreach (MappingBinding binding in _bindings) {
            if (binding.ColumnIndex < 0) continue;
            if (values[binding.ColumnIndex] is not DataReaderMappingValue) {
                values[binding.ColumnIndex] = DataReaderMappingValue.Read(reader, binding.ColumnIndex, binding.Entry.ValueType);
            }
        }
    }

    internal static ExplicitRowMappingPlan<T> Create(
        IReadOnlyList<string> headers,
        Action<RowMapper<T>> configure) {
        var mapper = new RowMapper<T>();
        configure(mapper);
        MappingBinding[] bindings = mapper.Entries
            .Select(entry => new MappingBinding(FindColumn(headers, entry.ColumnNames, entry.Optional), entry))
            .ToArray();
        return new ExplicitRowMappingPlan<T>(bindings);
    }

    internal T MapRow(
        Func<int, object?> getValue,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include) {
        T instance = new T();
        foreach (MappingBinding binding in _bindings) {
            if (binding.ColumnIndex < 0) continue;
            instance = binding.Entry.Apply(
                instance,
                getValue(binding.ColumnIndex),
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy);
        }
        return instance;
    }

    internal T MapValues(
        object?[] values,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include) {
        T instance = new T();
        foreach (MappingBinding binding in _bindings) {
            if (binding.ColumnIndex < 0) continue;
            instance = binding.Entry.Apply(
                instance,
                values[binding.ColumnIndex],
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy);
        }
        return instance;
    }

    internal T MapReaderRow(
        DbDataReader reader,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter = null,
        DataMappingErrorValuePolicy errorValuePolicy = DataMappingErrorValuePolicy.Include) {
        T instance = new T();
        foreach (MappingBinding binding in _bindings) {
            if (binding.ColumnIndex < 0) continue;
            instance = binding.Entry.ApplyReader(
                instance,
                reader,
                binding.ColumnIndex,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy);
        }
        return instance;
    }

    /// <summary>Maps the current row. With a collector, a row with a bad cell adds its bad cells and returns false.</summary>
    internal bool TryMapReaderRow(
        DbDataReader reader,
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        RowMappingErrorCollector? errors,
        out T row) {
        if (errors is null) {
            row = MapReaderRow(reader, culture, dateTimeFormats, typeConverter, errorValuePolicy);
            return true;
        }
        try {
            row = MapReaderRow(reader, culture, dateTimeFormats, typeConverter, errorValuePolicy);
            return true;
        } catch (Exception exception) when (RowMappingErrorCollector.IsCellFailure(exception)) {
            // Without a bad cell the failure came from the caller's assignment.
            if (!AddBadCells(culture, dateTimeFormats, typeConverter, errorValuePolicy, errors)) throw;
            row = default!;
            return false;
        }
    }

    private bool AddBadCells(
        CultureInfo culture,
        IReadOnlyList<string>? dateTimeFormats,
        Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
        DataMappingErrorValuePolicy errorValuePolicy,
        RowMappingErrorCollector errors) {
        bool found = false;
        foreach (MappingBinding binding in _bindings) {
            if (binding.ColumnIndex < 0) continue;
            found |= errors.AddIfBad(binding.ColumnIndex, binding.Entry.ValueType, (object? value, out string? error) =>
                binding.Entry.CanConvert(value, culture, dateTimeFormats, typeConverter, errorValuePolicy, out error));
        }
        return found;
    }

    private static int FindColumn(IReadOnlyList<string> headers, IReadOnlyList<string> columnNames, bool optional) {
        for (int nameIndex = 0; nameIndex < columnNames.Count; nameIndex++) {
            int found = -1;
            for (int headerIndex = 0; headerIndex < headers.Count; headerIndex++) {
                if (!string.Equals(
                        headers[headerIndex],
                        columnNames[nameIndex],
                        StringComparison.OrdinalIgnoreCase)) {
                    continue;
                }

                if (found >= 0) {
                    throw new DataMappingException(
                        $"Column name '{columnNames[nameIndex]}' matches multiple source columns.");
                }
                found = headerIndex;
            }

            if (found >= 0) return found;
        }

        if (optional) return -1;
        throw new DataMappingException(
            $"None of the columns '{string.Join("', '", columnNames)}' were found.");
    }

    private readonly struct MappingBinding {
        internal MappingBinding(int columnIndex, IRowMappingEntry<T> entry) {
            ColumnIndex = columnIndex;
            Entry = entry;
        }

        internal int ColumnIndex { get; }
        internal IRowMappingEntry<T> Entry { get; }
    }
}
