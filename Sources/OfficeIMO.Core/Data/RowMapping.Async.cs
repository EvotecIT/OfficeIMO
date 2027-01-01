#if NET8_0_OR_GREATER
using System.Data;
using System.Data.Common;
using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.CompilerServices;

namespace OfficeIMO.Data;

/// <summary>Asynchronous typed row projections for forward-only data readers.</summary>
public static class DataReaderAsyncMappingExtensions {
    /// <summary>
    /// Asynchronously projects remaining rows by matching column names to public properties and their constructor parameters.
    /// The caller retains ownership of the reader.
    /// </summary>
    public static IAsyncEnumerable<T> RowsAsAsync<
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicConstructors)] T>(
        this DbDataReader reader,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reader);
        return EnumerateAutomatic<T>(reader, cancellationToken);
    }

    /// <summary>
    /// Asynchronously projects remaining rows using explicit, AOT-safe column assignments.
    /// The caller retains ownership of the reader.
    /// </summary>
    public static IAsyncEnumerable<T> RowsAsAsync<T>(
        this DbDataReader reader,
        Action<RowMapper<T>> configure,
        CancellationToken cancellationToken = default) where T : new() {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(configure);
        return EnumerateExplicit(reader, configure, cancellationToken);
    }

    /// <summary>
    /// Asynchronously projects remaining rows with a caller-supplied factory.
    /// The caller retains ownership of the reader.
    /// </summary>
    public static IAsyncEnumerable<T> RowsAsAsync<T>(
        this DbDataReader reader,
        Func<IDataRecord, T> factory,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(reader);
        ArgumentNullException.ThrowIfNull(factory);
        return EnumerateFactory(reader, factory, cancellationToken);
    }

    private static async IAsyncEnumerable<T> EnumerateAutomatic<
        [DynamicallyAccessedMembers(DynamicallyAccessedMemberTypes.PublicProperties | DynamicallyAccessedMemberTypes.PublicConstructors)] T>(
        DbDataReader reader,
        [EnumeratorCancellation] CancellationToken cancellationToken) {
        if (reader.FieldCount == 0) yield break;

        DataReaderMappingExtensions.GetConversionOptions(
            reader,
            out CultureInfo culture,
            out IReadOnlyList<string>? dateTimeFormats,
            out Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            out bool requireAllColumnsMapped,
            out DataMappingErrorValuePolicy errorValuePolicy);
        string[] headers = DataReaderMappingExtensions.GetHeaders(reader);
        AutomaticRowMappingPlan<T> plan = AutomaticRowMappingPlan<T>.Create(headers, requireAllColumnsMapped);
        RowMappingErrorCollector? errors = RowMappingErrorCollector.Create(reader, headers, errorValuePolicy);
        bool skipEmptyRows = reader is IDataReaderMappedRowFilter { SkipEmptyMappedRows: true };
        while (await reader.ReadAsync(cancellationToken).ConfigureAwait(false)) {
            if (errors is not null) errors.RowNumber++;
            if (skipEmptyRows && !plan.HasMappedValue(reader)) continue;
            bool isMapped = plan.TryMapReaderRow(
                reader,
                plan.Qualify(reader, typeConverter),
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy,
                errors,
                out T row);
            cancellationToken.ThrowIfCancellationRequested();
            if (isMapped) yield return row;
        }
    }

    private static async IAsyncEnumerable<T> EnumerateExplicit<T>(
        DbDataReader reader,
        Action<RowMapper<T>> configure,
        [EnumeratorCancellation] CancellationToken cancellationToken) where T : new() {
        if (reader.FieldCount == 0) yield break;

        string[] headers = DataReaderMappingExtensions.GetHeaders(reader);
        ExplicitRowMappingPlan<T> plan = ExplicitRowMappingPlan<T>.Create(headers, configure);
        if (plan.IsEmpty) yield break;
        DataReaderMappingExtensions.GetConversionOptions(
            reader,
            out CultureInfo culture,
            out IReadOnlyList<string>? dateTimeFormats,
            out Func<object, Type, CultureInfo, (bool ok, object? value)>? typeConverter,
            out _,
            out DataMappingErrorValuePolicy errorValuePolicy);
        RowMappingErrorCollector? errors = RowMappingErrorCollector.Create(reader, headers, errorValuePolicy);
        while (await reader.ReadAsync(cancellationToken).ConfigureAwait(false)) {
            if (errors is not null) errors.RowNumber++;
            bool isMapped = plan.TryMapReaderRow(
                reader,
                culture,
                dateTimeFormats,
                typeConverter,
                errorValuePolicy,
                errors,
                out T row);
            cancellationToken.ThrowIfCancellationRequested();
            if (isMapped) yield return row;
        }
    }

    private static async IAsyncEnumerable<T> EnumerateFactory<T>(
        DbDataReader reader,
        Func<IDataRecord, T> factory,
        [EnumeratorCancellation] CancellationToken cancellationToken) {
        if (reader.FieldCount == 0) yield break;
        while (await reader.ReadAsync(cancellationToken).ConfigureAwait(false)) {
            T row = factory(reader);
            cancellationToken.ThrowIfCancellationRequested();
            yield return row;
        }
    }
}
#endif
