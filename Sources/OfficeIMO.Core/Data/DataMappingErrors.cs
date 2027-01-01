using System.Collections;
using System.Data.Common;
using System.Globalization;

namespace OfficeIMO.Data;

/// <summary>Describes a cell that could not be converted while rows were read into objects.</summary>
public sealed class DataMappingError {
    internal DataMappingError(long rowNumber, string? columnName, object? value, string message) {
        RowNumber = rowNumber;
        ColumnName = columnName;
        Value = value;
        Message = message;
    }

    /// <summary>
    /// Gets the data row, counted from 1 at the first row that was mapped. The header row is not counted; blank rows are.
    /// </summary>
    public long RowNumber { get; }

    /// <summary>Gets the source column name, or null when the model's constructor rejected the whole row.</summary>
    public string? ColumnName { get; }

    /// <summary>
    /// Gets the value or text that failed. It is null for a missing value and with <see cref="DataMappingErrorValuePolicy.Redact"/>.
    /// Only the first 1,024 characters of longer text are kept.
    /// </summary>
    public object? Value { get; }

    /// <summary>Gets why the cell could not be converted.</summary>
    public string Message { get; }
}

/// <summary>
/// Collects the cells that could not be converted while rows are read into objects. Set it as <c>MappingErrors</c> on the
/// reader options: rows with such a cell are then left out, and every bad cell in them is added here as the rows are read.
/// </summary>
/// <remarks>
/// Cells are added while the rows are enumerated, so the collection is complete once the enumeration has ended. It is not
/// synchronized; use one collection for each read. Rows are mapped one after another while errors are collected, also by
/// the parallel methods. Rows built by a caller's own factory are not covered.
/// </remarks>
public sealed class DataMappingErrorCollection : IReadOnlyList<DataMappingError> {
    private readonly List<DataMappingError> _errors = new();
    private readonly int _maximumCount;

    /// <summary>Creates a collection that keeps the first errors and only counts the rest.</summary>
    /// <param name="maximumCount">Number of errors kept. Default: 1,000.</param>
    public DataMappingErrorCollection(int maximumCount = 1_000) {
        if (maximumCount < 0) throw new ArgumentOutOfRangeException(nameof(maximumCount), "The number of errors kept cannot be negative.");
        _maximumCount = maximumCount;
    }

    /// <summary>Gets the number of errors kept.</summary>
    public int Count => _errors.Count;

    /// <summary>Gets the number of errors found, including those no longer kept.</summary>
    public long TotalCount { get; private set; }

    /// <inheritdoc />
    public DataMappingError this[int index] => _errors[index];

    /// <inheritdoc />
    public IEnumerator<DataMappingError> GetEnumerator() => _errors.GetEnumerator();

    IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

    internal void Add(long rowNumber, string? columnName, object? value, string? message) {
        TotalCount++;
        if (_errors.Count < _maximumCount) {
            _errors.Add(new DataMappingError(rowNumber, columnName, value is string text ? Shorten(text) : value,
                Shorten(message ?? "The value cannot be converted.")));
        }
    }

    // Kept errors would otherwise hold on to fields of any length.
    private static string Shorten(string text) => text.Length <= 1_024 ? text : text.Substring(0, 1_024);
}

/// <summary>Supplies the caller's error collection and the stored value of a cell.</summary>
internal interface IDataReaderMappingErrorSource {
    DataMappingErrorCollection? MappingErrors { get; }

    /// <summary>Gets the stored value of a cell in the current row, without converting it.</summary>
    object? GetStoredValue(int ordinal);
}

/// <summary>Finds the bad cells of rows that failed to map. One instance serves one enumeration.</summary>
internal sealed class RowMappingErrorCollector {
    private readonly DataMappingErrorCollection _errors;
    private readonly IDataReaderMappingErrorSource _source;
    private readonly DbDataReader _reader;
    private readonly string[] _headers;
    private readonly bool _redact;

    private RowMappingErrorCollector(DataMappingErrorCollection errors, IDataReaderMappingErrorSource source,
        DbDataReader reader, string[] headers, DataMappingErrorValuePolicy errorValuePolicy) {
        _errors = errors;
        _source = source;
        _reader = reader;
        _headers = headers;
        _redact = errorValuePolicy == DataMappingErrorValuePolicy.Redact;
    }

    internal long RowNumber { get; private set; }

    /// <summary>Moves on to the row just read. Rows left out reach no caller that could check for cancellation.</summary>
    internal void NextRow(CancellationToken cancellationToken) {
        cancellationToken.ThrowIfCancellationRequested();
        RowNumber++;
    }

    internal static bool IsRequested(DbDataReader reader) =>
        reader is IDataReaderMappingErrorSource { MappingErrors: not null };

    internal static RowMappingErrorCollector? Create(
        DbDataReader reader, string[] headers, DataMappingErrorValuePolicy errorValuePolicy) =>
        reader is IDataReaderMappingErrorSource { MappingErrors: { } errors } source
            ? new RowMappingErrorCollector(errors, source, reader, headers, errorValuePolicy)
            : null;

    /// <summary>Whether a failure can come from a cell; a reader may refuse a typed column's text with a format error.</summary>
    internal static bool IsCellFailure(Exception exception) => exception is DataMappingException or FormatException;

    internal delegate bool CellConversion(object? value, out string? error);

    /// <summary>Adds the cell when it cannot be read or converted.</summary>
    internal bool AddIfBad(int ordinal, Type targetType, CellConversion convert) {
        string? error;
        try {
            object? value = DataReaderMappingValue.Read(_reader, ordinal, targetType);
            if (convert(ReferenceEquals(value, DBNull.Value) ? null : value, out error)) return false;
        } catch (FormatException exception) {
            error = exception.Message;
        }
        object? stored = _redact ? null : _source.GetStoredValue(ordinal);
        _errors.Add(RowNumber, _headers[ordinal], ReferenceEquals(stored, DBNull.Value) ? null : stored, error);
        return true;
    }

    /// <summary>Adds a row whose cells all convert but whose model refused them. Other failures belong to the caller's code.</summary>
    internal bool AddRejectedRow(Exception exception) {
        if (exception is not DataMappingException) return false;
        _errors.Add(RowNumber, null, null, exception.Message);
        return true;
    }
}
