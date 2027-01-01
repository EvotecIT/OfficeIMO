#if NET8_0_OR_GREATER
using System.Buffers;
using System.Globalization;
using System.Runtime.CompilerServices;
using System.Runtime.ExceptionServices;
using OfficeIMO.Data;

namespace OfficeIMO.Csv;

/// <summary>Creates one result from a transient, span-backed CSV record.</summary>
/// <remarks>
/// The callback can run concurrently. The record and spans obtained from it are valid only for the
/// duration of the callback and must not be retained.
/// </remarks>
public delegate T CsvRecordFactory<T>(CsvRecord record);

/// <summary>Builds a record factory after the CSV header has been resolved.</summary>
public delegate CsvRecordFactory<T> CsvRecordFactoryBuilder<T>(CsvRecordHeader header);

/// <summary>Resolved CSV header metadata for a transient-record projection.</summary>
public sealed class CsvRecordHeader
{
    private readonly string[] _names;
    private readonly Dictionary<string, int> _ordinals;

    internal CsvRecordHeader(CsvDataReader reader)
    {
        _names = new string[reader.FieldCount];
        _ordinals = new Dictionary<string, int>(reader.FieldCount, StringComparer.OrdinalIgnoreCase);
        for (int ordinal = 0; ordinal < _names.Length; ordinal++)
        {
            string name = reader.GetName(ordinal);
            _names[ordinal] = name;
            if (!_ordinals.ContainsKey(name))
            {
                _ordinals.Add(name, ordinal);
            }
        }
    }

    /// <summary>Gets the number of columns.</summary>
    public int Count => _names.Length;

    /// <summary>Gets a column name by ordinal.</summary>
    public string this[int ordinal] => _names[ordinal];

    /// <summary>Returns the ordinal for a column name.</summary>
    public int GetOrdinal(string name)
    {
        ArgumentNullException.ThrowIfNull(name);

        return _ordinals.TryGetValue(name, out int ordinal)
            ? ordinal
            : throw new IndexOutOfRangeException($"Column '{name}' was not found.");
    }

    /// <summary>Attempts to find a column ordinal by name.</summary>
    public bool TryGetOrdinal(string name, out int ordinal)
    {
        if (name is null)
        {
            ordinal = -1;
            return false;
        }

        return _ordinals.TryGetValue(name, out ordinal);
    }
}

/// <summary>A transient, span-backed CSV record passed to a projection callback.</summary>
/// <remarks>
/// GetString and GetSpan retain original source text, including a configured null marker.
/// Check IsNull and IsMissing before non-nullable primitive access. Primitive parsing rejects
/// null fields with InvalidCastException; configured schema conversion and defaults retain
/// the canonical reader behavior.
/// </remarks>
public readonly ref struct CsvRecord
{
    private readonly CsvParser.CsvTextDataReaderBatch? _batch;
    private readonly CsvRecordTextBatch? _detachedBatch;
    private readonly CsvParser.CsvTextDataReaderRowSource? _source;
    private readonly CsvDataReader? _reader;

    internal CsvRecord(CsvParser.CsvTextDataReaderBatch batch)
    {
        _batch = batch;
        _detachedBatch = null;
        _source = null;
        _reader = null;
    }

    internal CsvRecord(CsvParser.CsvTextDataReaderRowSource source)
    {
        _batch = null;
        _detachedBatch = null;
        _source = source;
        _reader = null;
    }

    internal CsvRecord(CsvDataReader reader)
    {
        _batch = null;
        _detachedBatch = null;
        _source = null;
        _reader = reader;
    }

    internal CsvRecord(CsvRecordTextBatch batch)
    {
        _batch = null;
        _detachedBatch = batch;
        _source = null;
        _reader = null;
    }

    private CultureInfo RecordCulture => _batch?.Culture ?? _detachedBatch?.Culture ?? _source!.Options.Culture;
    private IReadOnlyList<string>? RecordDateTimeFormats => _batch is not null ? _batch.DateTimeFormats
        : _detachedBatch is not null ? _detachedBatch.DateTimeFormats : _source!.Options.EffectiveDateTimeFormats;

    /// <summary>Gets the number of resolved fields, including configured static columns.</summary>
    public int FieldCount => _batch?.SourceColumnCount ?? _detachedBatch?.FieldCount ?? _source?.SourceColumnCount ?? _reader!.FieldCount;

    /// <summary>Gets a transient unescaped field span.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public ReadOnlySpan<char> GetSpan(int ordinal) => _batch is not null
        ? _batch.GetSpan(ordinal)
        : _detachedBatch is not null ? _detachedBatch.GetSpan(ordinal)
        : _source is not null
            ? _source.GetSpan(ordinal)
            : _reader!.GetCurrentSourceSpan(ordinal);

    /// <summary>Materializes a field as a string.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public string GetString(int ordinal) => _batch is not null
        ? _batch.MaterializeString(ordinal)
        : _detachedBatch is not null ? _detachedBatch.GetString(ordinal)
        : _source is not null
            ? _source.GetString(ordinal)
            : _reader!.GetCurrentSourceString(ordinal);

    /// <summary>Returns whether the source row omitted the field at the specified ordinal.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public bool IsMissing(int ordinal) => _batch is not null
        ? _batch.IsMissing(ordinal)
        : _detachedBatch is not null ? _detachedBatch.IsMissing(ordinal)
        : _source is not null
            ? _source.IsMissing(ordinal)
            : _reader!.IsCurrentFieldMissing(ordinal);

    /// <summary>Returns whether a present field is null under the current reader contract.</summary>
    /// <remarks>
    /// Without a schema, this identifies the configured CSV null marker. Schema converters and
    /// defaults follow the canonical reader's IsDBNull result. A missing field returns false;
    /// use <see cref="IsMissing"/> to distinguish it.
    /// </remarks>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public bool IsNull(int ordinal) => !IsMissing(ordinal) && (_batch is not null
        ? _batch.IsConfiguredNull(ordinal)
        : _detachedBatch is not null ? _detachedBatch.IsConfiguredNull(ordinal)
        : _source is not null
            ? _source.IsNull(ordinal, _source.Options.NullValue)
            : _reader!.IsDBNull(ordinal));

    /// <summary>Parses a Boolean field, accepting true/false and 0/1.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public bool GetBoolean(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetBoolean(column), static (value, _, _) => value is "0" or "1" ? value is "1" : bool.TryParse(value, out bool result) ? result : null);
        }
        ReadOnlySpan<char> value = GetNonNullSpan(ordinal);
        if (bool.TryParse(value, out bool result))
        {
            return result;
        }
        if (value.Length == 1 && (value[0] == '0' || value[0] == '1'))
        {
            return value[0] == '1';
        }
        throw CreateFormatException(ordinal, "Boolean");
    }

    /// <summary>Parses a 32-bit integer field using the reader culture.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public int GetInt32(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetInt32(column), static (value, culture, _) => CsvDataProjectionConverter.TryParseInt32(value, culture, out int result) ? result : null);
        }
        ReadOnlySpan<char> value = GetNonNullSpan(ordinal);
        CultureInfo culture = RecordCulture;
        if (CsvDataProjectionConverter.TryParseInt32(value, culture, out int result))
        {
            return result;
        }
        throw CreateFormatException(ordinal, "Int32");
    }

    /// <summary>Parses a 64-bit integer field using the reader culture.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public long GetInt64(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetInt64(column), static (value, culture, _) => CsvDataProjectionConverter.TryParseInt64(value, culture, out long result) ? result : null);
        }
        CultureInfo culture = RecordCulture;
        if (CsvDataProjectionConverter.TryParseInt64(GetNonNullSpan(ordinal), culture, out long result))
        {
            return result;
        }
        throw CreateFormatException(ordinal, "Int64");
    }

    /// <summary>Parses a decimal field using the reader culture.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public decimal GetDecimal(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetDecimal(column), static (value, culture, _) => CsvDataProjectionConverter.TryParseDecimal(value, culture, out decimal result) ? result : null);
        }
        ReadOnlySpan<char> value = GetNonNullSpan(ordinal);
        CultureInfo culture = RecordCulture;
        if (CsvDataProjectionConverter.TryParseDecimal(value, culture, out decimal result))
        {
            return result;
        }
        throw CreateFormatException(ordinal, "Decimal");
    }

    /// <summary>Parses a double-precision number using the reader culture.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public double GetDouble(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetDouble(column), static (value, culture, _) => CsvDataProjectionConverter.TryParseDouble(value, culture, out double result) ? result : null);
        }
        CultureInfo culture = RecordCulture;
        if (CsvDataProjectionConverter.TryParseDouble(GetNonNullSpan(ordinal), culture, out double result))
        {
            return result;
        }
        throw CreateFormatException(ordinal, "Double");
    }

    /// <summary>Parses a DateTime field using configured CSV formats and round-trip semantics.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public DateTime GetDateTime(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetDateTime(column), static (value, culture, formats) => CsvDataProjectionConverter.TryParseDateTime(value, culture, formats, out DateTime result) ? result : null);
        }
        CultureInfo culture = RecordCulture;
        IReadOnlyList<string>? dateTimeFormats = RecordDateTimeFormats;
        if (CsvDataProjectionConverter.TryParseDateTime(
                GetNonNullSpan(ordinal),
                culture,
                dateTimeFormats,
                out DateTime result))
        {
            return result;
        }
        throw CreateFormatException(ordinal, "DateTime");
    }

    /// <summary>Parses a GUID field.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    public Guid GetGuid(int ordinal)
    {
        if (_reader is not null)
        {
            return GetReaderValue(ordinal, static (reader, column) => reader.GetGuid(column), static (value, _, _) => Guid.TryParse(value, out Guid result) ? result : null);
        }
        if (Guid.TryParse(GetNonNullSpan(ordinal), out Guid result))
        {
            return result;
        }
        throw CreateFormatException(ordinal, "Guid");
    }

    private delegate T? TextParser<T>(ReadOnlySpan<char> value, CultureInfo culture, IReadOnlyList<string>? dateTimeFormats) where T : struct;

    // The reader converts columns with a type of their own; text columns are parsed here like in every other record.
    [MethodImpl(MethodImplOptions.NoInlining)]
    private T GetReaderValue<T>(int ordinal, Func<CsvDataReader, int, T> convert, TextParser<T> parse) where T : struct
    {
        CsvDataReader reader = _reader!;
        if (reader.GetFieldType(ordinal) != typeof(string)) return convert(reader, ordinal);
        if (IsNull(ordinal)) throw new InvalidCastException($"CSV field {ordinal} is null.");
        // A schema converter or default supplies the value of its column, so the source text does not count.
        object value = reader.GetValue(ordinal);
        if (value is T typed) return typed;
        var metadata = (IDataReaderMappingMetadata)reader;
        return parse((value as string ?? reader.GetString(ordinal)).AsSpan(), metadata.MappingCulture, metadata.MappingDateTimeFormats)
            ?? throw CreateFormatException(ordinal, typeof(T).Name);
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private ReadOnlySpan<char> GetNonNullSpan(int ordinal)
    {
        if (IsNull(ordinal)) throw new InvalidCastException($"CSV field {ordinal} is null.");
        return GetSpan(ordinal);
    }

    private FormatException CreateFormatException(int ordinal, string destinationType) =>
        new($"CSV field {ordinal} with value '{GetString(ordinal)}' cannot be converted to {destinationType}.");
}

public sealed partial class CsvDocument
{
    /// <summary>
    /// Reads decoded CSV text and projects records through bounded workers while preserving source order.
    /// </summary>
    /// <remarks>
    /// Headers ordinals are resolved once by <paramref name="factoryBuilder"/>. The returned factory can
    /// run concurrently and must not mutate shared state. Eligible text is supplied as span-backed record
    /// batches by a vectorized producer on x64 and ARM64 and by the scalar producer elsewhere.
    /// Unsupported records continue correctly on the calling thread. Enumeration owns and disposes the
    /// underlying reader.
    /// </remarks>
    /// <typeparam name="T">Result row type.</typeparam>
    /// <param name="text">Decoded CSV text.</param>
    /// <param name="factoryBuilder">Builds the concurrent record factory from resolved headers.</param>
    /// <param name="options">Optional CSV parsing settings.</param>
    /// <param name="parallelOptions">Optional worker and batch settings.</param>
    /// <param name="cancellationToken">Cancels parsing and pending projection work.</param>
    public static IEnumerable<T> ReadTextRowsAsParallel<T>(
        string text,
        CsvRecordFactoryBuilder<T> factoryBuilder,
        CsvLoadOptions? options = null,
        ParallelRowMappingOptions? parallelOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(text);
        ArgumentNullException.ThrowIfNull(factoryBuilder);
        return EnumerateTextRowsAsParallel(
            text,
            factoryBuilder,
            options,
            parallelOptions,
            cancellationToken);
    }

    private static IEnumerable<T> EnumerateTextRowsAsParallel<T>(
        string text,
        CsvRecordFactoryBuilder<T> factoryBuilder,
        CsvLoadOptions? options,
        ParallelRowMappingOptions? parallelOptions,
        CancellationToken cancellationToken)
    {
        if (options?.ParallelProcessing is not null)
        {
            throw new ArgumentException(
                "ReadTextRowsAsParallel uses parallelOptions; CsvLoadOptions.ParallelProcessing must be omitted.",
                nameof(options));
        }

        using var reader = (CsvDataReader)CreateTextReader(text, options);
        CsvRecordFactory<T> factory = factoryBuilder(new CsvRecordHeader(reader))
            ?? throw new InvalidOperationException("The CSV record factory builder returned null.");
        ParallelRowMappingOptions parallel = parallelOptions ?? new ParallelRowMappingOptions();
        int degreeOfParallelism = parallel.GetDegreeOfParallelism();
        int batchSize = parallel.GetBatchSize(CsvParser.GetPreferredTextParallelBatchSize());
        if (degreeOfParallelism == 1)
        {
            bool sequentialRemainderNeeded = false;
            while (true)
            {
                if (!reader.TryReadCsvRecordBatch(batchSize, cancellationToken, out CsvParser.CsvTextDataReaderBatch? batch))
                {
                    sequentialRemainderNeeded = true;
                    break;
                }
                if (batch is null)
                {
                    break;
                }

                using (batch)
                {
                    while (true)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        if (!batch.Read()) break;
                        cancellationToken.ThrowIfCancellationRequested();
                        yield return factory(new CsvRecord(batch));
                    }
                }
            }

            while (sequentialRemainderNeeded)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!reader.Read()) break;
                cancellationToken.ThrowIfCancellationRequested();
                yield return factory(new CsvRecord(reader));
            }
            yield break;
        }

        CsvTextPartitionPlanner? planner = null;
        CsvTextPartition partition = default;
        if (reader.TryPrepareTextPartitioning(cancellationToken, out CsvParser.CsvTextDataReaderRowSource? textSource, out int dataStart) &&
            CanPartitionText(text, dataStart, degreeOfParallelism, batchSize, textSource!.Options))
        {
            planner = new CsvTextPartitionPlanner(text, dataStart, textSource.Options);
            // Text that fits the first partition has nothing to share between workers.
            if (!planner.TryTakeNext(Math.Min(batchSize, SmallestPlannedPartition), cancellationToken, out partition) || planner.IsAtEnd)
                planner = null;
        }
        CancellationToken loadCancellationToken = textSource?.Options.CancellationToken ?? default;

        using var stop = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken);
        // Partitions of half a batch keep the workers busy while finished ones wait to be returned, and hold no more
        // rows in memory. No more than the requested number run at once.
        bool splitsBatches = planner is not null && batchSize >= SmallestPlannedPartition * 2;
        int pendingLimit = splitsBatches ? (int)Math.Min(degreeOfParallelism * 2L, int.MaxValue) : degreeOfParallelism;
        var pending = new Queue<Task<CsvMappedRecordBatch<T>>>();
        bool useSequentialRemainder = false;
        ExceptionDispatchInfo? sourceError = null;
        try
        {
            while (true)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (planner is not null)
                {
                    if (partition.RowCount == 0) break;
                    CsvTextPartition next = partition;
                    pending.Enqueue(Task.Factory.StartNew(
                        () => MapTextPartition(text, textSource!.Options, textSource.SourceColumnCount, next, factory, stop.Token),
                        CancellationToken.None,
                        TaskCreationOptions.DenyChildAttach,
                        TaskScheduler.Default));
                    while (pending.Count >= pendingLimit || CountRunning(pending) >= degreeOfParallelism)
                    {
                        foreach (T row in AwaitRecordBatch(pending, stop, cancellationToken, loadCancellationToken)) yield return row;
                    }

                    int rowCount = splitsBatches
                        ? planner.GetBalancedRowCount(degreeOfParallelism, SmallestPlannedPartition, batchSize / 2)
                        : Math.Min(batchSize, SmallestPlannedPartition);
                    if (!planner.TryTakeNext(rowCount, cancellationToken, out partition))
                    {
                        // The ordinary parser reads the rest, with the row numbers it would have reached itself.
                        textSource!.SkipPlannedRecords(planner.Position, planner.PlannedRows);
                        planner = null;
                        pendingLimit = degreeOfParallelism;
                    }
                    continue;
                }

                CsvParser.CsvTextDataReaderBatch? batch;
                try
                {
                    if (!reader.TryReadCsvRecordBatch(batchSize, cancellationToken, out batch))
                    {
                        useSequentialRemainder = true;
                        break;
                    }
                }
                catch (Exception exception) when (!cancellationToken.IsCancellationRequested)
                {
                    sourceError = ExceptionDispatchInfo.Capture(exception);
                    break;
                }
                if (batch is null) break;

                pending.Enqueue(Task.Factory.StartNew(
                    () => MapRecordBatch(batch, factory, stop.Token),
                    CancellationToken.None,
                    TaskCreationOptions.DenyChildAttach,
                    TaskScheduler.Default));

                while (pending.Count >= pendingLimit || CountRunning(pending) >= degreeOfParallelism)
                {
                    foreach (T row in AwaitRecordBatch(pending, stop, cancellationToken, loadCancellationToken)) yield return row;
                }
            }

            while (pending.Count > 0)
            {
                foreach (T row in AwaitRecordBatch(pending, stop, cancellationToken, loadCancellationToken)) yield return row;
            }

            if (useSequentialRemainder)
            {
                while (true)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (!reader.Read()) break;
                    cancellationToken.ThrowIfCancellationRequested();
                    yield return factory(new CsvRecord(reader));
                }
            }
            sourceError?.Throw();
        }
        finally
        {
            stop.Cancel();
            while (pending.Count > 0)
            {
                Task<CsvMappedRecordBatch<T>> task = pending.Dequeue();
                try
                {
                    task.GetAwaiter().GetResult().Return();
                }
                catch
                {
                    // Observe remaining canceled or faulted work after ordered propagation.
                }
            }
        }
    }

    private static int CountRunning<T>(Queue<Task<CsvMappedRecordBatch<T>>> pending)
    {
        int running = 0;
        foreach (Task<CsvMappedRecordBatch<T>> task in pending)
        {
            if (!task.IsCompleted) running++;
        }
        return running;
    }

    private static IEnumerable<T> AwaitRecordBatch<T>(
        Queue<Task<CsvMappedRecordBatch<T>>> pending,
        CancellationTokenSource stop,
        CancellationToken cancellationToken,
        CancellationToken loadCancellationToken)
    {
        Task<CsvMappedRecordBatch<T>> task = pending.Dequeue();
        CsvMappedRecordBatch<T> batch;
        try
        {
            batch = task.GetAwaiter().GetResult();
        }
        catch (Exception exception)
        {
            stop.Cancel();
            // Report the caller's own token instead of the linked one that stops the workers.
            if (exception is OperationCanceledException)
                ThrowIfParallelReadCancellationRequested(cancellationToken, loadCancellationToken);
            throw;
        }

        bool canCancel = cancellationToken.CanBeCanceled || loadCancellationToken.CanBeCanceled;
        try
        {
            for (int index = 0; index < batch.Count; index++)
            {
                if (canCancel) ThrowIfParallelReadCancellationRequested(cancellationToken, loadCancellationToken);
                yield return batch.Rows[index];
            }
        }
        finally
        {
            batch.Return();
        }
    }

    private static CsvMappedRecordBatch<T> MapRecordBatch<T>(
        CsvParser.CsvTextDataReaderBatch batch,
        CsvRecordFactory<T> factory,
        CancellationToken cancellationToken)
    {
        T[] rows = ArrayPool<T>.Shared.Rent(batch.RowCount);
        using (batch)
        {
            try
            {
                int index = 0;
                while (batch.Read())
                {
                    if ((index & 63) == 0)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                    }
                    rows[index++] = factory(new CsvRecord(batch));
                }
                cancellationToken.ThrowIfCancellationRequested();
                return new CsvMappedRecordBatch<T>(rows, index);
            }
            catch
            {
                ArrayPool<T>.Shared.Return(
                    rows,
                    clearArray: RuntimeHelpers.IsReferenceOrContainsReferences<T>());
                throw;
            }
        }
    }

    private readonly struct CsvMappedRecordBatch<T>
    {
        internal CsvMappedRecordBatch(T[] rows, int count)
        {
            Rows = rows;
            Count = count;
        }

        internal T[] Rows { get; }

        internal int Count { get; }

        internal void Return() => ArrayPool<T>.Shared.Return(
            Rows,
            clearArray: RuntimeHelpers.IsReferenceOrContainsReferences<T>());
    }

}
#endif
