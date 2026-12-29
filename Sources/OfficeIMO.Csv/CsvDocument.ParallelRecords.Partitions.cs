#if NET8_0_OR_GREATER
using System.Buffers;
using System.Numerics;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Runtime.Intrinsics;
using System.Runtime.Intrinsics.X86;

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    private const int MaximumPlannedTextPartitions = 16_384;
    private const int SmallestPlannedPartition = 256;

    private static CsvMappedRecordBatch<T> MapTextPartition<T>(
        string text,
        CsvParsingSettings options,
        int sourceColumnCount,
        CsvTextPartition partition,
        CsvRecordFactory<T> factory,
        CancellationToken cancellationToken)
    {
        T[] rows = ArrayPool<T>.Shared.Rent(partition.RowCount);
        int outputIndex = 0;
        using var source = new CsvParser.CsvTextDataReaderRowSource(
            text,
            options,
            recordsToSkip: 0,
            sourceColumnCount,
            partition.Start,
            partition.End);
        try
        {
            bool canCancel = cancellationToken.CanBeCanceled || options.CancellationToken.CanBeCanceled;
            while (source.Read())
            {
                if (canCancel && (outputIndex & 63) == 0)
                {
                    ThrowIfParallelReadCancellationRequested(cancellationToken, options.CancellationToken);
                }
                if ((uint)outputIndex >= (uint)partition.RowCount)
                {
                    throw new InvalidDataException(
                        "Partitioned CSV record counting did not match parser output.");
                }
                rows[outputIndex++] = factory(new CsvRecord(source));
            }

            if (canCancel)
            {
                ThrowIfParallelReadCancellationRequested(cancellationToken, options.CancellationToken);
            }

            if (outputIndex != partition.RowCount)
            {
                throw new InvalidDataException(
                    "Partitioned CSV record counting did not match parser output.");
            }

            return new CsvMappedRecordBatch<T>(rows, outputIndex);
        }
        catch
        {
            ArrayPool<T>.Shared.Return(
                rows,
                clearArray: RuntimeHelpers.IsReferenceOrContainsReferences<T>());
            throw;
        }
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static void ThrowIfParallelReadCancellationRequested(
        CancellationToken cancellationToken,
        CancellationToken loadCancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        loadCancellationToken.ThrowIfCancellationRequested();
    }

    private static bool CanPartitionText(string text, int dataStart, int degreeOfParallelism, int batchSize, CsvParsingSettings options) =>
        dataStart < text.Length &&
        degreeOfParallelism > 1 &&
        batchSize > 0 &&
        !options.TrimWhitespace &&
        !options.SkipCommentRows &&
        options.ProgressCallback is null &&
        !options.CollectParseErrors &&
        options.ParseErrorAction == CsvParseErrorAction.Throw &&
        options.Delimiter is not ('\r' or '\n' or '"') &&
        string.IsNullOrEmpty(options.DelimiterText) &&
        !options.UsesCustomQuoting &&
        !options.DetectDelimiter &&
        options.StaticColumns is null &&
        options.MaxFieldLength is null &&
        options.MaxQuotedFieldLength is null &&
        !options.NormalizeQuotes &&
        !options.DecodesBackslashEscapes &&
        !options.InternStrings;

    /// <summary>Plans the whole text at once, for callers that need balanced rounds.</summary>
    private static bool TryCreateTextPartitions(
        string text,
        int dataStart,
        int degreeOfParallelism,
        int batchSize,
        CsvParsingSettings options,
        CancellationToken cancellationToken,
        out CsvTextPartition[]? partitions)
    {
        partitions = null;
        if (!CanPartitionText(text, dataStart, degreeOfParallelism, batchSize, options)) return false;

        var planner = new CsvTextPartitionPlanner(text, dataStart, options);
        var chunks = new List<CsvTextPartition>(Math.Max(4, (text.Length - dataStart) / 262_144));
        while (true)
        {
            if (!planner.TryTakeNext(Math.Min(batchSize, SmallestPlannedPartition), cancellationToken, out CsvTextPartition chunk)) return false;
            if (chunk.RowCount == 0) break;
            if (chunks.Count >= MaximumPlannedTextPartitions) return false;
            chunks.Add(chunk);
        }
        if (chunks.Count <= 1) return false;

        partitions = CreateBalancedTextPartitions(chunks, degreeOfParallelism, batchSize);
        return true;
    }

    /// <summary>
    /// Finds the record boundaries of consecutive partitions without parsing fields, so workers can parse one partition
    /// while the next is looked for.
    /// </summary>
    private sealed class CsvTextPartitionPlanner(string text, int dataStart, CsvParsingSettings options)
    {
        private readonly int _dataStart = dataStart;

        /// <summary>Gets the start of the first record that no returned partition holds.</summary>
        internal int Position { get; private set; } = dataStart;

        /// <summary>Gets the number of records in the returned partitions.</summary>
        internal int PlannedRows { get; private set; }

        internal bool IsAtEnd => Position >= text.Length;

        /// <summary>Returns a partition size that gives every worker several partitions, within the given limits.</summary>
        internal int GetBalancedRowCount(int degreeOfParallelism, int smallest, int largest)
        {
            if (PlannedRows == 0) return smallest;
            long remainingRows = (long)(text.Length - Position) * PlannedRows / Math.Max(1, Position - _dataStart);
            return (int)Math.Clamp(remainingRows / (degreeOfParallelism * 4L), smallest, largest);
        }

        /// <summary>
        /// Takes the next records, none at the end of the text. Returns false when they need the ordinary parser; the
        /// position then stays at the first record of the refused partition.
        /// </summary>
        internal bool TryTakeNext(int rowCount, CancellationToken cancellationToken, out CsvTextPartition partition)
        {
            partition = default;
            var state = new CsvTextPartitionScanState(Position, rowCount);
            if (!TryScan(ref state, cancellationToken)) return false;
            if (state.PartitionRows < rowCount)
            {
                // The text ended first: what follows the last line break is a record of its own.
                if (state.InQuotes || text.Length - state.RecordStart > ushort.MaxValue) return false;
                if (text.Length > state.RecordStart)
                {
                    if (StartsWithSpecialComment(text, state.RecordStart, options)) return false;
                    if (options.AllowEmptyLines || !IsEmptyTextRecord(text, state.RecordStart, text.Length, options)) state.PartitionRows++;
                }
                state.RecordStart = text.Length;
            }
            partition = new CsvTextPartition(Position, state.RecordStart, state.PartitionRows);
            Position = state.RecordStart;
            PlannedRows += state.PartitionRows;
            return true;
        }

        /// <summary>Scans until the partition is full or the text ends. Returns false for a record that needs the ordinary parser.</summary>
        private bool TryScan(ref CsvTextPartitionScanState state, CancellationToken cancellationToken)
        {
            bool canCancel = cancellationToken.CanBeCanceled || options.CancellationToken.CanBeCanceled;
            int scanStart = Position;
            int index = scanStart;
            int skipThrough = -1;
            if (Avx2.IsSupported)
            {
                ref ushort textStart = ref Unsafe.As<char, ushort>(
                    ref MemoryMarshal.GetReference(text.AsSpan()));
                Vector256<ushort> quote = Vector256.Create((ushort)'"');
                Vector256<ushort> carriageReturn = Vector256.Create((ushort)'\r');
                Vector256<ushort> lineFeed = Vector256.Create((ushort)'\n');
                int vectorEnd = text.Length - Vector256<ushort>.Count;
                while (index <= vectorEnd)
                {
                    if (canCancel && ((index - scanStart) & 0xFFFF) == 0)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        options.CancellationToken.ThrowIfCancellationRequested();
                    }

                    Vector256<ushort> values = Vector256.LoadUnsafe(
                        ref textStart,
                        (nuint)index);
                    Vector256<ushort> matches = Avx2.Or(
                        Avx2.CompareEqual(values, quote),
                        Avx2.Or(
                            Avx2.CompareEqual(values, carriageReturn),
                            Avx2.CompareEqual(values, lineFeed)));
                    uint mask = unchecked((uint)Avx2.MoveMask(matches.AsByte())) & 0x55555555u;
                    while (mask != 0)
                    {
                        int offset = BitOperations.TrailingZeroCount(mask) >> 1;
                        int specialIndex = index + offset;
                        mask &= mask - 1;
                        if (specialIndex <= skipThrough)
                        {
                            continue;
                        }
                        if (!TryProcessTextPartitionSpecial(
                                text,
                                specialIndex,
                                options,
                                ref state,
                                ref skipThrough))
                        {
                            return false;
                        }
                        if (state.IsFull) return true;
                    }
                    index += Vector256<ushort>.Count;
                }
            }
            else if (System.Runtime.Intrinsics.Arm.AdvSimd.IsSupported)
            {
                ref ushort textStart = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(text.AsSpan()));
                int vectorEnd = text.Length - 32;
                for (; index <= vectorEnd; index += 32)
                {
                    if (canCancel && ((index - scanStart) & 0xFFFF) == 0)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        options.CancellationToken.ThrowIfCancellationRequested();
                    }
                    uint mask = CsvSimdMasks.ReadTextSpecial32Arm(ref textStart, index, (byte)'"', includeQuote: false);
                    while (mask != 0)
                    {
                        int specialIndex = index + BitOperations.TrailingZeroCount(mask);
                        mask &= mask - 1;
                        if (specialIndex <= skipThrough) continue;
                        if (!TryProcessTextPartitionSpecial(text, specialIndex, options, ref state, ref skipThrough))
                            return false;
                        if (state.IsFull) return true;
                    }
                }
            }
            else if (Vector128.IsHardwareAccelerated)
            {
                ref ushort textStart = ref Unsafe.As<char, ushort>(ref MemoryMarshal.GetReference(text.AsSpan()));
                var quote = Vector128.Create((ushort)'"');
                var cr = Vector128.Create((ushort)'\r');
                var lf = Vector128.Create((ushort)'\n');
                int vectorEnd = text.Length - Vector128<ushort>.Count;
                for (; index <= vectorEnd; index += Vector128<ushort>.Count)
                {
                    if (canCancel && ((index - scanStart) & 0xFFFF) == 0)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        options.CancellationToken.ThrowIfCancellationRequested();
                    }
                    var values = Vector128.LoadUnsafe(ref textStart, (nuint)index);
                    uint mask = (Vector128.Equals(values, quote) | Vector128.Equals(values, cr)
                        | Vector128.Equals(values, lf)).ExtractMostSignificantBits();
                    while (mask != 0)
                    {
                        int specialIndex = index + BitOperations.TrailingZeroCount(mask);
                        mask &= mask - 1;
                        if (specialIndex <= skipThrough) continue;
                        if (!TryProcessTextPartitionSpecial(text, specialIndex, options, ref state, ref skipThrough))
                            return false;
                        if (state.IsFull) return true;
                    }
                }
            }

            for (; index < text.Length; index++)
            {
                if (canCancel && ((index - scanStart) & 0xFFFF) == 0)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    options.CancellationToken.ThrowIfCancellationRequested();
                }

                char value = text[index];
                if (value is not '"' and not '\r' and not '\n' || index <= skipThrough)
                {
                    continue;
                }
                if (!TryProcessTextPartitionSpecial(
                        text,
                        index,
                        options,
                        ref state,
                        ref skipThrough))
                {
                    return false;
                }
                if (state.IsFull) return true;
            }

            if (canCancel)
            {
                cancellationToken.ThrowIfCancellationRequested();
                options.CancellationToken.ThrowIfCancellationRequested();
            }
            return true;
        }
    }

    private static CsvTextPartition[] CreateBalancedTextPartitions(
        List<CsvTextPartition> chunks,
        int degreeOfParallelism,
        int batchSize)
    {
        long configuredWaveRows = (long)degreeOfParallelism * batchSize;
        int maximumWaveRows = configuredWaveRows >= int.MaxValue
            ? int.MaxValue
            : Math.Max(degreeOfParallelism, (int)configuredWaveRows);
        var result = new List<CsvTextPartition>(chunks.Count);
        int waveStart = 0;
        while (waveStart < chunks.Count)
        {
            int waveEnd = waveStart;
            int waveRows = 0;
            while (waveEnd < chunks.Count)
            {
                int nextRows = chunks[waveEnd].RowCount;
                if (waveRows != 0 && nextRows > maximumWaveRows - waveRows)
                {
                    break;
                }
                waveRows += nextRows;
                waveEnd++;
            }

            int workerCount = Math.Min(degreeOfParallelism, waveEnd - waveStart);
            int chunkIndex = waveStart;
            int remainingRows = waveRows;
            for (int worker = 0; worker < workerCount; worker++)
            {
                int workersRemaining = workerCount - worker;
                int targetRows = (remainingRows + workersRemaining - 1) / workersRemaining;
                int partitionStart = chunks[chunkIndex].Start;
                int partitionEnd = partitionStart;
                int partitionRows = 0;
                while (chunkIndex < waveEnd)
                {
                    int chunksAfterThis = waveEnd - chunkIndex - 1;
                    if (partitionRows != 0 && chunksAfterThis < workersRemaining - 1)
                    {
                        break;
                    }

                    CsvTextPartition next = chunks[chunkIndex];
                    if (partitionRows != 0 &&
                        Math.Abs(partitionRows - targetRows) <=
                        Math.Abs(partitionRows + next.RowCount - targetRows))
                    {
                        break;
                    }

                    partitionRows += next.RowCount;
                    partitionEnd = next.End;
                    chunkIndex++;
                }

                result.Add(new CsvTextPartition(
                    partitionStart,
                    partitionEnd,
                    partitionRows));
                remainingRows -= partitionRows;
            }

            waveStart = waveEnd;
        }

        return result.ToArray();
    }

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool TryProcessTextPartitionSpecial(
        string text,
        int index,
        CsvParsingSettings options,
        ref CsvTextPartitionScanState state,
        ref int skipThrough)
    {
        char current = text[index];
        if (current == '"')
        {
            // Quote-free dialects scan the same specials; their quotes are ordinary data.
            if (options.QuotesAreData)
            {
                return true;
            }

            if (state.InQuotes)
            {
                if (index + 1 < text.Length && text[index + 1] == '"')
                {
                    skipThrough = index + 1;
                    return true;
                }
                if (index - state.QuoteStart > ushort.MaxValue)
                {
                    return false;
                }
                int afterQuote = index + 1;
                if (afterQuote < text.Length &&
                    text[afterQuote] != options.Delimiter &&
                    text[afterQuote] is not '\r' and not '\n')
                {
                    return false;
                }
                state.InQuotes = false;
                return true;
            }

            if (index != state.RecordStart && text[index - 1] != options.Delimiter)
            {
                return false;
            }
            state.InQuotes = true;
            state.QuoteStart = index;
            return true;
        }

        if (state.InQuotes)
        {
            return true;
        }
        if (index - state.RecordStart > ushort.MaxValue ||
            StartsWithSpecialComment(text, state.RecordStart, options))
        {
            return false;
        }

        int recordEnd = index + 1;
        if (current == '\r' && recordEnd < text.Length && text[recordEnd] == '\n')
        {
            recordEnd++;
            skipThrough = recordEnd - 1;
        }
        if (options.AllowEmptyLines || !IsEmptyTextRecord(text, state.RecordStart, index, options))
        {
            state.PartitionRows++;
        }
        state.RecordStart = recordEnd;
        state.QuoteStart = -1;
        return true;
    }

    /// <summary>Whether the parser passes over this record: a blank line, or one empty quoted field.</summary>
    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool IsEmptyTextRecord(string text, int start, int end, CsvParsingSettings options) =>
        end == start || end - start == 2 && text[start] == '"' && !options.QuotesAreData;

    [MethodImpl(MethodImplOptions.AggressiveInlining)]
    private static bool StartsWithSpecialComment(
        string text,
        int recordStart,
        CsvParsingSettings options) =>
        recordStart < text.Length &&
        text[recordStart] == options.CommentCharacter &&
        (options.SkipCommentRowsBeforeHeader || options.RecognizeW3CFieldsHeader);

    private struct CsvTextPartitionScanState(int start, int rowCount)
    {
        internal int PartitionRows;
        internal int RecordStart = start;
        internal int QuoteStart = -1;
        internal bool InQuotes;

        internal readonly bool IsFull => PartitionRows == rowCount;
    }

    private readonly struct CsvTextPartition
    {
        internal CsvTextPartition(int start, int end, int rowCount)
        {
            Start = start;
            End = end;
            RowCount = rowCount;
        }

        internal int Start { get; }

        internal int End { get; }

        internal int RowCount { get; }
    }
}
#endif
