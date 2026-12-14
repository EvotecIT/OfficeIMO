using System.Data;

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    /// <summary>
    /// Writes an open data reader to CSV with bounded, ordered parallel row formatting.
    /// </summary>
    /// <param name="writer">Destination text writer.</param>
    /// <param name="reader">Source data reader positioned before the first row.</param>
    /// <param name="options">Optional CSV serialization settings.</param>
    /// <param name="parallelOptions">Optional worker and batch limits.</param>
    /// <param name="cancellationToken">Token observed while reading, formatting, and writing rows.</param>
    public static OfficeConversionReport WriteDataReaderParallel(
        TextWriter writer,
        IDataReader reader,
        CsvSaveOptions? options = null,
        CsvWriteParallelOptions? parallelOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(writer);
        ArgumentNullException.ThrowIfNull(reader);
        options = CsvSaveOptions.Snapshot(options);
        RejectTextWriterOptions(options);

        return ReportWrite(options, null, tracked: false, () => WriteDataReaderParallelCore(writer, reader, options, parallelOptions, cancellationToken));
    }

    /// <summary>
    /// Writes an open data reader to a CSV file with bounded, ordered parallel row formatting.
    /// </summary>
    /// <param name="path">Destination CSV path.</param>
    /// <param name="reader">Source data reader positioned before the first row.</param>
    /// <param name="options">Optional CSV serialization settings.</param>
    /// <param name="parallelOptions">Optional worker and batch limits.</param>
    /// <param name="cancellationToken">Token observed while reading, formatting, and writing rows.</param>
    public static OfficeConversionReport WriteDataReaderParallel(
        string path,
        IDataReader reader,
        CsvSaveOptions? options = null,
        CsvWriteParallelOptions? parallelOptions = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(reader);
        options = CsvSaveOptions.Snapshot(options ?? CsvProfiles.CreateDefaultSaveOptions(path));
        cancellationToken.ThrowIfCancellationRequested();
        return ReportWrite(options, path, tracked: true,
            () => WritePath(path, options, writer => WriteDataReaderParallelCore(writer, reader, options, parallelOptions, cancellationToken)));
    }

    /// <summary>
    /// Writes an open data reader to a CSV stream with bounded, ordered parallel row formatting. A stream that can seek holds only
    /// this CSV afterwards and is rewound; when the write fails or is canceled it keeps its old content.
    /// </summary>
    /// <param name="destination">Writable destination stream.</param>
    /// <param name="reader">Source data reader positioned before the first row.</param>
    /// <param name="options">Optional CSV serialization settings.</param>
    /// <param name="parallelOptions">Optional worker and batch limits.</param>
    /// <param name="leaveOpen">Whether the destination stream remains open after writing.</param>
    /// <param name="cancellationToken">Token observed while reading, formatting, and writing rows.</param>
    public static OfficeConversionReport WriteDataReaderParallel(
        Stream destination,
        IDataReader reader,
        CsvSaveOptions? options = null,
        CsvWriteParallelOptions? parallelOptions = null,
        bool leaveOpen = true,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(destination);
        if (!destination.CanWrite) throw new ArgumentException("Destination stream must be writable.", nameof(destination));
        ArgumentNullException.ThrowIfNull(reader);
        options = CsvSaveOptions.Snapshot(options);
        if (options.Append || options.RefusesExistingFile)
        {
            throw new ArgumentException("Append and FileConflict apply only to path writes.", nameof(options));
        }

        return ReportWrite(options, null, tracked: true, () => WriteStream(destination, options, leaveOpen,
            writer => WriteDataReaderParallelCore(writer, reader, options, parallelOptions, cancellationToken), cancellationToken));
    }

    private static long WriteDataReaderParallelCore(
        TextWriter writer,
        IDataReader reader,
        CsvSaveOptions options,
        CsvWriteParallelOptions? parallelOptions,
        CancellationToken cancellationToken)
    {
        using var rowWriter = new CsvRowWriter(writer, options, leaveOpen: true);
        rowWriter.WriteDataReaderParallel(reader, parallelOptions, cancellationToken);
        return rowWriter.ReaderRows;
    }
}
