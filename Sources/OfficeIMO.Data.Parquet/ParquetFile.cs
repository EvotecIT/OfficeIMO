using OfficeIMO.Core.Internal;
using System.Data.Common;

namespace OfficeIMO.Data.Parquet;

/// <summary>Opens Parquet row and column readers and writes Parquet files from tabular sources.</summary>
/// <remarks>
/// A Parquet file is read through a reader rather than loaded into a document model. The write methods return the save
/// report, so they don't call <see cref="OfficeOutputOptions.OnReport"/>.
/// </remarks>
public static class ParquetFile {
    /// <summary>Opens a seekable Parquet stream for reading rows.</summary>
    /// <param name="stream">A readable, seekable stream positioned anywhere; the reader seeks to the footer.</param>
    /// <param name="options">Projection, row-group selection, read limits and <see cref="ParquetReaderOptions.LeaveOpen"/>, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels reading the footer; the reader keeps it for its reads.</param>
    public static ParquetReader Open(Stream stream, ParquetReaderOptions? options = null, CancellationToken cancellationToken = default) =>
        Open(stream, options, options?.LeaveOpen ?? false, cancellationToken);

    private static ParquetReader Open(Stream stream, ParquetReaderOptions? options, bool leaveOpen,
        CancellationToken cancellationToken) => OfficeInvalidFile.Read(OfficeLimitOwners.Parquet, () => {
        var settings = Settings(stream, options, cancellationToken);
        return new ParquetReader(stream, Footer.Read(stream, settings, cancellationToken), settings, leaveOpen, cancellationToken);
    });

    /// <summary>Opens a Parquet file for reading rows. Disposing the reader closes its file stream.</summary>
    /// <param name="path">The file to read.</param>
    /// <param name="options">Projection, row-group selection and read limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels reading the footer; the reader keeps it for its reads.</param>
    public static ParquetReader Open(string path, ParquetReaderOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var stream = File.OpenRead(path);
        try {
            return Open(stream, options, leaveOpen: false, cancellationToken);
        } catch {
            stream.Dispose();
            throw;
        }
    }

    /// <summary>Opens a seekable Parquet stream for reading whole columns.</summary>
    /// <inheritdoc cref="Open(Stream, ParquetReaderOptions?, CancellationToken)"/>
    public static ParquetColumnReader OpenColumns(Stream stream, ParquetReaderOptions? options = null, CancellationToken cancellationToken = default) =>
        OpenColumns(stream, options, options?.LeaveOpen ?? false, cancellationToken);

    private static ParquetColumnReader OpenColumns(Stream stream, ParquetReaderOptions? options, bool leaveOpen,
        CancellationToken cancellationToken) => OfficeInvalidFile.Read(OfficeLimitOwners.Parquet, () => {
        var settings = Settings(stream, options, cancellationToken);
        return new ParquetColumnReader(stream, Footer.Read(stream, settings, cancellationToken), settings, leaveOpen, cancellationToken);
    });

    /// <summary>Opens a Parquet file for reading whole columns. Disposing the reader closes its file stream.</summary>
    /// <inheritdoc cref="Open(string, ParquetReaderOptions?, CancellationToken)"/>
    public static ParquetColumnReader OpenColumns(string path, ParquetReaderOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var stream = File.OpenRead(path);
        try {
            return OpenColumns(stream, options, leaveOpen: false, cancellationToken);
        } catch {
            stream.Dispose();
            throw;
        }
    }

    private static ParquetReaderOptions Settings(Stream stream, ParquetReaderOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var settings = options == null ? new ParquetReaderOptions() : new ParquetReaderOptions {
            Columns = options.Columns?.ToArray(), RowGroups = options.RowGroups?.ToArray(), MaxInputBytes = options.MaxInputBytes,
            MaxRowGroups = options.MaxRowGroups, MaxFooterBytes = options.MaxFooterBytes, MaxMetadataItems = options.MaxMetadataItems,
            MaxPageBytes = options.MaxPageBytes, MaxRowsPerGroup = options.MaxRowsPerGroup, MaxDecompressedBytes = options.MaxDecompressedBytes,
            MaxBufferedBytes = options.MaxBufferedBytes, TemporalAsInteger = options.TemporalAsInteger
        };
        if (settings.MaxInputBytes <= 0 || settings.MaxPageBytes <= 0 || settings.MaxFooterBytes <= 0 || settings.MaxMetadataItems <= 0
            || settings.MaxRowGroups <= 0 || settings.MaxRowsPerGroup <= 0 || settings.MaxDecompressedBytes <= 0 || settings.MaxBufferedBytes <= 0)
            throw new ArgumentOutOfRangeException(nameof(options), "Parquet read limits must be positive.");
        if (stream.CanSeek && stream.Length > settings.MaxInputBytes)
            throw new OfficeLimitExceededException(OfficeLimitOwners.Parquet, nameof(ParquetReaderOptions.MaxInputBytes), settings.MaxInputBytes, stream.Length);
        return settings;
    }

    /// <summary>Writes records in column order to a stream, which stays open. Supply a schema for nested values or to override inferred types.</summary>
    /// <param name="stream">A writable destination stream.</param>
    /// <param name="source">The records to write.</param>
    /// <param name="schema">The fields to write, or null to infer them from the source columns.</param>
    /// <param name="options">Row grouping, encoding and output limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write; output already written to the stream stays there.</param>
    /// <returns>The number of rows written.</returns>
    public static OfficeConversionReport Write(Stream stream, DbDataReader source, IReadOnlyList<ParquetField>? schema = null,
        ParquetWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("Parquet");
        long rows = WriteRows(stream, source, schema, options, cancellationToken);
        return saved.ToStream("Parquet", rows);
    }

    /// <summary>
    /// Writes records in column order to a file. The file is published after the footer is written, so a failed write
    /// leaves no partial file; <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing one.
    /// </summary>
    /// <inheritdoc cref="Write(Stream, DbDataReader, IReadOnlyList{ParquetField}?, ParquetWriterOptions?, CancellationToken)"/>
    public static OfficeConversionReport Write(string path, DbDataReader source, IReadOnlyList<ParquetField>? schema = null,
        ParquetWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(source);
        var saved = new OfficeSaveReport("Parquet");
        ParquetWriterOptions settings = ParquetWriterOptions.Snapshot(options);
        long rows = 0;
        OfficeFileCommit.Write(Path.GetFullPath(path), stream => rows = WriteRows(stream, source, schema, settings, cancellationToken), cancellationToken,
            OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict)));
        return saved.ToPath(path, rows);
    }

    private static long WriteRows(Stream stream, DbDataReader source, IReadOnlyList<ParquetField>? schema,
        ParquetWriterOptions? options, CancellationToken cancellationToken) {
        var fields = schema?.ToArray() ?? (source is ParquetReader parquet ? parquet.Schema.ToArray()
            : Enumerable.Range(0, source.FieldCount).Select(i => Values.Infer(source.GetName(i), source.GetFieldType(i))).ToArray());
        if (fields.Length != source.FieldCount) throw new ArgumentException("Schema must match the source column count.", nameof(schema));
        return ParquetWriter.Write(stream, fields, source, options, cancellationToken);
    }

    /// <summary>
    /// Writes an enumerable to a stream, which stays open, using an explicit schema and row projection, including in Native AOT
    /// applications.
    /// </summary>
    /// <param name="stream">A writable destination stream.</param>
    /// <param name="source">The items to write, one row each.</param>
    /// <param name="schema">The fields to write.</param>
    /// <param name="project">Returns the values of one row, in schema order.</param>
    /// <param name="options">Row grouping, encoding and output limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels the write; output already written to the stream stays there.</param>
    /// <returns>The number of rows written.</returns>
    public static OfficeConversionReport Write<T>(Stream stream, IEnumerable<T> source, IReadOnlyList<ParquetField> schema,
        Func<T, IReadOnlyList<object?>> project, ParquetWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(schema);
        ArgumentNullException.ThrowIfNull(project);
        var saved = new OfficeSaveReport("Parquet");
        long rows = ParquetWriter.Write(stream, schema.ToArray(), source.Select(project), options, cancellationToken);
        return saved.ToStream("Parquet", rows);
    }

    /// <summary>
    /// Writes an enumerable to a file using an explicit schema and row projection. The file is published after the footer is
    /// written; <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing one.
    /// </summary>
    /// <inheritdoc cref="Write{T}(Stream, IEnumerable{T}, IReadOnlyList{ParquetField}, Func{T, IReadOnlyList{object?}}, ParquetWriterOptions?, CancellationToken)"/>
    public static OfficeConversionReport Write<T>(string path, IEnumerable<T> source, IReadOnlyList<ParquetField> schema,
        Func<T, IReadOnlyList<object?>> project, ParquetWriterOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(schema);
        ArgumentNullException.ThrowIfNull(project);
        var saved = new OfficeSaveReport("Parquet");
        ParquetWriterOptions settings = ParquetWriterOptions.Snapshot(options);
        long rows = 0;
        OfficeFileCommit.Write(Path.GetFullPath(path),
            stream => rows = ParquetWriter.Write(stream, schema.ToArray(), source.Select(project), settings, cancellationToken), cancellationToken,
            OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict)));
        return saved.ToPath(path, rows);
    }

    /// <summary>Starts a Parquet stream that is written one whole column at a time. <see cref="ParquetColumnWriter.Complete"/> or
    /// disposing the writer writes the footer; the stream stays open.</summary>
    /// <param name="stream">A writable destination stream.</param>
    /// <param name="schema">The fields to write, in column order.</param>
    /// <param name="options">Row grouping, encoding and output limits, or null for the defaults.</param>
    /// <param name="cancellationToken">Cancels every write of this writer.</param>
    public static ParquetColumnWriter CreateColumns(Stream stream, IReadOnlyList<ParquetField> schema, ParquetWriterOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(schema);
        return new ParquetColumnWriter(ParquetWriter.Start(stream, schema.ToArray(), options, cancellationToken), null, null);
    }

    /// <summary>
    /// Creates a Parquet file that is written one whole column at a time. <see cref="ParquetColumnWriter.Complete"/> or disposing
    /// the writer writes the footer and publishes the file; when a column failed or a row group is unfinished, an existing file
    /// stays as it was.
    /// </summary>
    /// <inheritdoc cref="CreateColumns(Stream, IReadOnlyList{ParquetField}, ParquetWriterOptions?, CancellationToken)"/>
    public static ParquetColumnWriter CreateColumns(string path, IReadOnlyList<ParquetField> schema, ParquetWriterOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(schema);
        cancellationToken.ThrowIfCancellationRequested();
        ParquetWriterOptions settings = ParquetWriterOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        string target = Path.GetFullPath(path);
        if (conflict == OfficeFileCommit.ConflictPolicy.FailIfExists && File.Exists(target)) throw new IOException($"The file '{target}' already exists.");
        FileStream staged = OfficeFileCommit.CreateTemporaryFile(target, FileOptions.SequentialScan, out string temporaryPath);
        try {
            return new ParquetColumnWriter(ParquetWriter.Start(staged, schema.ToArray(), settings, cancellationToken), staged, target,
                complete => {
                    try {
                        if (complete) OfficeFileCommit.CommitTemporaryFile(temporaryPath, target, conflict);
                    } finally {
                        OfficeFileCommit.DeleteIfExists(temporaryPath);
                    }
                });
        } catch {
            staged.Dispose();
            OfficeFileCommit.DeleteIfExists(temporaryPath);
            throw;
        }
    }
}
