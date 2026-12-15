using OfficeIMO.Core.Internal;
using System.Data.Common;

namespace OfficeIMO.Data.Parquet;

/// <summary>Opens Parquet row readers and writes Parquet files from tabular sources.</summary>
public static class ParquetDocument {
    /// <summary>Opens a seekable Parquet stream. The reader owns the stream unless LeaveOpen is set.</summary>
    public static ParquetReader Open(Stream stream, ParquetReadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.Parquet, () => {
        var settings = Settings(stream, options, cancellationToken);
        return new ParquetReader(stream, Footer.Read(stream, settings, cancellationToken), settings, cancellationToken);
    });

    /// <summary>Opens a seekable Parquet stream for reading whole columns. The reader owns the stream unless LeaveOpen is set.</summary>
    public static ParquetColumnReader OpenColumns(Stream source, ParquetReadOptions? options = null, CancellationToken cancellationToken = default) => OfficeInvalidFile.Read(OfficeLimitOwners.Parquet, () => {
        var settings = Settings(source, options, cancellationToken);
        return new ParquetColumnReader(source, Footer.Read(source, settings, cancellationToken), settings, cancellationToken);
    });

    /// <summary>Opens a Parquet file for reading whole columns. Disposing the reader closes its file stream.</summary>
    public static ParquetColumnReader OpenColumns(string path, ParquetReadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var source = File.OpenRead(path);
        try {
            return OpenColumns(source, options, cancellationToken).OwnFile();
        } catch {
            source.Dispose();
            throw;
        }
    }

    private static ParquetReadOptions Settings(Stream source, ParquetReadOptions? options, CancellationToken cancellationToken) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var settings = options == null ? new ParquetReadOptions() : new ParquetReadOptions {
            Columns = options.Columns?.ToArray(), RowGroups = options.RowGroups?.ToArray(), MaxRowGroups = options.MaxRowGroups,
            MaxFooterBytes = options.MaxFooterBytes, MaxMetadataItems = options.MaxMetadataItems, MaxPageBytes = options.MaxPageBytes, MaxRowsPerGroup = options.MaxRowsPerGroup,
            MaxDecompressedBytes = options.MaxDecompressedBytes, MaxBufferedBytes = options.MaxBufferedBytes, LeaveOpen = options.LeaveOpen, TemporalAsInteger = options.TemporalAsInteger
        };
        if (settings.MaxPageBytes <= 0 || settings.MaxFooterBytes <= 0 || settings.MaxMetadataItems <= 0 || settings.MaxRowGroups <= 0
            || settings.MaxRowsPerGroup <= 0 || settings.MaxDecompressedBytes <= 0 || settings.MaxBufferedBytes <= 0)
            throw new ArgumentOutOfRangeException(nameof(options), "Parquet read limits must be positive.");
        return settings;
    }

    /// <summary>Opens a Parquet file. Disposing the reader closes its file stream.</summary>
    public static ParquetReader Open(string path, ParquetReadOptions? options = null, CancellationToken cancellationToken = default) {
        cancellationToken.ThrowIfCancellationRequested();
        var source = File.OpenRead(path);
        try {
            return Open(source, options, cancellationToken).OwnFile();
        } catch {
            source.Dispose();
            throw;
        }
    }

    /// <summary>Writes records in column order. Supply a schema for nested values or to override inferred types.</summary>
    public static void Write(Stream destination, DbDataReader source, IReadOnlyList<ParquetField>? schema = null,
        ParquetWriteOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        cancellationToken.ThrowIfCancellationRequested();
        var fields = schema?.ToArray() ?? (source is ParquetReader parquet ? parquet.Schema.ToArray()
            : Enumerable.Range(0, source.FieldCount).Select(i => Values.Infer(source.GetName(i), source.GetFieldType(i))).ToArray());
        if (fields.Length != source.FieldCount) throw new ArgumentException("Schema must match the source column count.", nameof(schema));
        OfficeReportDelivery.Complete(options, "Parquet", () => ParquetWriter.Write(destination, fields, source, options, cancellationToken));
    }

    /// <summary>
    /// Writes records in column order to a file. The file is published after the footer is written, so a failed write
    /// leaves no partial file; <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing one.
    /// </summary>
    public static void Write(string path, DbDataReader source, IReadOnlyList<ParquetField>? schema = null,
        ParquetWriteOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(source);
        ParquetWriteOptions settings = ParquetWriteOptions.Snapshot(options);
        settings.OnReport = null; // Delivered once the file is published.
        OfficeReportDelivery.Complete(options, "Parquet", () =>
            OfficeFileCommit.Write(Path.GetFullPath(path), stream => Write(stream, source, schema, settings, cancellationToken), cancellationToken,
                OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict))));
    }

    /// <summary>Starts a Parquet stream that is written one whole column at a time. Disposing the writer writes the footer.</summary>
    public static ParquetColumnWriter CreateColumns(Stream destination, IReadOnlyList<ParquetField> schema, ParquetWriteOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(schema);
        return new ParquetColumnWriter(ParquetWriter.Start(destination, schema.ToArray(), options, cancellationToken), null);
    }

    /// <summary>
    /// Creates a Parquet file that is written one whole column at a time. Disposing the writer writes the footer and publishes
    /// the file; when a column failed or a row group is unfinished, an existing file stays as it was.
    /// </summary>
    public static ParquetColumnWriter CreateColumns(string path, IReadOnlyList<ParquetField> schema, ParquetWriteOptions? options = null,
        CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(schema);
        cancellationToken.ThrowIfCancellationRequested();
        ParquetWriteOptions settings = ParquetWriteOptions.Snapshot(options);
        OfficeFileCommit.ConflictPolicy conflict = OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict));
        string target = Path.GetFullPath(path);
        if (conflict == OfficeFileCommit.ConflictPolicy.FailIfExists && File.Exists(target)) throw new IOException($"The file '{target}' already exists.");
        FileStream staged = OfficeFileCommit.CreateTemporaryFile(target, FileOptions.SequentialScan, out string temporaryPath);
        try {
            return new ParquetColumnWriter(ParquetWriter.Start(staged, schema.ToArray(), settings, cancellationToken), staged,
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

    /// <summary>
    /// Writes an enumerable to a file using an explicit schema and row projection. The file is published after the footer is
    /// written; <see cref="OfficeOutputOptions.FileConflict"/> decides what happens to an existing one.
    /// </summary>
    public static void Write<T>(string path, IEnumerable<T> source, IReadOnlyList<ParquetField> schema,
        Func<T, IReadOnlyList<object?>> project, ParquetWriteOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(schema);
        ArgumentNullException.ThrowIfNull(project);
        ParquetWriteOptions settings = ParquetWriteOptions.Snapshot(options);
        settings.OnReport = null; // Delivered once the file is published.
        OfficeReportDelivery.Complete(options, "Parquet", () =>
            OfficeFileCommit.Write(Path.GetFullPath(path), stream => Write(stream, source, schema, project, settings, cancellationToken), cancellationToken,
                OfficeFileCommit.ForSave(settings.FileConflict, nameof(OfficeOutputOptions.FileConflict))));
    }

    /// <summary>Writes an enumerable using an explicit schema and row projection, including in Native AOT applications.</summary>
    public static void Write<T>(Stream destination, IEnumerable<T> source, IReadOnlyList<ParquetField> schema,
        Func<T, IReadOnlyList<object?>> project, ParquetWriteOptions? options = null, CancellationToken cancellationToken = default) {
        ArgumentNullException.ThrowIfNull(source);
        ArgumentNullException.ThrowIfNull(schema);
        ArgumentNullException.ThrowIfNull(project);
        OfficeReportDelivery.Complete(options, "Parquet", () => ParquetWriter.Write(destination, schema.ToArray(), source.Select(project), options, cancellationToken));
    }
}
