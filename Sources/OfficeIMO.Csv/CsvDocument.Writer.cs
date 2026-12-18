namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    /// <summary>Creates a row writer for a file, applying the encoding, compression, append and no-clobber settings.</summary>
    /// <remarks>Rows are written to a temporary file beside the destination, which replaces the destination when the writer
    /// is disposed. A failed write, such as one past <see cref="OfficeOutputOptions.MaxOutputBytes"/>, leaves an existing file
    /// untouched. With <see cref="CsvSaveOptions.Append"/> the writer adds rows to the destination directly. Without options,
    /// a <c>.tsv</c> or <c>.tab</c> path is written as tab-separated values.</remarks>
    /// <param name="path">Destination CSV path.</param>
    /// <param name="options">Serialization, append and buffering settings.</param>
    /// <returns>A writer that owns the destination file and releases it when disposed.</returns>
    public static CsvRowWriter CreateWriter(string path, CsvWriterOptions? options = null)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        CsvWriterOptions settings = CsvWriterOptions.SnapshotWriter(options, path);
        return new CsvRowWriter(CsvFile.CreateTextWriter(path, settings, settings.Append, settings.BufferSize), settings, leaveOpen: false);
    }

    /// <summary>Creates a row writer at the destination stream's current position.</summary>
    /// <remarks>This writer appends: it keeps what the stream held before its position and does not shorten the stream. The
    /// <see cref="CsvDocument"/> data reader and data table overloads replace the content instead.
    /// <see cref="CsvWriterOptions.LeaveOpen"/> keeps the stream open; compression wrappers are always completed and disposed.</remarks>
    /// <param name="destination">Writable destination stream.</param>
    /// <param name="options">Serialization, encoding, compression and buffering settings. Auto compression means none for streams.</param>
    /// <returns>A writer that owns its buffering and observes the requested stream ownership.</returns>
    public static CsvRowWriter CreateWriter(Stream destination, CsvWriterOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(destination);
        CsvWriterOptions settings = CsvWriterOptions.SnapshotWriter(options);
        return new CsvRowWriter(CsvFile.CreateTextWriter(destination, settings, settings.LeaveOpen, settings.BufferSize), settings, leaveOpen: false);
    }

    /// <summary>Creates a stream row writer from save settings, for library code that shares them with a save.</summary>
    internal static CsvRowWriter CreateRowWriter(Stream destination, CsvSaveOptions options, bool leaveOpen, int bufferSize = CsvWriterOptions.DefaultBufferSize)
    {
        ArgumentNullException.ThrowIfNull(destination);
        CsvSaveOptions settings = CsvSaveOptions.Snapshot(options);
        return new CsvRowWriter(CsvFile.CreateTextWriter(destination, settings, leaveOpen, bufferSize), settings, leaveOpen: false);
    }

    /// <summary>Creates a row writer over a text writer. The text writer receives characters, so the encoding,
    /// compression and output-size settings don't apply.</summary>
    /// <param name="writer">Destination text writer.</param>
    /// <param name="options">Serialization settings; <see cref="CsvWriterOptions.LeaveOpen"/> keeps <paramref name="writer"/> open.</param>
    /// <returns>A streaming row writer.</returns>
    public static CsvRowWriter CreateWriter(TextWriter writer, CsvWriterOptions? options = null)
    {
        ArgumentNullException.ThrowIfNull(writer);
        CsvWriterOptions settings = CsvWriterOptions.SnapshotWriter(options);
        return new CsvRowWriter(writer, settings, settings.LeaveOpen);
    }
}
