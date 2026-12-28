using OfficeIMO.Core.Internal;
using System.Text;

namespace OfficeIMO.Csv;

public sealed partial class CsvDocument
{
    private System.IO.Stream? _destinationStream;

    /// <summary>Saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The rows written and the characters the encoding could not represent.</returns>
    public OfficeConversionReport Save(CsvSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? Save(stream, options, cancellationToken)
            : Save(AssociatedPath(), options, cancellationToken);

    /// <summary>Saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path. A compression extension such as .gz selects the compression.</param>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The rows written and the characters the encoding could not represent.</returns>
    public OfficeConversionReport Save(string path, CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(WithoutCompressionExtension(path), "CSV", new[] { ".csv", ".tsv", ".tab", ".txt" }, FilePath);
        cancellationToken.ThrowIfCancellationRequested();
        CsvSaveOptions effective = ResolveSaveOptions(options, path);
        OfficeConversionReport report = ReportWrite(effective, path, tracked: true, () => WritePath(path, effective, writer =>
        {
            long rows = CsvWriter.Write(writer, this, effective);
            // Appended rows are already in the file, so only a save that replaces it can still be canceled.
            if (!effective.Append) cancellationToken.ThrowIfCancellationRequested();
            return rows;
        }));
        FilePath = Path.GetFullPath(path);
        _destinationStream = null;
        return report;
    }

    /// <summary>Saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The rows written and the characters the encoding could not represent.</returns>
    public OfficeConversionReport Save(Stream stream, CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("CSV");
        options = ResolveSaveOptions(options);
        CsvEncodingLoss? loss = CsvEncodingLoss.Track(options);
        using MemoryStream serialized = SerializeToMemoryStream(options, out long rows);
        cancellationToken.ThrowIfCancellationRequested();
        OfficeStreamWriter.WriteAllBytes(stream,
            new ArraySegment<byte>(serialized.GetBuffer(), 0, checked((int)serialized.Length)), cancellationToken);
        if (loss?.Occurred == true) saved.Add(OfficeOutputBytes.EncodingLoss(options.Encoding!, "CSV"));
        return saved.ToStream("CSV", rows);
    }

    /// <summary>Asynchronously saves the document back to the file it was opened from.</summary>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The rows written and the characters the encoding could not represent.</returns>
    public Task<OfficeConversionReport> SaveAsync(CsvSaveOptions? options = null, CancellationToken cancellationToken = default) =>
        _destinationStream is { } stream
            ? SaveAsync(stream, options, cancellationToken)
            : SaveAsync(AssociatedPath(), options, cancellationToken);

    /// <summary>Asynchronously saves the document to a file, which becomes the associated file.</summary>
    /// <param name="path">Destination path. A compression extension such as .gz selects the compression.</param>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The rows written and the characters the encoding could not represent.</returns>
    public async Task<OfficeConversionReport> SaveAsync(string path, CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);
        OfficeIMO.Core.Internal.OfficeDestinationFormat.RequireExtension(WithoutCompressionExtension(path), "CSV", new[] { ".csv", ".tsv", ".tab", ".txt" }, FilePath);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("CSV");
        options = ResolveSaveOptions(options, path);
        CsvEncodingLoss? loss = CsvEncodingLoss.Track(options);
        long rows = await WritePathAsync(path, options, cancellationToken).ConfigureAwait(false);
        FilePath = Path.GetFullPath(path);
        _destinationStream = null;
        if (loss?.Occurred == true) saved.Add(OfficeOutputBytes.EncodingLoss(options.Encoding!, "CSV"));
        return saved.ToPath(path, rows);
    }

    /// <summary>Asynchronously saves the document to a stream, which stays open. The associated file does not change.</summary>
    /// <param name="stream">Writable destination stream.</param>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the save before the destination changes.</param>
    /// <returns>The rows written and the characters the encoding could not represent.</returns>
    public async Task<OfficeConversionReport> SaveAsync(Stream stream, CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(stream);
        cancellationToken.ThrowIfCancellationRequested();
        var saved = new OfficeSaveReport("CSV");
        options = ResolveSaveOptions(options);
        CsvEncodingLoss? loss = CsvEncodingLoss.Track(options);
        if (options.Append || options.RefusesExistingFile)
            throw new ArgumentException("Append and FileConflict apply only to path saves.", nameof(options));
        long rows = 0;
        await OfficeStreamWriter.WriteAsync(stream,
            async (output, token) => rows = await SaveToStreamAsync(output, options, token).ConfigureAwait(false), cancellationToken).ConfigureAwait(false);
        if (loss?.Occurred == true) saved.Add(OfficeOutputBytes.EncodingLoss(options.Encoding!, "CSV"));
        return saved.ToStream("CSV", rows);
    }

    /// <summary>Returns the document as encoded bytes.</summary>
    /// <param name="options">Save settings, or null to keep the document's dialect and encoding.</param>
    /// <param name="cancellationToken">Cancels the encoding.</param>
    public byte[] ToBytes(CsvSaveOptions? options = null, CancellationToken cancellationToken = default)
    {
        if (options?.OnReport is { } onReport) return OfficeReportDelivery.Bytes(onReport, output => Save(output, options, cancellationToken));
        cancellationToken.ThrowIfCancellationRequested();
        using MemoryStream stream = SerializeToMemoryStream(ResolveSaveOptions(options), out _);
        return stream.ToArray();
    }

    // A caller with an already projected schema can share path, append, encoding and stream replacement behavior
    // without materializing another table or converting typed scalar values into strings.
    internal static OfficeConversionReport WriteProjectedRows(string? path, Stream? stream, CsvSaveOptions options,
        IReadOnlyList<string> columns, IEnumerable<object?[]> rows, long rowCount, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        options.Validate();
        long Write(TextWriter writer)
        {
            using var csv = new CsvRowWriter(writer, options, leaveOpen: true);
            csv.WriteRows(columns, rows);
            if (!options.Append) cancellationToken.ThrowIfCancellationRequested();
            return rowCount;
        }

        if (path != null)
        {
            return ReportWrite(options, path, tracked: true, () => WritePath(path, options, Write, omitRepeatedHeader: true));
        }

        ArgumentNullException.ThrowIfNull(stream);
        if (options.Append || options.RefusesExistingFile)
            throw new ArgumentException("Append and FileConflict apply only to path writes.", nameof(options));
        return ReportWrite(options, null, tracked: true, () => WriteStream(stream, options, true, Write, cancellationToken));
    }

    /// <summary>Runs one write and reports its rows and the characters an encoding the writer chose could not represent.</summary>
    private static OfficeConversionReport ReportWrite(CsvSaveOptions options, string? path, bool tracked, Func<long> write)
    {
        var saved = new OfficeSaveReport("CSV");
        CsvEncodingLoss? loss = tracked ? CsvEncodingLoss.Track(options) : null;
        long rows = write();
        if (loss?.Occurred == true) saved.Add(OfficeOutputBytes.EncodingLoss(options.Encoding!, "CSV"));
        return path == null ? saved.ToStream("CSV", rows) : saved.ToPath(path, rows);
    }

    /// <summary>Refuses the settings a caller's text writer leaves no place for: it has no file, and it counts no bytes.</summary>
    private static void RejectTextWriterOptions(CsvSaveOptions options)
    {
        if (options.Append || options.RefusesExistingFile)
            throw new ArgumentException("Append and FileConflict apply only to path writes.", nameof(options));
        if (options.HasMaxOutputBytes)
            throw new ArgumentException("MaxOutputBytes applies to path and stream writes; a text writer does not count bytes.", nameof(options));
    }

    private static long WritePath(string path, CsvSaveOptions options, Func<TextWriter, long> write, bool omitRepeatedHeader = false)
    {
        string fullPath = Path.GetFullPath(path);
        CsvQuotingTextWriter.ValidateDialect(options);
        if (options.RefusesExistingFile && File.Exists(fullPath))
        {
            throw new IOException($"The file '{fullPath}' already exists.");
        }

        CsvCompressionType compressionType = CsvFile.ResolveCompression(options.CompressionType, fullPath);
        if (options.Append && compressionType != CsvCompressionType.None)
        {
            throw new NotSupportedException("Appending to compressed CSV files is not supported.");
        }

        OfficeFileCommit.EnsureTargetDirectory(fullPath);
        if (options.Append)
        {
            using var appendWriter = CsvFile.CreateAppendTextWriter(fullPath, options, FileBufferSize, omitRepeatedHeader);
            return write(appendWriter);
        }

        string temporaryPath = OfficeFileCommit.CreateTemporaryPath(fullPath);
        try
        {
            long rows;
            using (var writer = CsvFile.CreateTextWriterForCompressionPath(
                       temporaryPath, fullPath, options, FileBufferSize))
            {
                rows = write(writer);
            }

            OfficeFileCommit.CommitTemporaryFile(
                temporaryPath,
                fullPath,
                options.RefusesExistingFile
                    ? OfficeFileCommit.ConflictPolicy.FailIfExists
                    : OfficeFileCommit.ConflictPolicy.Replace);
            temporaryPath = string.Empty;
            return rows;
        }
        finally
        {
            OfficeFileCommit.DeleteIfExists(temporaryPath);
        }
    }

    private async Task<long> WritePathAsync(string path, CsvSaveOptions options, CancellationToken cancellationToken)
    {
        long rows = 0;
        string fullPath = Path.GetFullPath(path);
        CsvQuotingTextWriter.ValidateDialect(options);
        if (options.RefusesExistingFile && File.Exists(fullPath)) throw new IOException($"The file '{fullPath}' already exists.");
        CsvCompressionType compressionType = CsvFile.ResolveCompression(options.CompressionType, fullPath);

        if (options.Append)
        {
            if (compressionType != CsvCompressionType.None)
                throw new NotSupportedException("Appending to compressed CSV files is not supported.");
            OfficeFileCommit.EnsureTargetDirectory(fullPath);
            using var stream = new FileStream(fullPath, options.RefusesExistingFile ? FileMode.CreateNew : FileMode.OpenOrCreate, FileAccess.ReadWrite, FileShare.Read,
                FileBufferSize, FileOptions.Asynchronous);
            Encoding appendEncoding = CsvFile.OutputEncoding(options);
            bool needsSeparator = CsvFile.NeedsAppendRecordSeparator(stream, appendEncoding, out _);
            stream.Position = stream.Length;
            rows = await SaveToStreamAsync(stream, CopySaveOptions(options, CsvCompressionType.None), cancellationToken,
                needsSeparator ? options.NewLine : null).ConfigureAwait(false);
            return rows;
        }

        await OfficeFileCommit.WriteAsync(fullPath,
            async (stream, token) => rows = await SaveToStreamAsync(stream, CopySaveOptions(options, compressionType), token).ConfigureAwait(false),
            options.RefusesExistingFile ? OfficeFileCommit.ConflictPolicy.FailIfExists : OfficeFileCommit.ConflictPolicy.Replace,
            cancellationToken).ConfigureAwait(false);
        return rows;
    }

    private async Task<long> SaveToStreamAsync(Stream destination, CsvSaveOptions options, CancellationToken cancellationToken, string? initialSeparator = null)
    {
        using var guard = new CsvFile.AsyncWriteGuard(destination, cancellationToken);
        var writer = CsvFile.CreateTextWriter(guard, options, leaveOpen: true, FileBufferSize);
        try {
            long rows = await CsvWriter.WriteAsync(writer, this, options, cancellationToken, initialSeparator, guard.DrainAsync).ConfigureAwait(false);
#if NET8_0_OR_GREATER
            await writer.DisposeAsync().ConfigureAwait(false);
#else
            writer.Dispose();
#endif
            await guard.DrainAsync().ConfigureAwait(false);
            await guard.FlushAsync(cancellationToken).ConfigureAwait(false);
            return rows;
        } catch {
            guard.SuppressWrites = true;
            writer.Dispose();
            throw;
        }
    }

    // Replaces what a seekable stream held, like every other save to a stream.
    private static long WriteStream(Stream destination, CsvSaveOptions options, bool leaveOpen, Func<TextWriter, long> write, CancellationToken cancellationToken)
    {
        long rows = 0;
        try
        {
            OfficeStreamWriter.Write(destination, output =>
            {
                using var writer = CsvFile.CreateTextWriter(output, options, leaveOpen: true, FileBufferSize);
                rows = write(writer);
            }, cancellationToken);
            return rows;
        }
        finally
        {
            if (!leaveOpen) destination.Dispose();
        }
    }

    // Stage the complete artifact so serialization failures cannot overwrite a caller's existing document.
    private MemoryStream SerializeToMemoryStream(CsvSaveOptions options, out long rows)
    {
        if (options.Append || options.RefusesExistingFile)
            throw new ArgumentException("Append and FileConflict apply only to path saves.", nameof(options));
        CsvCompressionType compressionType = options.CompressionType == CsvCompressionType.Auto
            ? CsvCompressionType.None
            : options.CompressionType;
        var serializationOptions = CopySaveOptions(options, compressionType);
        var stream = new MemoryStream();
        try
        {
            using (TextWriter writer = CsvFile.CreateTextWriter(stream, serializationOptions, leaveOpen: true, FileBufferSize))
            {
                rows = CsvWriter.Write(writer, this, serializationOptions);
            }
            return stream;
        }
        catch
        {
            stream.Dispose();
            throw;
        }
    }

    private static CsvSaveOptions CopySaveOptions(CsvSaveOptions source, CsvCompressionType compressionType)
    {
        CsvSaveOptions copy = source.Clone();
        copy.CompressionType = compressionType;
        copy.Append = false;
        copy.FileConflict = OfficeFileConflictPolicy.Replace;
        return copy;
    }

    private CsvSaveOptions ResolveSaveOptions(CsvSaveOptions? options, string? path = null)
    {
        if (options is not null)
        {
            CsvSaveOptions resolved = options.Clone();
            // Unset dialect settings keep the dialect the document was loaded or created with.
            if (resolved.Delimiter is null && string.IsNullOrEmpty(resolved.DelimiterText))
            {
                resolved.Delimiter = _delimiter;
                resolved.DelimiterText = _delimiterText;
            }
            resolved.Culture ??= _culture;
            resolved.Encoding ??= _encoding;
            // The null marker is checked against the delimiter that is written.
            resolved.Validate();
            return resolved;
        }
        if (path is not null && CsvProfiles.IsTabSeparatedPath(path))
        {
            var tsv = CsvProfiles.CreateSaveOptions(CsvProfile.Tsv);
            tsv.Validate();
            tsv.Culture = _culture;
            // Keep an encoding chosen for the document (WithEncoding or a non-default load encoding).
            if (_encoding is not UTF8Encoding || _encoding.GetPreamble().Length != 0) tsv.Encoding = _encoding;
            tsv.EscapeMode = _unquotedEscapeMode ?? CsvEscapeMode.None;
            return tsv;
        }

        return new CsvSaveOptions
        {
            Delimiter = _delimiter,
            DelimiterText = _delimiterText,
            Culture = _culture,
            Encoding = _encoding,
            // A document read with quotes as data saves in the same unquoted dialect.
            QuoteMode = _unquotedEscapeMode is null ? CsvQuoteMode.AsNeeded : CsvQuoteMode.Never,
            EscapeMode = _unquotedEscapeMode ?? CsvEscapeMode.None
        };
    }

    // A compression extension such as .gz selects the compression; the extension before it names the format.
    private static string WithoutCompressionExtension(string path) {
        string extension = Path.GetExtension(path);
        return extension.ToLowerInvariant() is ".gz" or ".gzip" or ".br" or ".brotli" or ".deflate" or ".zlib"
            ? path.Substring(0, path.Length - extension.Length) : path;
    }
}
